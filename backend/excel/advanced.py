"""Excel milestone 2. Each command works on one explicitly bounded XLSX range."""
import csv
import io
import operator
import re
from copy import copy
from datetime import date, datetime
from graphlib import CycleError, TopologicalSorter
from numbers import Real

from openpyxl import load_workbook
from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, FilterColumn
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.table import Table
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token
from openpyxl.formula.translate import Translator

from pydantic import BaseModel, ConfigDict, Field
from typing import Literal

from backend.excel.workbook import Sheet, area


Scalar = str | int | float | bool


class Range(Sheet):
    cell_range: str


class Batch(Range):
    action: Literal["series", "replace_text", "set_matching"]
    match: Scalar | None = None
    value: Scalar | None = None
    start: float = 1
    step: float = 1


class Formula(Range):
    action: Literal["write", "repair", "explain", "freeze_values"]
    formula: str | None = None


class Clean(Range):
    action: Literal["trim", "upper", "lower", "title", "fill_missing", "date", "currency",
                    "split", "merge", "parse_csv"]
    value: Scalar | None = None
    delimiter: str = ","
    table_name: str | None = None
    date_format: str = "%Y-%m-%d"
    currency_format: str = '"$"#,##0.00'


class Condition(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    column: str
    operator: Literal["eq", "ne", "gt", "ge", "lt", "le", "contains"]
    value: Scalar


class SortKey(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    column: str
    descending: bool = False


class Query(Range):
    action: Literal["query", "sort", "save_filter"]
    conditions: list[Condition] = Field(default_factory=list, max_length=32)
    combine: Literal["all", "any"] = "all"
    order: list[SortKey] = Field(default_factory=list, max_length=16)


CATALOG = {
    "batch_cells": (Batch, "Fill a numeric series in row-major order, replace literal text, or set matching cell values (null clears). Select data cells only."),
    "edit_formulas": (Formula, "Write or repair a formula relative to the top-left cell, explain formulas, or convert formulas to their saved Excel results."),
    "audit_formulas": (Range, "Inspect saved Excel errors, broken references, external references, unknown names, and circular dependencies within the selection."),
    "clean_data": (Clean, "Normalize selected data, split first column into selected columns, merge selected columns into the first, or parse CSV text from top-left into selected rectangle. Supply table_name to create an Excel table from parsed CSV. Exclude headers unless requested."),
    "query_table": (Query, "Query, multi-key sort, or save a worksheet filter. Range includes a unique header row. Use exact column header names. Query can combine conditions and sorting."),
}


def readonly(name, args):
    return name == "audit_formulas" or args.get("action") in {"query", "explain"}


def put(cell, value):
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def batch(rows, spec):
    index = 0
    for row in rows:
        for cell in row:
            old = cell.value
            if spec.action == "series":
                put(cell, spec.start + spec.step * index)
            elif spec.action == "replace_text":
                if not isinstance(spec.match, str) or not spec.match or not isinstance(spec.value, str):
                    raise ValueError("Text replacement needs nonempty search text and replacement text")
                if cell.data_type != "f" and isinstance(old, str) and spec.match in old:
                    put(cell, old.replace(spec.match, spec.value))
            elif old == spec.match and isinstance(old, bool) == isinstance(spec.match, bool):
                put(cell, spec.value)
            index += 1


def clean(rows, spec):
    if spec.table_name is not None and spec.action != "parse_csv":
        raise ValueError("Use a table name only when parsing CSV")
    if spec.action in {"split", "merge", "parse_csv"} and not spec.delimiter:
        raise ValueError("Supply a delimiter")
    if spec.action == "parse_csv":
        source = rows[0][0].value
        if not isinstance(source, str) or len(spec.delimiter) != 1:
            raise ValueError("Select CSV text and a single delimiter")
        parsed = list(csv.reader(io.StringIO(source), delimiter=spec.delimiter, strict=True))
        if len(parsed) > len(rows) or any(len(line) > len(rows[0]) for line in parsed):
            raise ValueError("Parsed data exceeds selection")
        for row, line in zip(rows, parsed):
            for cell, text in zip(row, line):
                put(cell, text)
        if spec.table_name:
            if len(parsed)<2 or not parsed[0] or any(len(row)!=len(parsed[0]) for row in parsed):
                raise ValueError("A table requires a header row and rectangular data")
            labels = [h.strip().casefold() for h in parsed[0]]
            if not all(labels) or len(labels)!=len(set(labels)):
                raise ValueError("Use distinct, nonempty table headers")
            ws = rows[0][0].parent
            ref = f"{rows[0][0].coordinate}:{rows[len(parsed)-1][len(labels)-1].coordinate}"
            if any(not CellRange(ref).isdisjoint(CellRange(t.ref)) for t in ws.tables.values()):
                raise ValueError("An existing table overlaps the destination")
            ws.add_table(Table(displayName=spec.table_name, ref=ref))
        return
    for row in rows:
        if spec.action == "split":
            text = row[0].value
            if text is None:
                continue
            if not isinstance(text, str) or row[0].data_type == "f":
                raise ValueError("Split requires plain text")
            parts = text.split(spec.delimiter)
            if len(parts) > len(row):
                raise ValueError("Select enough destination columns")
            for cell, part in zip(row, parts):
                put(cell, part)
            continue
        if spec.action == "merge":
            if any(c.data_type == "f" for c in row):
                raise ValueError("Convert formulas to values before combining text")
            put(row[0], spec.delimiter.join(str(c.value) for c in row if c.value is not None))
            for cell in row[1:]:
                put(cell, None)
            continue
        for cell in row:
            v = cell.value
            if spec.action == "fill_missing" and v in ("", None):
                if spec.value is None:
                    raise ValueError("Supply a fill value")
                put(cell, spec.value)
            if v in (None, "") or cell.data_type == "f":
                continue
            if spec.action == "date":
                cell.value = v if isinstance(v, date) else datetime.strptime(str(v), spec.date_format).date()
                cell.number_format = "yyyy-mm-dd"
            elif spec.action == "currency":
                cell.value = float(re.sub(r"[$,]", "", str(v)).strip())
                cell.number_format = spec.currency_format
            elif spec.action in {"trim", "upper", "lower", "title"} and isinstance(v, str):
                put(cell, getattr(v, "strip" if spec.action == "trim" else spec.action)())


def formula_info(formula):
    tokens = Tokenizer(formula).items
    return ([t.value[:-1] for t in tokens if t.type == "FUNC" and t.subtype == "OPEN"],
            [t.value for t in tokens if t.subtype == "RANGE"])


def formulas(rows, spec, cached):
    report = []
    if spec.action in {"write", "repair"}:
        if not spec.formula or not spec.formula.startswith("=") or len(spec.formula) < 2:
            raise ValueError("Supply an Excel formula starting with =")
        tokens = Tokenizer(spec.formula).items
        depth = 0
        for token in tokens:
            depth += int(token.subtype == "OPEN") - int(token.subtype == "CLOSE")
            if depth < 0:
                raise ValueError("Unbalanced formula parentheses")
        if depth or not tokens or tokens[-1].type in {Token.OP_IN, Token.OP_PRE, Token.SEP}:
            raise ValueError("Incomplete formula")
        translator = Translator(spec.formula, origin=rows[0][0].coordinate)
    for row in rows:
        for c in row:
            if spec.action in {"write", "repair"}:
                c.value = translator.translate_formula(c.coordinate)
            elif c.data_type == "f":
                if spec.action == "explain":
                    functions, refs = formula_info(c.value)
                    report.append(dict(cell=c.coordinate, formula=c.value, functions=functions, references=refs))
                else:
                    saved = cached[c.coordinate]
                    if saved.value is None or saved.data_type == "e":
                        raise ValueError(f"{c.coordinate} has no usable cached result. Recalculate and save in Excel first.")
                    put(c, saved.value)
    return dict(count=len(report), formulas=report[:100]) if spec.action == "explain" else None


def audit(wb, ws, rows, cached):
    issues, graph = [], {}
    selected = {c.coordinate for row in rows for c in row if c.data_type == "f"}
    selection = CellRange(f"{rows[0][0].coordinate}:{rows[-1][-1].coordinate}")
    remaining_edges = 200000
    for row in rows:
        for c in row:
            def flag(reason):
                issues.append({"cell": c.coordinate, "reason": reason})
            if c.data_type == "e" or (c.data_type == "f" and cached[c.coordinate].data_type == "e"):
                flag(f"Excel error: {cached[c.coordinate].value or c.value}")
            if c.data_type != "f":
                continue
            graph[c.coordinate] = set()
            if "#REF!" in c.value:
                flag("Broken cell reference")
            try:
                _, refs = formula_info(c.value)
            except Exception:
                flag("Could not parse formula")
                continue
            for ref in refs:
                if "[" in ref and "!" in ref:
                    flag(f"External workbook reference: {ref}")
                    continue
                sheet, _, addr = ref.rpartition("!")
                sheet = sheet.strip("'").replace("''","'")
                if sheet and sheet not in wb.sheetnames:
                    flag(f"Missing worksheet: {sheet}")
                    continue
                if sheet and sheet != ws.title:
                    continue
                try:
                    x,y,xx,yy = area(addr)
                except ValueError:
                    if re.fullmatch(r"[A-Za-z_][\w.]*", addr) and addr not in wb.defined_names and addr not in ws.defined_names:
                        flag(f"Unresolved name: {addr}")
                    continue
                if ":" not in addr:
                    dep = addr.replace("$","").upper()
                    if dep in selected:
                        graph[c.coordinate].add(dep)
                else:
                    x, xx = max(x,selection.min_col), min(xx,selection.max_col)
                    y, yy = max(y,selection.min_row), min(yy,selection.max_row)
                    if x>xx or y>yy:
                        continue
                    remaining_edges -= (xx-x+1)*(yy-y+1)
                    if remaining_edges < 0:
                        raise ValueError("Choose a smaller range for auditing overlapping formula dependencies")
                    for group in ws.iter_rows(min_col=x,max_col=xx,min_row=y,max_row=yy):
                        graph[c.coordinate].update(d.coordinate for d in group if d.coordinate in selected)
    try:
        tuple(TopologicalSorter(graph).static_order())
    except CycleError as exc:
        issues.append({"cell":exc.args[1][0],"reason":"Circular reference: " + " -> ".join(exc.args[1])})
    return {"count":len(issues),"issues":issues[:100]}


def table(ws, rows, spec):
    headers = [str(c.value) for c in rows[0]]
    if any(c.value in (None, "") for c in rows[0]) or len(set(headers)) != len(headers):
        raise ValueError("Select unique column headers")
    keys = [(headers.index(k.column), k.descending) for k in spec.order]
    rules = [(headers.index(cond.column), cond) for cond in spec.conditions]
    ops = dict(eq=operator.eq,ne=operator.ne,gt=operator.gt,ge=operator.ge,lt=operator.lt,le=operator.le)
    def matches(row):
        flags = []
        for i, cond in rules:
            v = row[i].value
            actual = cond.value
            if isinstance(v,str) and isinstance(actual,str):
                v, actual = v.casefold(), actual.casefold()
            try:
                flags.append(str(cond.value).casefold() in str(v).casefold() if cond.operator=="contains" else ops[cond.operator](v,actual))
            except TypeError:
                flags.append(False)
        return not flags or (all(flags) if spec.combine=="all" else any(flags))
    data = rows[1:]
    if spec.action == "save_filter":
        if not rules or keys:
            raise ValueError("Supply filter conditions without sort keys")
        if len({i for i,_ in rules}) != 1 and spec.combine=="any":
            raise ValueError("Excel cannot persist OR filters across columns. Use query instead.")
        ws.auto_filter = AutoFilter(ref=spec.cell_range)
        excel_ops = {"eq":"equal", "ne":"notEqual", "gt":"greaterThan", "ge":"greaterThanOrEqual",
                     "lt":"lessThan", "le":"lessThanOrEqual", "contains":"equal"}
        for i in sorted({i for i,_ in rules}):
            criteria = []
            for j, condition in rules:
                if j != i:
                    continue
                value = str(condition.value)
                if isinstance(condition.value, str):
                    value = value.replace("~","~~").replace("*","~*").replace("?","~?")
                if condition.operator == "contains":
                    value = "*" + value + "*"
                criteria.append(CustomFilter(operator=excel_ops[condition.operator], val=value))
            if len(criteria)>2:
                raise ValueError("Excel supports two custom criteria per filter column")
            ws.auto_filter.filterColumn.append(FilterColumn(colId=i, customFilters=CustomFilters(
                _and=spec.combine=="all", customFilter=criteria)))
        for row in data:
            ws.row_dimensions[row[0].row].hidden = not matches(row)
        return
    if spec.action == "sort" and (rules or not keys):
        raise ValueError("Specify sort keys only for an in-place sort")
    ordered = [row for row in data if matches(row)]
    def sortvalue(c):
        v = c.value
        if isinstance(v, Real): return 0, v
        if isinstance(v, date): return 1, v.isoformat()
        return 2, str(v).casefold()
    for i, desc in reversed(keys):
        present = [r for r in ordered if r[i].value is not None]
        ordered = sorted(present, key=lambda r: sortvalue(r[i]), reverse=desc) + [r for r in ordered if r[i].value is None]
    if spec.action == "query":
        return {"headers":headers, "count":len(ordered),"rows":[[c.value for c in r] for r in ordered[:100]]}
    snapshots = [[(c.coordinate,c.value,c.data_type,c._style,copy(c.comment),copy(c.hyperlink)) for c in row] for row in ordered]
    for row, values in zip(data, snapshots):
        for c,(origin,value,kind,style,comment,link) in zip(row,values):
            c.hyperlink = link
            c.value = Translator(value,origin=origin).translate_formula(c.coordinate) if kind=="f" else value
            c.data_type, c._style, c.comment = kind,style,comment


def execute(path, name, args):
    spec = CATALOG[name][0].model_validate(args)
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Convert the CSV to XLSX before using this operation")
    x,y,xx,yy = area(spec.cell_range)
    wb = load_workbook(path)
    cache = None
    try:
        ws = wb[spec.sheet]
        rows = list(ws.iter_rows(min_row=y,max_row=yy,min_col=x,max_col=xx))
        reading = readonly(name,args)
        visibility = {r[0].row: bool(ws.row_dimensions[r[0].row].hidden) for r in rows[1:]} if (
            name=="query_table" and spec.action=="save_filter") else {}
        before = [] if reading else [(c.coordinate,c.value,c.number_format) for row in rows for c in row]
        if name == "audit_formulas" or getattr(spec,"action",None)=="freeze_values":
            cache = load_workbook(path,data_only=True)
        if name == "batch_cells":
            batch(rows,spec)
        elif name == "clean_data":
            clean(rows,spec)
        elif name == "edit_formulas":
            result = formulas(rows,spec,cache[ws.title] if cache else None)
            if reading: return result
        elif name == "audit_formulas":
            return audit(wb,ws,rows,cache[ws.title])
        else:
            result = table(ws,rows,spec)
            if reading: return result
        changes = []
        count = 0
        for (address, old, fmt), c in zip(before,(c for row in rows for c in row)):
            if old != c.value or fmt != c.number_format:
                count += 1
                if len(changes)<50:
                    changes.append([address,old,c.value])
        wb.save(path)
        result = {"changed_cells": count, "sample": changes}
        if name == "query_table" and spec.action == "save_filter":
            result["sample"] = [[f"Row {i}", "hidden" if hidden else "visible",
                                 "hidden" if ws.row_dimensions[i].hidden else "visible"]
                                for i,hidden in visibility.items() if hidden != bool(ws.row_dimensions[i].hidden)][:50]
            result["hidden_rows"] = sum(bool(ws.row_dimensions[row[0].row].hidden) for row in rows[1:])
        return result
    finally:
        wb.close()
        if cache: cache.close()
