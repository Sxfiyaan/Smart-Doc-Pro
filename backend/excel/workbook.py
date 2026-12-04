"""Workbook lifecycle, worksheet, cross-sheet, comparison and grid operations."""
import csv
import shutil
from copy import copy, deepcopy
from typing import Literal
from xml.sax.saxutils import escape

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.table import Table
from pydantic import BaseModel, ConfigDict, Field

from backend.core.scope import bounds
from backend.tools.excel_tools import validate_sheet_name


class Target(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    file_id: str


class Export(Target):
    format: Literal["duplicate", "xlsx", "csv", "pdf"]
    sheet: str | None = None


class Sheet(Target):
    sheet: str


class CellComment(Sheet):
    cell: str = Field(pattern=r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$")
    text: str = Field(min_length=1, max_length=32767)
    author: str = Field(default="SmartDoc", min_length=1)


class Manage(Sheet):
    action: Literal["create", "switch", "duplicate", "hide", "unhide", "reorder"]
    new_name: str | None = None
    position: int = Field(default=1, ge=1)


class Grid(Sheet):
    action: Literal["freeze", "unfreeze", "autofit", "width", "height", "hide_rows", "hide_columns",
                    "show_rows", "show_columns", "group_rows", "group_columns", "merge", "unmerge", "move"]
    cell_range: str
    size: float = Field(default=15, gt=0, le=409)
    destination: str | None = None


class Transfer(Sheet):
    cell_range: str
    destination_sheet: str
    destination: str
    mode: Literal["copy", "link", "compare", "accept"]


class Consolidate(Target):
    sheets: list[str] = Field(min_length=2)
    destination_sheet: str


class TableEdit(Sheet):
    table_name: str
    action: Literal["duplicate_empty", "delete_with_values"]
    destination: str | None = None
    new_name: str | None = None


CATALOG = {
    "add_cell_comment": (CellComment, "Add a classic Excel comment (note) to one XLSX cell. Use the requested text and author when supplied."),
    "consolidate_sheets": (Consolidate, "Stack worksheets with matching headers into a new master sheet linked to source cells."),
    "workbook_export": (Export, "Duplicate the file or export XLSX, CSV or a tabular PDF. For CSV/PDF choose the worksheet."),
    "manage_sheet": (Manage, "Create, switch, duplicate, hide, unhide or reorder a worksheet. Position is one-based."),
    "grid_layout": (Grid, "Adjust worksheet layout within an A1 range. For freeze use the first scrollable cell, e.g. A3 for two frozen rows."),
    "transfer_range": (Transfer, "Copy or link ranges across sheets, or compare formulas, values and styles. Accept selected differences by copying just the chosen range."),
    "table_contents": (TableEdit, "Duplicate a table with headers and blank values, or delete its definition and clear its entire range. Duplicate before deleting its source."),
}


def area(ref):
    x, y, xx, yy = bounds(ref)
    if (xx-x+1)*(yy-y+1) > 100000:
        raise ValueError("Choose at most 100,000 cells per operation")
    return x, y, xx, yy


def output(path, dest, spec):
    if spec.format == "duplicate" or spec.format == path.suffix.lower()[1:]:
        shutil.copyfile(path, dest)
        return
    if path.suffix.lower() == ".csv":
        wb = Workbook()
        with path.open(encoding="utf-8-sig", newline="") as stream:
            for row in csv.reader(stream):
                wb.active.append(row)
                for cell in wb.active[wb.active.max_row]:
                    if cell.data_type == "f":
                        cell.data_type = "s"
    else:
        wb = load_workbook(path, data_only=False)
    try:
        if spec.format == "xlsx":
            wb.save(dest)
            return
        ws = wb[spec.sheet] if spec.sheet else wb.active
        area(ws.calculate_dimension())
        rows = ws.values
        if spec.format == "csv":
            with dest.open("w", encoding="utf-8-sig", newline="") as stream:
                csv.writer(stream).writerows(rows)
        else:
            from reportlab.platypus import SimpleDocTemplate, LongTable, Paragraph
            from reportlab.lib.styles import getSampleStyleSheet
            style = getSampleStyleSheet()["BodyText"]
            data = [[Paragraph(escape(str(v)) if v is not None else "", style) for v in row] for row in rows]
            if not data:
                raise ValueError("The file has no data to export to PDF")
            SimpleDocTemplate(str(dest)).build([LongTable(data, repeatRows=1)])
    finally:
        wb.close()


def manage(wb, spec):
    if spec.action == "create":
        validate_sheet_name(spec.sheet)
        if spec.sheet.casefold() in {n.casefold() for n in wb.sheetnames}:
            raise ValueError("Worksheet already exists")
        wb.create_sheet(spec.sheet)
        return
    ws = wb[spec.sheet]
    if spec.action == "duplicate":
        if not spec.new_name or spec.new_name.casefold() in {n.casefold() for n in wb.sheetnames}:
            raise ValueError("Supply an unused worksheet name")
        validate_sheet_name(spec.new_name)
        if ws._charts or ws._images:
            raise ValueError("Copying a worksheet containing drawings is unsupported")
        clone = wb.copy_worksheet(ws)
        clone.title = spec.new_name
        clone.data_validations = deepcopy(ws.data_validations)
        for original in ws.tables.values():
            duplicate = deepcopy(original)
            number = 1
            while wb._duplicate_name(f"{original.name}_copy{number}"):
                number += 1
            duplicate.name = duplicate.displayName = f"{original.name}_copy{number}"
            clone.add_table(duplicate)
    elif spec.action == "switch":
        wb.active = ws
    elif spec.action == "reorder":
        if spec.position > len(wb.worksheets):
            raise ValueError("Position exceeds worksheet count")
        wb.move_sheet(ws, offset=spec.position-1-wb.index(ws))
    elif spec.action == "unhide":
        ws.sheet_state = "visible"
    else:
        if not any(other != ws and other.sheet_state == "visible" for other in wb):
            raise ValueError("Keep at least one visible worksheet")
        ws.sheet_state = "hidden"


def grid(ws, spec):
    x, y, xx, yy = area(spec.cell_range)
    action = spec.action
    if action in {"freeze", "unfreeze"}:
        ws.freeze_panes = None if action == "unfreeze" else ws.cell(y,x)
    elif action == "merge":
        selection = CellRange(spec.cell_range)
        if any(not selection.isdisjoint(merged) for merged in ws.merged_cells.ranges):
            raise ValueError("Range overlaps an existing merged range")
        if any(ws.cell(row, col).value is not None for row, col in selection.cells
               if (row, col) != (y, x)):
            raise ValueError("Only the top-left cell may contain data when merging")
        ws.merge_cells(spec.cell_range)
    elif action == "unmerge":
        ws.unmerge_cells(spec.cell_range)
    elif action == "move":
        dx, dy, _, _ = area(spec.destination)
        bounds(f"{get_column_letter(dx+xx-x)}{dy+yy-y}")
        if (dx, dy) == (x, y):
            return
        selection = CellRange(spec.cell_range)
        moved_merges = [r for r in ws.merged_cells.ranges if not selection.isdisjoint(r)]
        if any(not selection.issuperset(r) for r in moved_merges):
            raise ValueError("Select the entire merged range to move it")
        for row in range(dy, dy+yy-y+1):
            for col in range(dx, dx+xx-x+1):
                if x <= col <= xx and y <= row <= yy:
                    continue
                cell = ws.cell(row, col)
                if cell.value is not None or cell.coordinate in ws.merged_cells:
                    raise ValueError("Destination contains data or merged cells")
        ws.move_range(spec.cell_range, rows=dy-y, cols=dx-x, translate=True)
        # Remove all old coordinates before shifting any ranges into overlapping positions.
        ws.merged_cells.ranges.difference_update(moved_merges)
        for merged in moved_merges:
            merged.shift(col_shift=dx-x, row_shift=dy-y)
            ws.merged_cells.add(merged)
    elif action in {"height", "hide_rows", "show_rows", "group_rows"}:
        for i in range(y, yy+1):
            dim = ws.row_dimensions[i]
            if action == "height":
                dim.height = spec.size
            elif action == "group_rows":
                dim.outlineLevel = 1
            else:
                dim.hidden = action == "hide_rows"
    else:
        for i in range(x, xx+1):
            dim = ws.column_dimensions[get_column_letter(i)]
            if action == "width":
                dim.width = min(255, spec.size)
            elif action == "autofit":
                dim.width = min(255, 2+max(len(str(ws.cell(j,i).value)) if ws.cell(j,i).value is not None else 0 for j in range(y,yy+1)))
            elif action == "group_columns":
                dim.outlineLevel = 1
            else:
                dim.hidden = action == "hide_columns"


def transfer(wb, spec):
    from openpyxl.utils import quote_sheetname
    ws, target = wb[spec.sheet], wb[spec.destination_sheet]
    x,y,xx,yy = area(spec.cell_range)
    dx,dy,_,_ = area(spec.destination)
    end = f"{get_column_letter(dx+xx-x)}{dy+yy-y}"
    bounds(end)
    if ws == target and not CellRange(spec.cell_range).isdisjoint(CellRange(f"{spec.destination}:{end}")):
        raise ValueError("Use disjoint source and destination ranges")
    differences = []
    for row in ws.iter_rows(min_col=x,min_row=y,max_col=xx,max_row=yy):
        for src in row:
            dst = target.cell(dy+src.row-y,dx+src.column-x)
            if spec.mode == "compare":
                if src.value != dst.value or src._style != dst._style:
                    differences.append({"source":src.coordinate,"destination":dst.coordinate,
                                        "source_value":src.value,"destination_value":dst.value,
                                        "style_changed":src._style != dst._style})
            elif spec.mode == "link":
                dst.value = f"={quote_sheetname(ws.title)}!{src.coordinate}"
            else:
                try:
                    dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate) if src.data_type=="f" else src.value
                except TranslatorError as exc:
                    raise ValueError(f"A relative formula in {src.coordinate} would refer outside the worksheet "
                                     "at the destination. Choose a different destination or use mode=link") from exc
                dst._style = copy(src._style)
                dst.comment = copy(src.comment)
    if spec.mode == "compare":
        return {"count":len(differences),"differences":differences[:100],"truncated":len(differences)>100}


def table_edit(ws, spec):
    table = ws.tables[spec.table_name]
    x,y,xx,yy = area(table.ref)
    if spec.action == "delete_with_values":
        del ws.tables[table.name]
        for row in ws.iter_rows(min_row=y,max_row=yy,min_col=x,max_col=xx):
            for cell in row:
                cell.value = None
        return
    dx,dy,_,_ = area(spec.destination)
    ref = f"{spec.destination}:{get_column_letter(dx+xx-x)}{dy+yy-y}"
    area(ref)
    if any(not CellRange(ref).isdisjoint(CellRange(ws.tables[n].ref)) for n in ws.tables):
        raise ValueError("Destination overlaps an existing table")
    for row in ws[ref]:
        if any(c.value is not None for c in row):
            raise ValueError("Choose an empty destination")
    for i in range(xx-x+1):
        ws.cell(dy,dx+i).value = ws.cell(y,x+i).value
    clone = Table(displayName=spec.new_name, ref=ref)
    clone.tableStyleInfo = copy(table.tableStyleInfo)
    ws.add_table(clone)


def consolidate(wb, spec):
    from openpyxl.utils import quote_sheetname
    if spec.destination_sheet.casefold() in {s.casefold() for s in wb.sheetnames}:
        raise ValueError("Choose a new master worksheet name")
    if len(set(spec.sheets)) != len(spec.sheets):
        raise ValueError("List each source sheet once")
    master = wb.create_sheet(spec.destination_sheet)
    header = None
    for title in spec.sheets:
        ws = wb[title]
        area(ws.calculate_dimension())
        columns = [c.value for c in ws[1]]
        while columns and columns[-1] is None:
            columns.pop()
        if header is None:
            header = columns
            master.append(header)
        elif columns != header:
            raise ValueError("Source worksheet headers must match")
        for row in ws.iter_rows(min_row=2):
            master.append([f"={quote_sheetname(title)}!{c.coordinate}" for c in row[:len(header)]])


def edit(path, name, spec):
    if name == "add_cell_comment" and path.suffix.lower() != ".xlsx":
        raise ValueError("Cell comments require an XLSX workbook")
    wb = load_workbook(path)
    try:
        if name == "add_cell_comment":
            x, y, _, _ = bounds(spec.cell)
            cell = wb[spec.sheet].cell(y, x)
            if cell.comment is not None:
                raise ValueError("This cell already has a comment")
            if not spec.text.strip():
                raise ValueError("Enter comment text")
            cell.comment = Comment(spec.text, spec.author)
        elif name == "consolidate_sheets":
            consolidate(wb,spec)
        elif name == "manage_sheet":
            manage(wb,spec)
        elif name == "grid_layout":
            grid(wb[spec.sheet],spec)
        elif name == "table_contents":
            table_edit(wb[spec.sheet],spec)
        else:
            result = transfer(wb,spec)
            if spec.mode == "compare":
                return result
        wb.save(path)
    finally:
        wb.close()
