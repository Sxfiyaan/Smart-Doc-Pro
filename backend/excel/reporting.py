"""Excel reporting, rules, scenarios, notes and sheet protection."""
import ast
import math
import operator
import re
from collections import defaultdict
from copy import copy
from statistics import mean
from typing import Literal
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, IconSetRule
from openpyxl.pivot import cache, record
from openpyxl.pivot import table as pivot
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from pydantic import Field

from backend.excel.threads import edit_thread
from backend.excel.advanced import Range
from backend.excel.workbook import Sheet, area


class Summary(Range):
    action: Literal["summary", "pivot", "update_pivot"]
    group_column: str
    value_column: str
    aggregate: Literal["sum", "count", "average", "min", "max"] = "sum"
    destination_sheet: str
    name: str = Field(default="SmartDocPivot", pattern=r"^[A-Za-z_][A-Za-z0-9_]*$")


class Chart(Sheet):
    action: Literal["create", "replace", "restyle", "delete"]
    index: int = Field(default=1, ge=1)
    kind: Literal["bar", "line", "pie", "scatter", "combo", "waterfall"] = "bar"
    cell_range: str | None = None
    anchor: str = "H2"
    title: str = ""
    x_title: str = ""
    y_title: str = ""
    labels: bool = False
    color: str | None = Field(default=None, pattern=r"^[A-Fa-f0-9]{6}$")
    style: int = Field(default=10, ge=1, le=48)
    series_names: list[str] = Field(default_factory=list)


class Rule(Range):
    kind: Literal["color_scale", "icons", "highlight", "dropdown", "whole", "decimal"]
    choices: list[str] = Field(default_factory=list)
    operator: Literal["equal", "greaterThan", "lessThan", "between"] = "greaterThan"
    threshold: float = 0
    upper: float | None = None
    color: str = Field(default="FF9999",pattern=r"^[A-Fa-f0-9]{6}$")


class Scenario(Sheet):
    action: Literal["scenarios", "sensitivity", "goal_seek"]
    input_cell: str
    result_cell: str
    destination_sheet: str
    values: list[float] = Field(default_factory=list,max_length=1000)
    target: float | None = None


class Note(Sheet):
    action: Literal["add", "reply", "resolve"]
    cell: str
    text: str = ""
    author: str = "SmartDoc"


class Protection(Sheet):
    action: Literal["protect_sheet", "unprotect_sheet", "lock_range", "unlock_range", "lock_formulas"]
    cell_range: str | None = None


CATALOG = {
    "pivot_summary": (Summary,"Build a grouped summary with a grand total or native PivotTable on a new worksheet. Update an existing pivot by name on its output sheet."),
    "edit_chart": (Chart,"Create, replace, restyle, or delete an Excel chart. Restyle preserves its data and changes only specified presentation fields. Index is one-based. Supply full settings and source range for create/replace. First column is categories, remaining columns are series; combo needs two series."),
    "range_rule": (Rule,"Add a conditional color scale, traffic-light icons, value highlight, dropdown, or numeric input constraint."),
    "what_if": (Scenario,"Model one numeric input and one arithmetic formula result on the same worksheet. Write results on a new sheet. Scenarios needs Base/Bull/Bear input values in that order; goal_seek needs two bracketing values and a target."),
    "cell_thread": (Note,"Add, reply to or resolve a native Excel threaded comment on one cell."),
    "cell_note": (Note,"Add or append a reply to a classic cell note, or mark it resolved. Preserves the prior note text."),
    "sheet_protection": (Protection,"Protect or unprotect a worksheet without a password, lock/unlock a cell range or lock formula cells in a range. Flags take effect when sheet protection is enabled."),
}


def single(address):
    x,y,xx,yy = area(address)
    if ":" in address or (x,y)!=(xx,yy):
        raise ValueError("Select one cell")
    return x,y


def new_sheet(wb, title):
    if title.casefold() in {n.casefold() for n in wb.sheetnames}:
        raise ValueError("Choose a new output sheet to preserve existing data")
    return wb.create_sheet(title)


def summarize(wb, ws, spec):
    x,y,xx,yy = area(spec.cell_range)
    rows = list(ws.iter_rows(min_col=x,max_col=xx,min_row=y,max_row=yy,values_only=True))
    headers = rows.pop(0)
    if not rows or any(not isinstance(h,str) or not h.strip() for h in headers) or len(set(headers))!=len(headers):
        raise ValueError("Use a nonempty table with unique text headers")
    group, value = headers.index(spec.group_column), headers.index(spec.value_column)
    if group == value:
        raise ValueError("Choose separate grouping and measure columns")
    groups = defaultdict(list)
    indexes = [{} for _ in headers]
    records = []
    for row in rows:
        refs = []
        for i,v in enumerate(row):
            if type(v) not in (str,int,float) or isinstance(v,str) and v.startswith("="):
                raise ValueError("Pivot source must contain text or numeric values without blanks or formulas")
            refs.append(record.Index(v=indexes[i].setdefault(v,len(indexes[i]))))
        records.append(record.Record(_fields=refs))
        groups[row[group]].append(row[value])
    agg = {"sum":sum,"average":mean,"count":len,"min":min,"max":max}[spec.aggregate]
    if spec.aggregate != "count" and any(type(row[value]) not in (int,float) for row in rows):
        raise ValueError("Select a numeric measure or use count")
    caption = f"{spec.aggregate.title()} of {spec.value_column}"
    data = [[spec.group_column,caption], *[[k,agg(v)] for k,v in groups.items()],
            ["Grand Total",agg([row[value] for row in rows])]]
    if spec.action == "update_pivot":
        dest = wb[spec.destination_sheet]
        old = next((p for p in dest._pivots if p.name==spec.name),None)
        if old is None or dest == ws or not old.location.ref.startswith("A1:"):
            raise ValueError("Choose a SmartDoc pivot on a separate sheet")
        old_bounds = area(old.location.ref)
        if old_bounds[2]!=2 or any(dest.cell(i,j).value is not None for i in range(old_bounds[3]+1,len(data)+1) for j in (1,2)):
            raise ValueError("Updated pivot would overwrite other content")
        dest._pivots.remove(old)
        for row in dest[old.location.ref]:
            for c in row: c.value=None
    else:
        dest = new_sheet(wb,spec.destination_sheet)
    for i,row in enumerate(data,1):
        for j,v in enumerate(row,1): dest.cell(i,j).value=v
    if spec.action=="summary": return
    if any(p.name.casefold()==spec.name.casefold() for tab in wb for p in tab._pivots):
        raise ValueError("Pivot name already exists")
    fields = []
    for h, entries in zip(headers,indexes):
        numeric = all(type(v) in (int,float) for v in entries)
        shared = cache.SharedItems(_fields=[cache.Text(v=v) if isinstance(v,str) else cache.Number(v=v) for v in entries],
                                   containsString=any(isinstance(v,str) for v in entries),
                                   containsNumber=any(type(v) in (int,float) for v in entries),
                                   containsSemiMixedTypes=not numeric,containsMixedTypes=len({isinstance(v,str) for v in entries})>1)
        fields.append(cache.CacheField(name=h,sharedItems=shared))
    source = cache.CacheSource(type="worksheet",worksheetSource=cache.WorksheetSource(ref=spec.cell_range,sheet=ws.title))
    pc = cache.CacheDefinition(cacheSource=source,cacheFields=fields,recordCount=len(rows),refreshOnLoad=True)
    pc.records = record.RecordList(r=records)
    pf = [pivot.PivotField(showAll=False) for _ in headers]
    pf[value].dataField=True
    pf[group]=pivot.PivotField(axis="axisRow",showAll=False,items=[pivot.FieldItem(x=i) for i in range(len(groups))]+[pivot.FieldItem(t="default")])
    pt = pivot.TableDefinition(name=spec.name,cacheId=1,dataCaption="Values",pivotFields=pf,
                               location=pivot.Location(ref=f"A1:B{len(data)}",firstHeaderRow=1,firstDataRow=1,firstDataCol=1),
                               rowFields=[pivot.RowColField(x=group)],
                               rowItems=[pivot.RowColItem(x=[pivot.Index(v=i)]) for i in range(len(groups))]+[pivot.RowColItem(t="grand",x=[pivot.Index()])],
                               colItems=[pivot.RowColItem(t="data",x=[pivot.Index()])],
                               dataFields=[pivot.DataField(name=caption,fld=value,subtotal=spec.aggregate)])
    pt.cache=pc
    dest.add_pivot(pt)


def chart(wb,ws,s):
    if s.action in {"replace","restyle","delete"} and s.index>len(ws._charts):
        raise ValueError("Chart index exceeds chart count")
    if s.action=="delete":
        del ws._charts[s.index-1]
        return
    if s.action=="restyle":
        chart_style(ws._charts[s.index-1],s,existing=True)
        return
    x,y,xx,yy=area(s.cell_range)
    single(s.anchor)
    if xx==x or yy==y: raise ValueError("Select headers, categories and at least one data series")
    if s.kind in {"pie","waterfall"} and xx!=x+1: raise ValueError("Select exactly one data series")
    if s.kind=="combo" and xx!=x+2: raise ValueError("Combo chart needs one bar and one line series")
    graph = {"bar":BarChart,"line":LineChart,"scatter":ScatterChart,"pie":PieChart,"waterfall":BarChart,"combo":BarChart}[s.kind]()
    src=ws
    if s.kind=="waterfall":
        # Excel-compatible floating columns: transparent offset plus increases/decreases.
        title="_Waterfall"
        i=1
        while title in wb.sheetnames:
            i+=1
            title=f"_Waterfall{i}"
        src=wb.create_sheet(title)
        src.sheet_state="hidden"
        src.append(["Category","Offset","Increase","Decrease"])
        total=0
        for r in range(y+1,yy+1):
            delta=ws.cell(r,x+1).value
            if type(delta) not in (int,float) or total+delta<0:
                raise ValueError("Waterfall requires numeric changes with a nonnegative running total")
            src.append([ws.cell(r,x).value,min(total,total+delta),max(delta,0),max(-delta,0)])
            total+=delta
        x,y,xx,yy=1,1,4,yy-y+1
        graph.grouping="stacked"
        graph.overlap=100
        graph.visible_cells_only=False
    cats=Reference(src,min_col=x,min_row=y+1,max_row=yy)
    for col in range(x+1,xx+1):
        ref=Reference(src,min_col=col,min_row=y,max_row=yy)
        if s.kind=="scatter":
            graph.series.append(Series(ref,cats,title_from_data=True))
        elif s.kind=="combo" and col==xx:
            line=LineChart()
            line.add_data(ref,titles_from_data=True)
            line.set_categories(cats)
            graph+=line
        else:
            graph.add_data(ref,titles_from_data=True)
    if s.kind!="scatter": graph.set_categories(cats)
    if s.kind=="waterfall":
        graph.series[0].graphicalProperties.noFill=True
        graph.series[0].graphicalProperties.line.noFill=True
    chart_style(graph,s)
    if s.action=="replace":
        graph.anchor=s.anchor
        ws._charts[s.index-1]=graph
    else:
        ws.add_chart(graph,s.anchor)


def chart_style(graph,s,existing=False):
    from openpyxl.chart.series import SeriesLabel
    fields=s.model_fields_set
    if not existing or "title" in fields: graph.title=s.title or None
    if not existing or "style" in fields: graph.style=s.style
    if hasattr(graph,"x_axis"):
        if not existing or "x_title" in fields: graph.x_axis.title=s.x_title or None
        if not existing or "y_title" in fields: graph.y_axis.title=s.y_title or None
    series=[series for layer in graph._charts for series in layer.series]
    if s.series_names:
        if len(s.series_names)!=len(series): raise ValueError("Supply one name per chart series")
        for item,name in zip(series,s.series_names):
            item.tx=SeriesLabel(v=name)
    for layer in graph._charts:
        if "labels" in fields:
            layer.dLbls=DataLabelList() if s.labels else None
            if s.labels: layer.dLbls.showVal=True
        if s.color:
            for item in layer.series:
                if item.graphicalProperties.noFill: continue
                item.graphicalProperties.solidFill=s.color
                item.graphicalProperties.line.solidFill=s.color


def rule(ws,s):
    area(s.cell_range)
    if s.kind=="color_scale":
        obj=ColorScaleRule(start_type="min",start_color="FFFFFF",end_type="max",end_color=s.color)
    elif s.kind=="icons":
        obj=IconSetRule("3TrafficLights1","percent",[0,33,67])
    elif s.kind=="highlight":
        if s.operator=="between" and s.upper is None: raise ValueError("Supply an upper threshold")
        obj=CellIsRule(operator=s.operator,formula=[str(s.threshold)]+([str(s.upper)] if s.operator=="between" else []),
                       fill=PatternFill("solid",fgColor=s.color))
    else:
        if s.kind=="dropdown":
            choices=",".join(s.choices)
            if not choices or len(choices)>253 or any(not v or re.search('[,"\r\n]',v) for v in s.choices):
                raise ValueError("Supply short nonempty dropdown options without commas or quotes")
            obj=DataValidation(type="list",formula1=f'"{choices}"')
        else:
            if s.operator=="between" and s.upper is None: raise ValueError("Supply an upper threshold")
            obj=DataValidation(type=s.kind,operator=s.operator,formula1=str(s.threshold),
                               formula2=str(s.upper) if s.operator=="between" else None)
        obj.showErrorMessage=True
        obj.errorStyle="stop"
        obj.add(s.cell_range)
        ws.add_data_validation(obj)
        return
    ws.conditional_formatting.add(s.cell_range,obj)


def scenario(wb,ws,s):
    single(s.input_cell)
    single(s.result_cell)
    ops={ast.Add:operator.add,ast.Sub:operator.sub,ast.Mult:operator.mul,ast.Div:operator.truediv}
    parsed={}
    def evaluate(value):
        visiting=set()
        def cell(addr):
            addr=addr.upper()
            if addr==s.input_cell.upper().replace("$",""): return value
            if addr in visiting: raise ValueError("Circular formula")
            visiting.add(addr)
            v=ws[addr].value
            if type(v) in (int,float): result=v
            elif isinstance(v,str) and v.startswith("="):
                if addr not in parsed:
                    parsed[addr]=ast.parse(v[1:].replace("$","").strip(),mode="eval").body
                result=node(parsed[addr])
            else: raise ValueError("Scenario formulas support numeric cells and arithmetic only")
            visiting.remove(addr)
            return result
        def node(n):
            if isinstance(n,ast.Constant) and type(n.value) in (int,float): return n.value
            if isinstance(n,ast.Name) and re.fullmatch(r"[A-Za-z]{1,3}[1-9]\d*",n.id): return cell(n.id)
            if isinstance(n,ast.BinOp) and type(n.op) in ops: return ops[type(n.op)](node(n.left),node(n.right))
            if isinstance(n,ast.UnaryOp) and isinstance(n.op,(ast.USub,ast.UAdd)): return (-1 if isinstance(n.op,ast.USub) else 1)*node(n.operand)
            raise ValueError("Use +, -, *, /, parentheses and same-sheet cell references")
        result=cell(s.result_cell.replace("$",""))
        if not math.isfinite(result): raise ValueError("Nonfinite model result")
        return result
    values=s.values
    if not values: raise ValueError("Supply model input values")
    if s.action=="goal_seek":
        if len(values)!=2 or s.target is None: raise ValueError("Supply lower/upper bounds and target")
        a,b=values
        fa=evaluate(a)-s.target
        if a>=b or fa*(evaluate(b)-s.target)>0: raise ValueError("Target must be bracketed")
        for _ in range(80):
            mid=(a+b)/2
            fm=evaluate(mid)-s.target
            if abs(fm)<1e-8: break
            if fa*fm<=0: b=mid
            else: a,fa=mid,fm
        if abs(fm)>=1e-8: raise ValueError("Goal seek did not converge")
        values=[mid]
    if s.action=="scenarios" and len(values)!=3: raise ValueError("Supply three scenario inputs")
    dest=new_sheet(wb,s.destination_sheet)
    dest.append(["Scenario",s.input_cell,s.result_cell])
    for i,v in enumerate(values):
        dest.append([["Base","Bull","Bear"][i] if s.action=="scenarios" else s.action,v,evaluate(v)])


def execute(path,name,args):
    if path.suffix.lower()!=".xlsx": raise ValueError("Choose an XLSX workbook")
    spec=CATALOG[name][0].model_validate(args)
    if name=="cell_thread":
        single(spec.cell)
        return edit_thread(path,spec)
    with ZipFile(path) as package:
        if any(n.lower().startswith("xl/threadedcomments/") for n in package.namelist()):
            raise ValueError("This workbook has threaded comments that openpyxl cannot safely round-trip")
    wb=load_workbook(path)
    try:
        ws=wb[spec.sheet]
        if name=="pivot_summary": summarize(wb,ws,spec)
        elif name=="edit_chart": chart(wb,ws,spec)
        elif name=="range_rule": rule(ws,spec)
        elif name=="what_if": scenario(wb,ws,spec)
        elif name=="cell_note":
            single(spec.cell)
            c=ws[spec.cell]
            old=c.comment
            if spec.action=="add" and old: raise ValueError("Cell already has a note")
            if spec.action!="add" and not old: raise ValueError("Cell has no note")
            text="Resolved" if spec.action=="resolve" else spec.text.strip()
            if not text: raise ValueError("Supply note text")
            if old:
                note=copy(old)
                note.text+=f"\n[{spec.author}] {text}"
            else: note=Comment(text,spec.author)
            c.comment=note
        elif spec.action in {"protect_sheet","unprotect_sheet"}:
            if ws.protection.password or ws.protection.hashValue: raise ValueError("Password-protected sheets require the owner to unlock them in Excel")
            ws.protection.sheet=spec.action=="protect_sheet"
        else:
            if ws.protection.sheet: raise ValueError("Unprotect the worksheet before changing lock flags")
            x,y,xx,yy=area(spec.cell_range)
            for row in ws.iter_rows(min_col=x,min_row=y,max_col=xx,max_row=yy):
                for c in row:
                    if spec.action=="lock_formulas" and c.data_type!="f": continue
                    protection=copy(c.protection)
                    protection.locked=spec.action!="unlock_range"
                    c.protection=protection
        wb.save(path)
    finally:
        wb.close()
