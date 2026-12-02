from datetime import date
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from backend.excel.advanced import execute


@pytest.fixture
def sheet(tmp_path):
    path = tmp_path / "book.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Team", "Score", "Text"])
    for row in [["Zed","A",3," red "],["Ben","A",5,"blue"],["Ann","B",7,None]]:
        ws.append(row)
    ws["A3"].comment = Comment("Keep", "Reviewer")
    wb.save(path)
    return path


def run(path, tool, ref, **args):
    return execute(path,tool,dict(file_id="id",sheet="Sheet",cell_range=ref,**args))


def test_batch_and_clean(sheet):
    run(sheet,"batch_cells","C2:C4",action="series",start=0,step=2)
    run(sheet,"batch_cells","C2:C4",action="set_matching",match=0,value=None)
    run(sheet,"batch_cells","D2:D4",action="replace_text",match="red",value="green")
    run(sheet,"clean_data","D2:D4",action="trim")
    run(sheet,"clean_data","D2:D4",action="upper")
    run(sheet,"clean_data","D2:D4",action="fill_missing",value="Unknown")
    ws=load_workbook(sheet).active
    assert [c.value for c in ws["C"][1:]] == [None,2,4]
    assert [c.value for c in ws["D"][1:]] == ["GREEN","BLUE","Unknown"]


def test_csv_split_merge_date_currency(sheet):
    wb=load_workbook(sheet)
    wb.active["G1"]='"Last, First",Amount\nAlice,"$2,000"'
    wb.active["J1"]="Jan 01 2026"
    wb.save(sheet)
    run(sheet,"clean_data","G1:H2",action="parse_csv")
    run(sheet,"clean_data","H2",action="currency")
    run(sheet,"clean_data","G1:H1",action="merge",delimiter="|")
    run(sheet,"clean_data","G1:H1",action="split",delimiter="|")
    run(sheet,"clean_data","J1",action="date",date_format="%b %d %Y")
    ws=load_workbook(sheet).active
    assert [ws[x].value for x in ("G1","H1","H2")]==["Last, First","Amount",2000]
    assert ws["J1"].value.date()==date(2026,1,1)


def test_formula_write_explain_cache_and_repair(sheet):
    run(sheet,"edit_formulas","F2:F4",action="write",formula="=SUM(C2,1)")
    initial=sheet.read_bytes()
    info=run(sheet,"edit_formulas","F3",action="explain")["formulas"][0]
    assert info["references"]==["C3"] and info["functions"]==["SUM"]
    with pytest.raises(ValueError,match="cached"):
        run(sheet,"edit_formulas","F2:F4",action="freeze_values")
    assert sheet.read_bytes()==initial
    run(sheet,"edit_formulas","F3",action="repair",formula="=C3+2")
    assert load_workbook(sheet).active["F3"].value=="=C3+2"
    # Mimic an Excel-calculated cached result in the Office package.
    with ZipFile(sheet) as z:
        data={n:z.read(n) for n in z.namelist()}
    xml=data["xl/worksheets/sheet1.xml"].replace(b"<f>C3+2</f><v></v>",b"<f>C3+2</f><v>7</v>")
    data["xl/worksheets/sheet1.xml"]=xml
    with ZipFile(sheet,"w") as z:
        for n,b in data.items(): z.writestr(n,b)
    run(sheet,"edit_formulas","F3",action="freeze_values")
    assert load_workbook(sheet).active["F3"].value==7


def test_audit(sheet):
    wb=load_workbook(sheet)
    for i,v in enumerate(["=F2","=F1","=#REF!","=Missing!A1","='[Else.xlsx]Data'!A1","#NAME?","#VALUE!"],1):
        wb.active.cell(i,6,v)
    wb.save(sheet)
    before=sheet.read_bytes()
    issues=run(sheet,"audit_formulas","F1:F7")["issues"]
    reasons=" ".join(i["reason"] for i in issues)
    for expected in ["Circular","Broken","Missing worksheet","External","#NAME?","#VALUE!"]:
        assert expected in reasons
    assert sheet.read_bytes()==before


def test_query_sort_and_persist_filter(sheet):
    keys=[{"column":"Team"},{"column":"Score","descending":True}]
    conditions=[{"column":"Score","operator":"gt","value":3},{"column":"Team","operator":"eq","value":"A"}]
    before=sheet.read_bytes()
    for combine,wanted in [("all",["Ben"]),("any",["Ben","Zed","Ann"])]:
        result=run(sheet,"query_table","A1:D4",action="query",conditions=conditions,combine=combine,order=keys)
        assert [r[0] for r in result["rows"]]==wanted
    assert sheet.read_bytes()==before
    run(sheet,"query_table","A1:D4",action="sort",order=keys)
    ws=load_workbook(sheet).active
    assert ws["A2"].value=="Ben" and ws["A2"].comment.text=="Keep"
    run(sheet,"query_table","A1:D4",action="save_filter",conditions=conditions)
    ws=load_workbook(sheet).active
    assert ws.auto_filter.ref=="A1:D4" and ws.row_dimensions[3].hidden and not ws.row_dimensions[2].hidden


def test_parse_csv_into_excel_table(sheet):
    wb=load_workbook(sheet)
    wb.active["F1"]="Code,Price\nA,20"
    wb.save(sheet)
    run(sheet,"clean_data","F1:G2",action="parse_csv",table_name="Prices")
    assert load_workbook(sheet).active.tables["Prices"].ref=="F1:G2"


@pytest.mark.parametrize("tool,ref,args", [
    ("edit_formulas","C2",{"action":"write","formula":"=SUM(C4"}),
    ("clean_data","A2:B2",{"action":"date"}),
    ("query_table","A1:D4",{"action":"sort","order":[{"column":"Absent"}]}),
    ("query_table","A1:D4",{"action":"save_filter","combine":"any","conditions":[
        {"column":"Score","operator":"gt","value":0},{"column":"Name","operator":"eq","value":"Ben"}]}),
])
def test_invalid_edits_preserve_bytes(sheet, tool, ref, args):
    before=sheet.read_bytes()
    with pytest.raises(ValueError):
        run(sheet,tool,ref,**args)
    assert sheet.read_bytes()==before
