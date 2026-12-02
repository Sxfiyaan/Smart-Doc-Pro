from zipfile import ZipFile

import pytest
from openpyxl import Workbook,load_workbook

from backend.excel import reporting


@pytest.fixture
def path(tmp_path):
    p=tmp_path/"source.xlsx"
    wb=Workbook()
    ws=wb.active
    for row in [["Month","Revenue","Cost"],["Jan",10,5],["Feb",15,6],["Jan",5,2]]:
        ws.append(row)
    ws["E2"]=3
    ws["F2"]="=E2*2+1"
    wb.save(p)
    return p


def run(p,name,**args):
    reporting.execute(p,name,dict(file_id="f",sheet="Sheet",**args))


@pytest.mark.parametrize("agg,total",[("sum",30),("count",3),("min",5),("max",15),("average",10)])
def test_pivot_group_modes(path,agg,total):
    args=dict(cell_range="A1:C4",group_column="Month",value_column="Revenue",aggregate=agg)
    run(path,"pivot_summary",action="pivot",destination_sheet="Pivot",**args)
    wb=load_workbook(path)
    pt=wb["Pivot"]._pivots[0]
    assert pt.cache.records.count==3 and pt.cache.cacheSource.worksheetSource.ref=="A1:C4"
    assert wb["Pivot"]["B4"].value==total and pt.dataFields[0].subtotal==agg
    run(path,"pivot_summary",action="update_pivot",destination_sheet="Pivot",**{**args,"aggregate":"sum","value_column":"Cost"})
    assert load_workbook(path)["Pivot"]["B4"].value==13
    run(path,"pivot_summary",action="summary",destination_sheet="Totals",**args)
    assert load_workbook(path)["Totals"]["B4"].value==total


@pytest.mark.parametrize("kind",["bar","line","pie","scatter","waterfall","combo"])
def test_chart_lifecycle(path,kind):
    args=dict(kind=kind,cell_range="A1:C4" if kind=="combo" else "A1:B4",title="Revenue",color="0055CC",labels=True)
    run(path,"edit_chart",action="create",**args)
    with ZipFile(path) as z:
        xml=z.read("xl/charts/chart1.xml")
        assert b"Revenue" in xml and b"0055CC" in xml
        if kind=="combo": assert b"lineChart" in xml and b"barChart" in xml
    run(path,"edit_chart",action="replace",**{**args,"title":"Forecast"})
    with ZipFile(path) as z: assert b"Forecast" in z.read("xl/charts/chart1.xml")
    run(path,"edit_chart",action="delete")
    assert not load_workbook(path).active._charts


@pytest.mark.parametrize("kind",["icons","color_scale","highlight","dropdown","whole","decimal"])
def test_range_rules(path,kind):
    run(path,"range_rule",cell_range="B2:B4",kind=kind,operator="between",threshold=1,upper=20,choices=["low","high"])
    ws=load_workbook(path).active
    if kind in {"icons","color_scale","highlight"}:
        rule=ws.conditional_formatting["B2:B4"][0]
        assert rule.type=={"icons":"iconSet","color_scale":"colorScale","highlight":"cellIs"}[kind]
    else:
        rule=ws.data_validations.dataValidation[0]
        assert str(rule.sqref)=="B2:B4" and rule.showErrorMessage


@pytest.mark.parametrize("action,values,expected",[("scenarios",[1,2,3],7),("sensitivity",[5,10],21),("goal_seek",[1,30],41)])
def test_what_if_baseline(path,action,values,expected):
    run(path,"what_if",action=action,values=values,input_cell="E2",result_cell="F2",destination_sheet="Model",target=41)
    wb=load_workbook(path)
    assert wb.active["E2"].value==3 and wb.active["F2"].value=="=E2*2+1"
    assert wb["Model"].cell(wb["Model"].max_row,3).value==pytest.approx(expected)


def test_comments_protection(path):
    for a in ["add","reply","resolve"]:
        run(path,"cell_note",action=a,cell="A2",author="Jane",text=a)
    assert load_workbook(path).active["A2"].comment.text=="add\n[Jane] reply\n[Jane] Resolved"
    for a in ["unlock_range","lock_formulas","protect_sheet"]:
        run(path,"sheet_protection",action=a,cell_range="E2:F2")
    ws=load_workbook(path).active
    assert not ws["E2"].protection.locked and ws["F2"].protection.locked and ws.protection.sheet
    run(path,"sheet_protection",action="unprotect_sheet")
    run(path,"sheet_protection",action="lock_range",cell_range="E2")
    assert load_workbook(path).active["E2"].protection.locked


def test_bad_goal_and_existing_output_leave_file_intact(path):
    before=path.read_bytes()
    with pytest.raises(ValueError,match="bracketed"):
        run(path,"what_if",action="goal_seek",values=[1,2],input_cell="E2",result_cell="F2",destination_sheet="Model",target=100)
    assert before==path.read_bytes()


def test_native_thread_add_reply_resolve(path):
    from lxml import etree
    with ZipFile(path) as z: original=z.read("xl/worksheets/sheet1.xml")
    for action,author,text in [("add","Sam","Check this"),("reply","Alex","Confirmed"),("resolve","Sam","")]:
        run(path,"cell_thread",action=action,cell="A2",author=author,text=text)
    with ZipFile(path) as z:
        assert original==z.read("xl/worksheets/sheet1.xml")
        thread=etree.fromstring(z.read("xl/threadedComments/threadedComment1.xml"))
        people=etree.fromstring(z.read("xl/persons/person1.xml"))
        assert thread[0].get("done")=="1" and thread[1].get("parentId")==thread[0].get("id")
        assert thread[1].get("personId")==people[1].get("id")
        assert [e[0].text for e in thread]==["Check this","Confirmed"]


def test_chart_restyle_preserves_sources_and_anchor(path):
    run(path,"edit_chart",action="create",kind="line",cell_range="A1:B4",anchor="K4",title="Sales")
    run(path,"edit_chart",action="restyle",title="Actual sales",labels=True,series_names=["Actual"])
    graph=load_workbook(path).active._charts[0]
    assert graph.anchor._from.col==10 and graph.anchor._from.row==3
    assert graph.series[0].val.numRef.f.endswith("$B$2:$B$4")
    assert graph.series[0].tx.v=="Actual" and graph.dLbls.showVal
