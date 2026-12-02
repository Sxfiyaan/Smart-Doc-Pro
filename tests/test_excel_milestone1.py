import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table

from backend.excel import workbook as ops


@pytest.fixture
def source(tmp_path):
    p = tmp_path / "sales.xlsx"
    wb = Workbook()
    for ws in (wb.active, wb.create_sheet("February")):
        ws.append(["Name", "Amount"])
        ws.append(["Company", 12])
    wb.active.title = "January"
    wb.active["B3"] = "=B2+1"
    wb.active["B3"].comment = Comment("Forecast", "Sales")
    wb.active["B3"].font = Font(bold=True)
    wb.active.add_table(Table(displayName="SalesData", ref="A1:B3"))
    wb.save(p)
    return p


def edit(path, name, **kwargs):
    model = ops.CATALOG[name][0]
    return ops.edit(path, name, model(file_id="demo", **kwargs))


def test_lifecycle(source, tmp_path):
    def export(path, fmt, name):
        dest = tmp_path / name
        ops.output(path, dest, ops.Export(file_id="f",format=fmt))
        return dest
    assert export(source, "duplicate", "copy.xlsx").read_bytes() == source.read_bytes()
    csv = export(source, "csv", "sales.csv")
    assert "Company,12" in csv.read_text(encoding="utf-8-sig")
    restored = load_workbook(export(csv, "xlsx", "restored.xlsx"))
    assert restored.active["B3"].data_type == "s"
    assert export(source, "pdf", "sales.pdf").read_bytes().startswith(b"%PDF")


def test_sheets_and_linked_master(source):
    for action, sheet, args in [
        ("duplicate","January",{"new_name":"Copy"}), ("create","Empty",{}),
        ("reorder","Copy",{"position":1}), ("hide","Empty",{}),
        ("unhide","Empty",{}), ("switch","February",{})]:
        edit(source,"manage_sheet",action=action,sheet=sheet,**args)
    edit(source,"consolidate_sheets",sheets=["January","February"],destination_sheet="Master")
    wb = load_workbook(source)
    assert wb.sheetnames[0] == "Copy" and wb.active.title == "February"
    assert len(wb["Copy"].tables) == 1 and wb["Empty"].sheet_state == "visible"
    assert wb["Master"]["B4"].value == "='February'!B2"


def test_grid_and_fidelity(source):
    for action, ref, args in [
        ("freeze","A3",{}), ("autofit","A1:B3",{}), ("width","C1",{"size":22}),
        ("height","C2",{"size":33}), ("merge","D1:E1",{}), ("unmerge","D1:E1",{}),
        ("group_rows","A2:A3",{}), ("hide_rows","A2",{}), ("show_rows","A2",{}),
        ("group_columns","C1:D1",{}), ("hide_columns","C1",{}), ("show_columns","C1",{}),
        ("move","A2:B2",{"destination":"E2"})]:
        edit(source,"grid_layout",sheet="February",action=action,cell_range=ref,**args)
    wb = load_workbook(source)
    ws = wb["February"]
    assert ws.freeze_panes == "A3" and ws.column_dimensions["A"].width == 9
    assert ws["E2"].value == "Company" and ws.row_dimensions[2].height == 33
    assert ws.row_dimensions[2].outlineLevel == 1 and not ws.row_dimensions[2].hidden
    cell = wb["January"]["B3"]
    assert cell.value == "=B2+1" and cell.font.bold and cell.comment.text == "Forecast"


def test_compare_accept_and_sync(source):
    args = dict(sheet="January",cell_range="B3",destination_sheet="February",destination="B3")
    assert edit(source,"transfer_range",mode="compare",**args)["count"] == 1
    edit(source,"transfer_range",mode="accept",**args)
    assert edit(source,"transfer_range",mode="compare",**args)["count"] == 0
    edit(source,"transfer_range",mode="link",**args)
    assert load_workbook(source)["February"]["B3"].value == "='January'!B3"


def test_duplicate_empty_and_delete(source):
    edit(source,"table_contents",sheet="January",table_name="SalesData",action="duplicate_empty",
         new_name="BlankSales",destination="D1")
    edit(source,"table_contents",sheet="January",table_name="SalesData",action="delete_with_values")
    ws = load_workbook(source).active
    assert list(ws.tables) == ["BlankSales"]
    assert ws["A1"].value is None and ws["D1"].value == "Name" and ws["E2"].value is None
