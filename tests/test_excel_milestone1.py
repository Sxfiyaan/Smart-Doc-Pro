import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from backend.excel import workbook as ops
from backend.tools.excel_tools import rename_sheet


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


@pytest.mark.parametrize("second", ["B8:D8", "A8:C8"])
def test_merge_rejects_overlap(source, second):
    args = dict(sheet="January", action="merge")
    edit(source, "grid_layout", cell_range="A8:C8", **args)
    original = source.read_bytes()
    with pytest.raises(ValueError, match="overlaps an existing merged range"):
        edit(source, "grid_layout", cell_range=second, **args)
    assert source.read_bytes() == original
    assert str(load_workbook(source).active.merged_cells) == "A8:C8"


@pytest.mark.parametrize("destination", ["B2", "B3", "D4", "E4"])
def test_move_checks_destination(source, destination):
    edit(source, "grid_layout", sheet="January", action="merge", cell_range="D4:E4")
    args = dict(sheet="January", action="move", cell_range="A2:A3")
    original = source.read_bytes()
    with pytest.raises(ValueError, match="Destination contains data"):
        edit(source, "grid_layout", destination=destination, **args)
    assert source.read_bytes() == original
    edit(source, "grid_layout", destination="A3", **args)
    ws = load_workbook(source).active
    assert ws["A2"].value is None and ws["A3"].value == "Company"


@pytest.mark.parametrize("ref", ["A1:B1", "A3:B3"])
def test_merge_preserves_values(source, ref):
    args = dict(sheet="January", action="merge")
    original = source.read_bytes()
    with pytest.raises(ValueError, match="top-left"):
        edit(source, "grid_layout", cell_range=ref, **args)
    assert source.read_bytes() == original
    edit(source, "grid_layout", cell_range="B3:C3", **args)
    assert load_workbook(source).active["B3"].value == "=B2+1"


@pytest.mark.parametrize("action", ["create", "duplicate", "rename"])
@pytest.mark.parametrize("name", ["x"*32, "History", "history", " ", "", "'start", "end'", "a/b",
                                  "x"*31, "Archive 2026"])
def test_worksheet_names(source, action, name):
    def apply():
        if action == "rename":
            rename_sheet(source, "February", name)
        elif action == "create":
            edit(source, "manage_sheet", action=action, sheet=name)
        else:
            edit(source, "manage_sheet", action=action, sheet="February", new_name=name)

    if name in ("x"*31, "Archive 2026"):
        apply()
        assert name in load_workbook(source).sheetnames
    else:
        with pytest.raises(ValueError):
            apply()


def test_move_relocates_contained_merges(source):
    wb = load_workbook(source)
    ws = wb.active
    ws["D4"] = "=B2+1"
    ws["D5"] = "Total"
    for ref in ("D4:E4", "D5:F5", "H4:I4"):
        ws.merge_cells(ref)
    wb.save(source)

    edit(source, "grid_layout", sheet="January", action="move", cell_range="D4:F5", destination="C5")
    ws = load_workbook(source).active
    assert {r.coord for r in ws.merged_cells.ranges} == {"C5:D5", "C6:E6", "H4:I4"}
    assert ws["C5"].value == "=A3+1" and ws["C6"].value == "Total"
    assert ws["D4"].value is None


def test_move_rejects_partial_merge(source):
    edit(source, "grid_layout", sheet="January", action="merge", cell_range="D4:F4")
    original = source.read_bytes()
    with pytest.raises(ValueError, match="entire merged range"):
        edit(source, "grid_layout", sheet="January", action="move", cell_range="E4:F4", destination="A8")
    assert source.read_bytes() == original


def test_duplicate_preserves_data_validation(source):
    wb = load_workbook(source)
    rule = DataValidation(type="whole", operator="between", formula1="1", formula2="5",
                          showErrorMessage=True, error="Enter 1 to 5")
    rule.add("C2:C10")
    rule.add("E2")
    wb.active.add_data_validation(rule)
    wb.save(source)

    edit(source, "manage_sheet", sheet="January", action="duplicate", new_name="Archive")
    wb = load_workbook(source)
    assert wb["January"].data_validations.dataValidation == [rule]
    assert wb["Archive"].data_validations == wb["January"].data_validations


def test_consolidate_uses_header_width(source):
    wb = load_workbook(source)
    for ws in wb:
        ws["C1"], ws["D1"] = "Region", "Tax"
    wb.active["E2"] = "=B2*2"
    wb.save(source)
    args = dict(sheets=["January", "February"], destination_sheet="Master")
    edit(source, "consolidate_sheets", **args)
    wb = load_workbook(source)
    assert wb["Master"].max_column == 4
    assert wb["Master"]["D4"].value == "='February'!D2"
    wb["February"]["C1"], wb["February"]["D1"] = "Tax", "Region"
    wb.save(source)
    with pytest.raises(ValueError, match="Source worksheet headers must match"):
        edit(source, "consolidate_sheets", sheets=args["sheets"], destination_sheet="Another")


def test_empty_csv_pdf_error(tmp_path):
    path = tmp_path / "empty.csv"
    path.write_bytes(b"")
    with pytest.raises(ValueError, match="no data to export to PDF"):
        ops.output(path, tmp_path / "empty.pdf", ops.Export(file_id="demo", format="pdf"))


def test_relative_formula_copy_error(source):
    args = dict(sheet="January", cell_range="B3", destination_sheet="February", destination="B1")
    with pytest.raises(ValueError, match="relative formula in B3 would refer outside.*mode=link"):
        edit(source, "transfer_range", mode="copy", **args)
    edit(source, "transfer_range", mode="link", **args)
    assert load_workbook(source)["February"]["B1"].value == "='January'!B3"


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
