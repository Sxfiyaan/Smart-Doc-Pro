"""Inspect direct overwrites before executing a planner step."""
from docx import Document
from openpyxl import load_workbook

from backend.tools import excel_tools


def overwrite_preview(path, name, args):
    if name in {"word_edit_paragraph", "word_modify_table_cell"}:
        doc = Document(path)
        if name == "word_edit_paragraph":
            index = args["index"]
            if index < 0:
                raise ValueError("Invalid paragraph")
            old = doc.paragraphs[index].text
            location = f"Paragraph {index + 1}"
        else:
            table, row, col = (args[key] for key in ("table_index", "row", "column"))
            if min(table, row, col) < 0:
                raise ValueError("Invalid table location")
            old = doc.tables[table].cell(row, col).text
            location = f"Table {table+1}, row {row+1}, column {col+1}"
        changes = [(location, old, args["text"])]
    elif name in {"add_formula", "update_cells"}:
        updates = args["updates"] if name == "update_cells" else {args["cell"]: args["formula"]}
        if path.suffix.lower() == ".csv":
            changes = [(key, excel_tools.read_range(path, args.get("sheet"), key)["values"][0][0], value)
                       for key, value in updates.items()]
        else:
            workbook = load_workbook(path)
            try:
                sheet = workbook[args["sheet"]]
                changes = [(key, sheet[key].value, value) for key, value in updates.items()]
            finally:
                workbook.close()
    else:
        return None
    if any(old not in (None, "") and old != new for _, old, new in changes):
        return {"action": name, "file_name": path.name, "title": "Review overwrite",
                "detail": f"Apply the proposed changes to {len(changes)} location(s)?",
                "exact": {"headers": ["Location", "Before", "After"], "values": changes}}
