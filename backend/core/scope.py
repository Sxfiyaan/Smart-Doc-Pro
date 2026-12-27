"""User-selected boundaries for the existing tool dispatcher."""
from pathlib import Path
from typing import Literal

from docx import Document
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from pydantic import BaseModel, ConfigDict, Field, PrivateAttr


class Scope(BaseModel):
    model_config = ConfigDict(extra="forbid")
    file_id: str
    kind: Literal["file", "sheet", "range", "paragraphs", "section"] = "file"
    sheet: str | None = None
    selection: str | None = None
    first: int = Field(default=1, ge=1)
    last: int = Field(default=1, ge=1)
    _word_section: int | None = PrivateAttr(default=None)

    def resolve(self, path: Path):
        if self.kind == "file":
            return self
        if self.kind in {"sheet", "range"}:
            if path.suffix.lower() != ".xlsx":
                raise ValueError("Worksheet scope requires an XLSX workbook")
            workbook = load_workbook(path, read_only=True)
            try:
                if self.sheet not in workbook.sheetnames:
                    raise ValueError("Select an existing worksheet")
                if self.kind == "range":
                    bounds(self.selection)
            finally:
                workbook.close()
            return self
        if path.suffix.lower() != ".docx":
            raise ValueError("Paragraph and section scopes require a Word document")
        document = Document(path)
        paragraphs = document.paragraphs
        if self.kind == "section":
            section = 1
            indexes = []
            for index, paragraph in enumerate(paragraphs, 1):
                if section == self.first:
                    indexes.append(index)
                if paragraph._p.xpath("./w:pPr/w:sectPr"):
                    section += 1
            if self.first > len(document.sections):
                raise ValueError("Select an existing Word section")
            resolved = self.model_copy(update={"kind": "paragraphs", "first": indexes[0] if indexes else 1,
                                               "last": indexes[-1] if indexes else 0})
            resolved._word_section = self.first - 1
            return resolved
        if not self.first <= self.last <= len(paragraphs):
            raise ValueError("Paragraph selection is outside the document")
        return self

    def check(self, name, args):
        if args.get("file_id") != self.file_id:
            raise ValueError("Tool target is outside the selected file")
        if self.kind == "file":
            return
        if self.kind == "paragraphs":
            if self._word_section is not None and args.get("section") == self._word_section:
                if name == "word_structure" and args.get("action") in {"jump", "layout"} and "page" not in args:
                    return
                if name == "word_running_content" and args.get("variant") != "even":
                    return
            index = args.get("paragraph")
            if name == "word_content":
                index = args.get("index") if args.get("action") in {"insert", "replace", "delete_sentence"} else None
            if name == "word_graphic" and args.get("action") not in {"insert_image", "insert_equation", "insert_shape"}:
                index = None
            if name == "word_revision" and args.get("action") != "track_replace":
                index = None
            if name == "word_comment" and args.get("action") not in {"add", "reply"}:
                index = None
            if name == "word_reference" and args.get("action") not in {"add_note", "citation"}:
                index = None
            if name == "word_reference" and args.get("action") == "cross_reference":
                indexes = (args.get("paragraph"), args.get("target_paragraph"))
                if all(isinstance(i, int) and self.first <= i+1 <= self.last for i in indexes):
                    return
            if isinstance(index, int) and self.first <= index+1 <= self.last:
                if name in {"word_content", "word_list", "word_graphic"}:
                    return
                if name == "word_format" and args.get("target") in {"text", "paragraph"}:
                    return
                if name == "word_outline" and (args.get("action") != "move" or
                        self.first <= args.get("destination", -1)+1 <= self.last):
                    return
            if name in {"word_edit_paragraph", "word_apply_style"} and self.first <= args["index"] + 1 <= self.last:
                return
        elif args.get("sheet") == self.sheet:
            if self.kind == "range" and name == "query_table" and args.get("action") == "save_filter":
                raise ValueError("Saving a filter changes row visibility. Select worksheet scope.")
            if self.kind == "sheet" and name in {
                "cell_thread", "cell_note", "range_rule", "sheet_protection", "batch_cells", "edit_formulas", "clean_data", "audit_formulas", "query_table",
                "add_cell_comment", "read_range", "apply_formatting", "update_cells", "clear_cells", "add_formula",
                "sort", "filter", "create_table", "modify_table", "remove_duplicates",
                "clear_columns", "clear_rows", "add_column", "delete_column", "delete_columns",
                "add_row", "delete_row", "delete_rows", "delete_table", "grid_layout", "table_contents",
            }:
                return
            addresses = {
                "read_range": [args.get("cell_range")], "apply_formatting": [args.get("cell_range")],
                "update_cells": args.get("updates", {}), "clear_cells": args.get("cells", []),
                "add_formula": [args.get("cell")], "add_cell_comment": [args.get("cell")], "cell_note": [args.get("cell")], "cell_thread": [args.get("cell")],
                "range_rule": [args.get("cell_range")],
            }.get(name)
            if name in {"batch_cells", "edit_formulas", "clean_data", "audit_formulas", "query_table"}:
                addresses = [args.get("cell_range")]
            if name=="sheet_protection" and args.get("action") in {"lock_range","unlock_range","lock_formulas"}:
                addresses=[args.get("cell_range")]
            if addresses and self.kind == "range":
                left, top, right, bottom = bounds(self.selection)
                for addr in addresses:
                    x, y, xx, yy = bounds(addr)
                    if not (left <= x <= xx <= right and top <= y <= yy <= bottom):
                        break
                else:
                    return
        raise ValueError("This operation exceeds the selected scope")


def bounds(address):
    try:
        x, y, xx, yy = range_boundaries(address or "")
        if 1 <= x <= xx <= 16384 and 1 <= y <= yy <= 1048576:
            return x, y, xx, yy
    except (ValueError, TypeError):
        pass
    raise ValueError("Select a finite Excel range such as B2:D8")
