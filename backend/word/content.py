"""Typed Word content, list, table and graphic operations."""

from pathlib import Path
from difflib import SequenceMatcher
import re
from typing import Literal

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from lxml import etree
from pydantic import BaseModel, ConfigDict, Field

from backend.tools.word_tools import _paragraph, _table


class Target(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid")
    file_id: str


class Content(Target):
    action: Literal["insert", "replace", "delete_sentence", "delete_section", "move_section"]
    text: str | None = None
    index: int | None = Field(default=None, ge=0)
    style: str | None = None
    heading: str | None = None
    destination: int | None = Field(default=None, ge=0)


class ListSpec(Target):
    action: Literal["convert"]
    paragraph: int = Field(ge=0)
    kind: str


class TableSpec(Target):
    action: Literal["style", "sort", "resize", "merge_cells"]
    table_index: int = Field(ge=0)
    row: int | None = Field(default=None, ge=0)
    column: int | None = Field(default=None, ge=0)
    end_row: int | None = Field(default=None, ge=0)
    end_column: int | None = Field(default=None, ge=0)
    width_inches: float | None = Field(default=None, gt=0, le=20)
    height_inches: float | None = Field(default=None, gt=0, le=20)
    style: str | None = None
    descending: bool = False


class Graphic(Target):
    action: Literal["insert_image", "resize_image", "align_image", "caption_image", "delete_image",
                    "insert_equation", "resize_equation", "align_equation", "delete_equation",
                    "insert_shape", "resize_shape", "align_shape", "delete_shape"]
    image_file_id: str | None = None
    image_index: int | None = Field(default=None, ge=0)
    shape_index: int | None = Field(default=None, ge=0)
    equation_index: int | None = Field(default=None, ge=0)
    paragraph: int | None = Field(default=None, ge=0)
    width_inches: float | None = Field(default=None, gt=0, le=20)
    height_inches: float | None = Field(default=None, gt=0, le=20)
    alignment: str | None = None
    caption: str | None = None
    text: str | None = None
    shape: str | None = None
    size_pt: float | None = Field(default=None, gt=0, le=1638)


CATALOG = {
    "word_content": (Content, "Insert, replace, delete an exact sentence, remove a heading section, or move a complete heading section. The language model supplies draft or rewritten text; this tool applies it."),
    "word_list": (ListSpec, "Convert a paragraph to a bullet, numbered item, checklist, callout or blockquote, or back to a normal paragraph."),
    "word_table": (TableSpec, "Style or sort a Word table, set a row height or column width, and merge a rectangular cell range."),
    "word_graphic": (Graphic, "Insert, resize, align, caption or delete PNG/JPEG images, text-based equations, and basic rectangle, circle, ellipse, arrow or line shapes. Complex equations and unsupported graphics are rejected."),
}


def _insert_after(paragraph, text, style=None):
    from docx.text.paragraph import Paragraph
    element = OxmlElement("w:p")
    paragraph._p.addnext(element)
    added = Paragraph(element, paragraph._parent)
    added.add_run(text)
    if style:
        added.style = style
    return added


def _new_paragraph(doc, after=None):
    if after is None:
        return doc.add_paragraph()
    if after >= len(doc.paragraphs):
        raise ValueError(f"Choose a paragraph index from 0 to {max(len(doc.paragraphs)-1, 0)}")
    paragraph = doc.add_paragraph()
    paragraph._p.getparent().remove(paragraph._p)
    doc.paragraphs[after]._p.addnext(paragraph._p)
    return paragraph


def content(doc, spec):
    if spec.action == "insert":
        if spec.text is None or not spec.text.strip():
            raise ValueError("Supply non-empty text to insert")
        if spec.index is None:
            paragraph = doc.add_paragraph(spec.text, style=spec.style)
        else:
            if spec.index > len(doc.paragraphs):
                raise ValueError(f"Choose a paragraph index from 0 to {len(doc.paragraphs)}")
            paragraph = doc.add_paragraph()
            paragraph._p.getparent().remove(paragraph._p)
            if spec.index == len(doc.paragraphs):
                doc._element.body.insert(-1, paragraph._p)
            else:
                doc.paragraphs[spec.index]._p.addprevious(paragraph._p)
            paragraph.add_run(spec.text)
            if spec.style:
                paragraph.style = spec.style
        return {"paragraph": spec.index if spec.index is not None else len(doc.paragraphs) - 1}
    if spec.action == "replace":
        if spec.index is None or spec.text is None:
            raise ValueError("Supply a paragraph index and replacement text")
        p = _paragraph(doc, spec.index)
        p.text = spec.text
        if spec.style:
            p.style = spec.style
        return {"paragraph": spec.index}
    if spec.action == "delete_sentence":
        if spec.index is None or not spec.text:
            raise ValueError("Supply a paragraph index and the exact sentence to delete")
        p = _paragraph(doc, spec.index)
        if p.text.count(spec.text) != 1:
            raise ValueError("Select a sentence occurring exactly once in the paragraph")
        p.text = p.text.replace(spec.text, "", 1).strip()
        return {"paragraph": spec.index}
    if spec.action in {"delete_section", "move_section"}:
        if not spec.heading:
            raise ValueError("Supply the exact section heading")
        matches = [i for i, p in enumerate(doc.paragraphs) if p.text == spec.heading and p.style.name.startswith("Heading")]
        if len(matches) != 1:
            raise ValueError("Select an exact heading occurring once in the document")
        start = matches[0]
        level = int(doc.paragraphs[start].style.name.split()[-1])
        end = start + 1
        while end < len(doc.paragraphs):
            p = doc.paragraphs[end]
            if p.style.name.startswith("Heading") and p.style.name.split()[-1].isdigit() and int(p.style.name.split()[-1]) <= level:
                break
            end += 1
        block = [p._p for p in doc.paragraphs[start:end]]
        if spec.action == "delete_section":
            for p in block:
                p.getparent().remove(p)
            return {"removed_paragraphs": len(block)}
        if spec.destination is None or spec.destination >= len(doc.paragraphs):
            raise ValueError("Choose a destination paragraph within the document")
        destination = doc.paragraphs[spec.destination]._p
        if destination in block:
            raise ValueError("The destination cannot be inside the section being moved")
        for p in block:
            p.getparent().remove(p)
        destination.addprevious(block[0])
        for left, right in zip(block, block[1:]):
            left.addnext(right)
        return {"moved_paragraphs": len(block), "destination": spec.destination}
    raise ValueError("Choose insert, replace, delete_sentence, delete_section or move_section")


def list_edit(doc, spec):
    p = _paragraph(doc, spec.paragraph)
    kinds = {"bullet": "List Bullet", "numbered": "List Number", "blockquote": "Quote", "normal": "Normal"}
    if spec.kind == "checklist":
        p.text = "\u2610 " + p.text.lstrip("\u2610 ")
        p.style = "List Paragraph"
    elif spec.kind == "callout":
        p.style = "Quote"
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "EAF2F8")
        pPr.append(shd)
    elif spec.kind in kinds:
        p.style = kinds[spec.kind]
        for shd in p._p.xpath("./w:pPr/w:shd"):
            shd.getparent().remove(shd)
        if spec.kind == "blockquote":
            p.paragraph_format.left_indent = Inches(0.35)
    else:
        raise ValueError("Choose bullet, numbered, checklist, callout, blockquote or normal")
    return {"paragraph": spec.paragraph, "kind": spec.kind}


def table_edit(doc, spec):
    table = _table(doc, spec.table_index)
    if spec.action == "style":
        if not spec.style:
            raise ValueError("Choose an existing Word table style")
        try:
            table.style = spec.style
        except (KeyError, TypeError) as exc:
            raise ValueError("Choose an existing Word table style") from exc
    elif spec.action == "sort":
        if spec.column is None or spec.column >= len(table.columns):
            raise ValueError(f"Choose a sort column from 0 to {len(table.columns)-1}")
        rows = list(table.rows)
        if len(rows) < 2:
            raise ValueError("The table has no data rows to sort")
        ordered = [rows[0]._tr, *(row._tr for row in sorted(
            rows[1:], key=lambda row: row.cells[spec.column].text.casefold(), reverse=spec.descending))]
        for row in rows:
            table._tbl.remove(row._tr)
        for row in ordered:
            table._tbl.append(row)
    elif spec.action == "resize":
        if spec.width_inches is not None:
            if spec.column is None or spec.column >= len(table.columns):
                raise ValueError(f"Choose a column from 0 to {len(table.columns)-1} to set width")
            for row in table.rows:
                row.cells[spec.column].width = Inches(spec.width_inches)
        if spec.height_inches is not None:
            if spec.row is None or spec.row >= len(table.rows):
                raise ValueError(f"Choose a row from 0 to {len(table.rows)-1} to set height")
            table.rows[spec.row].height = Inches(spec.height_inches)
        if spec.width_inches is None and spec.height_inches is None:
            raise ValueError("Supply a width or height")
    elif spec.action == "merge_cells":
        if None in (spec.row, spec.column, spec.end_row, spec.end_column):
            raise ValueError("Supply the first and last row and column to merge")
        if spec.end_row >= len(table.rows) or spec.end_column >= len(table.columns) or spec.row > spec.end_row or spec.column > spec.end_column:
            raise ValueError("Choose a valid rectangular range of table cells")
        table.cell(spec.row, spec.column).merge(table.cell(spec.end_row, spec.end_column))
    else:
        raise ValueError("Choose style, sort, resize or merge_cells")
    return {"table": spec.table_index, "action": spec.action}


def _pictures(doc):
    for p in doc.paragraphs:
        for drawing in p._p.xpath(".//w:drawing"):
            yield p, drawing


def graphic(doc, spec, working_paths):
    if spec.action == "insert_image":
        path = working_paths.get(spec.image_file_id)
        if path is None:
            raise ValueError("Choose an uploaded image from this session")
        if path.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
            raise ValueError("Images must be PNG, JPG or JPEG files")
        if spec.paragraph is not None and spec.paragraph >= len(doc.paragraphs):
            raise ValueError(f"Choose a paragraph index from 0 to {max(len(doc.paragraphs)-1, 0)}")
        p = _new_paragraph(doc, spec.paragraph)
        run = p.add_run()
        run.add_picture(str(path), width=Inches(spec.width_inches) if spec.width_inches else None,
                        height=Inches(spec.height_inches) if spec.height_inches else None)
        if spec.alignment:
            align = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                     "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(spec.alignment)
            if align is None:
                raise ValueError("Choose left, center or right alignment")
            p.alignment = align
        if spec.caption:
            _insert_after(p, spec.caption, "Caption")
        return {"image": "inserted"}
    pictures = list(_pictures(doc))
    if spec.action in {"resize_image", "align_image", "caption_image", "delete_image"}:
        if spec.image_index is None or spec.image_index >= len(pictures):
            raise ValueError(f"Choose an image index from 0 to {max(len(pictures)-1, 0)}")
        p, drawing = pictures[spec.image_index]
        if spec.action == "delete_image":
            drawing.getparent().remove(drawing)
        elif spec.action == "align_image":
            align = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                     "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(spec.alignment)
            if align is None:
                raise ValueError("Choose left, center or right alignment")
            p.alignment = align
        elif spec.action == "caption_image":
            if not spec.caption:
                raise ValueError("Supply caption text")
            _insert_after(p, spec.caption, "Caption")
        else:
            if spec.action == "resize_image" and spec.width_inches is None and spec.height_inches is None:
                raise ValueError("Supply a width or height")
            extent = drawing.xpath(".//wp:extent")[0]
            cx, cy = int(extent.get("cx")), int(extent.get("cy"))
            width = int(Inches(spec.width_inches)) if spec.width_inches else cx
            height = int(Inches(spec.height_inches)) if spec.height_inches else cy
            if spec.width_inches and spec.height_inches is None:
                height = round(cy * width / cx)
            elif spec.height_inches and spec.width_inches is None:
                width = round(cx * height / cy)
            extent.set("cx", str(width)); extent.set("cy", str(height))
            for node in drawing.xpath(".//a:xfrm/a:ext"):
                node.set("cx", str(width)); node.set("cy", str(height))
        return {"image": spec.image_index, "action": spec.action}
    shapes = doc.element.xpath('.//*[local-name()="pict"]/*[local-name()="rect" or local-name()="oval" or local-name()="line"]')
    if spec.action in {"delete_shape", "resize_shape", "align_shape"}:
        if spec.shape_index is None or spec.shape_index >= len(shapes):
            raise ValueError(f"Choose a shape index from 0 to {max(len(shapes)-1, 0)}")
        shape = shapes[spec.shape_index]
        if spec.action == "delete_shape":
            paragraph = shape.getparent().getparent().getparent()
            shape.getparent().remove(shape)
            if not paragraph.xpath(".//w:t | .//w:drawing | .//w:pict"):
                paragraph.getparent().remove(paragraph)
        elif spec.action == "resize_shape":
            if spec.width_inches is None and spec.height_inches is None:
                raise ValueError("Supply a width or height")
            style = shape.get("style", "")
            if spec.width_inches is not None:
                style = re.sub(r"width:[^;]+", f"width:{spec.width_inches}in", style)
            if spec.height_inches is not None:
                style = re.sub(r"height:[^;]+", f"height:{spec.height_inches}in", style)
            shape.set("style", style)
        else:
            align = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                     "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(spec.alignment)
            if align is None:
                raise ValueError("Choose left, center or right alignment")
            from docx.text.paragraph import Paragraph
            Paragraph(shape.getparent().getparent().getparent(), doc).alignment = align
        return {"shape": spec.shape_index, "action": spec.action}
    equation_paragraphs = [p for p in doc.paragraphs
                           if any(run.font.name == "Cambria Math" for run in p.runs)]
    if spec.action in {"delete_equation", "resize_equation", "align_equation"}:
        if spec.equation_index is None or spec.equation_index >= len(equation_paragraphs):
            raise ValueError(f"Choose an equation index from 0 to {max(len(equation_paragraphs)-1, 0)}")
        p = equation_paragraphs[spec.equation_index]
        if spec.action == "delete_equation":
            p._p.getparent().remove(p._p)
        elif spec.action == "resize_equation":
            if spec.size_pt is None:
                raise ValueError("Supply a font size in points")
            for run in p.runs:
                run.font.size = Pt(spec.size_pt)
        else:
            align = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                     "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(spec.alignment)
            if align is None:
                raise ValueError("Choose left, center or right alignment")
            p.alignment = align
        return {"equation": spec.equation_index, "action": spec.action}
    if spec.action == "insert_equation":
        if (not spec.text or re.search(r"</?[A-Za-z][^>]*>", spec.text)
                or not re.fullmatch(r"[\w\d\s+*/^_=().,<>\u2264\u2265\u00b1\u221a-]+", spec.text, re.UNICODE)):
            raise ValueError("Supply a plain-text equation using supported mathematical characters")
        p = _new_paragraph(doc, spec.paragraph)
        p.style = "Normal"
        p.add_run(spec.text).font.name = "Cambria Math"
        return {"equation": "inserted as editable text; complex equation formats are unsupported"}
    if spec.action == "insert_shape":
        shape_tags = {"rectangle": "rect", "circle": "oval", "ellipse": "oval", "arrow": "line", "line": "line"}
        shape_tag = shape_tags.get(spec.shape or "")
        if shape_tag is None:
            raise ValueError("Supported shapes are rectangle, circle, ellipse, arrow and line")
        p = _new_paragraph(doc, spec.paragraph)
        pict = OxmlElement("w:pict")
        shape = etree.Element(f"{{urn:schemas-microsoft-com:vml}}{shape_tag}",
                              nsmap={"v": "urn:schemas-microsoft-com:vml"})
        shape_count = len(doc.element.xpath('.//*[local-name()="rect" or local-name()="oval" or local-name()="line"]'))
        shape.set("id", f"SmartDocShape{shape_count + 1}")
        shape.set("style", f"width:{spec.width_inches or 1.5}in;height:{spec.height_inches or 0.8}in")
        if shape_tag == "line":
            shape.set("from", "0,0")
            shape.set("to", "21600,0" if spec.shape == "arrow" else "21600,21600")
            if spec.shape == "arrow":
                stroke = etree.SubElement(shape, "{urn:schemas-microsoft-com:vml}stroke")
                stroke.set("endarrow", "classic")
        else:
            shape.set("fillcolor", "#DCEBFA")
            shape.set("strokecolor", "#315B7D")
        pict.append(shape); p._p.append(pict)
        return {"shape": spec.shape}
    raise ValueError("Unsupported graphic operation")


def edit(path: Path, name: str, spec, working_paths=None):
    if path.suffix.lower() != ".docx":
        raise ValueError("Import this file as DOCX before editing")
    doc = Document(path)
    before = etree.tostring(doc.element.body, encoding="unicode", pretty_print=True).splitlines()
    if name == "word_content": result = content(doc, spec)
    elif name == "word_list": result = list_edit(doc, spec)
    elif name == "word_table": result = table_edit(doc, spec)
    else: result = graphic(doc, spec, working_paths or {})
    after = etree.tostring(doc.element.body, encoding="unicode", pretty_print=True).splitlines()
    changes = [["document", "\n".join(before[a:b]), "\n".join(after[c:d])]
               for tag, a, b, c, d in SequenceMatcher(None, before, after).get_opcodes() if tag != "equal"]
    doc.save(path)
    return {**result, "changes": changes}
