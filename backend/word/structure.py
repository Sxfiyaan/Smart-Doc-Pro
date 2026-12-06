"""Typed Word structure and formatting tools operating on a command working copy."""
from copy import deepcopy
from difflib import SequenceMatcher
from typing import Literal

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.run import Run
from lxml import etree
from pydantic import BaseModel, ConfigDict, Field

from backend.tools.word_tools import _paragraph
from backend.word.formats import WordFileSpec
from backend.word.layout import structure, running_content, refresh_fields


class Target(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid")
    file_id: str


class Metadata(Target):
    action: Literal["read", "set"]
    title: str | None = Field(default=None, max_length=255)
    author: str | None = Field(default=None, max_length=255)
    subject: str | None = Field(default=None, max_length=255)
    keywords: str | None = Field(default=None, max_length=255)
    description: str | None = Field(default=None, max_length=255)


class Structure(Target):
    action: Literal["inspect", "jump", "page_break", "section_break", "append_section", "layout",
                    "remove_break", "delete_section_contents", "move_section", "delete_page", "move_page"]
    section: int | None = Field(default=None, ge=0)
    page: int | None = Field(default=None, ge=0)
    paragraph: int | None = Field(default=None, ge=0)
    destination: int | None = Field(default=None, ge=0)
    orientation: Literal["portrait", "landscape"] | None = None
    columns: int | None = Field(default=None, ge=1, le=12)
    break_type: Literal["next_page", "continuous", "odd_page", "even_page"] = "next_page"


class RunningContent(Target):
    action: Literal["set", "remove"]
    section: int = Field(ge=0)
    part: Literal["header", "footer"]
    variant: Literal["default", "first", "even"] = "default"
    text: str = ""
    fields: list[Literal["PAGE", "DATE", "TITLE"]] = Field(default_factory=list)


class Outline(Target):
    action: Literal["set_level", "promote", "demote", "move"]
    paragraph: int = Field(ge=0)
    level: int | None = Field(default=None, ge=1, le=6)
    destination: int | None = Field(default=None, ge=0)


class Toc(Target):
    action: Literal["insert", "update"]
    location: int | None = Field(default=None, ge=0)
    max_level: int = Field(default=6, ge=1, le=6)


class Format(Target):
    target: Literal["paragraph", "text", "style"]
    paragraph: int | None = Field(default=None, ge=0)
    text: str | None = None
    style: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    font: str | None = Field(default=None, min_length=1)
    size_pt: float | None = Field(default=None, ge=1, le=1638)
    color: str | None = Field(default=None, pattern=r"^[0-9A-Fa-f]{6}$")
    highlight: Literal["yellow", "green", "pink", "turquoise", "gray_25", "red", "blue"] | None = None
    line_spacing: float | None = Field(default=None, gt=0, le=20)
    alignment: Literal["left", "center", "right", "justify"] | None = None


CATALOG = {
    "word_file": (WordFileSpec, "Create a blank DOCX, clone a DOCX template, import MD or PDF text, or export DOCX, PDF or Markdown."),
    "word_metadata": (Metadata, "Read or set the specified Word core properties. An empty string clears a property."),
    "word_structure": (Structure, "Inspect, jump to, move or delete explicit page blocks or Word sections. Indexes are zero-based. Set columns or orientation. Insert a section break after a paragraph or a page break before it. Distinguish remove_break from delete_section_contents; ask when ambiguous."),
    "word_running_content": (RunningContent, "Replace or clear the specified section header/footer variant. Supply literal text followed by dynamic fields. All section indexes are zero-based."),
    "word_outline": (Outline, "Set H1-H6, promote or demote a heading, or move a paragraph to a final zero-based paragraph position."),
    "word_toc": (Toc, "Insert or refresh a clickable Word heading TOC before paragraph location, default start. Word updates generated fields."),
    "word_format": (Format, "Set font or paragraph properties on a paragraph, unique exact text within it, or a named paragraph style. Paragraph indexes are zero-based."),
}


def metadata(doc, spec):
    properties = doc.core_properties
    fields = {"title": "title", "author": "author", "subject": "subject", "keywords": "keywords", "description": "comments"}
    updates = spec.model_dump(exclude={"file_id", "action"}, exclude_none=True)
    if spec.action == "set" and not updates:
        raise ValueError("Supply at least one metadata property")
    if spec.action == "read" and updates:
        raise ValueError("Use set to change metadata")
    for key, value in updates.items():
        setattr(properties, fields[key], value)
    return {key: getattr(properties, attr) for key, attr in fields.items()}


def outline(doc, spec):
    p = _paragraph(doc, spec.paragraph)
    if spec.action == "move":
        if spec.destination is None:
            raise ValueError("Choose a destination paragraph")
        dest = _paragraph(doc, spec.destination)
        span = doc.paragraphs[min(spec.paragraph, spec.destination):max(spec.paragraph, spec.destination)+1]
        if any(item._p.xpath("./w:pPr/w:sectPr") for item in span):
            raise ValueError("Move paragraphs within a section; use move_section for a section boundary")
        if p._p is not dest._p:
            if spec.paragraph < spec.destination:
                dest._p.addnext(p._p)
            else:
                dest._p.addprevious(p._p)
        return {"paragraph": spec.destination, "text": p.text}
    level = spec.level
    if spec.action != "set_level":
        levels = [f"Heading {i}" for i in range(1, 7)]
        if p.style.name not in levels:
            raise ValueError("Select an H1-H6 heading to promote or demote")
        level = levels.index(p.style.name) + (0 if spec.action == "promote" else 2)
    if level is None or not 1 <= level <= 6:
        raise ValueError("Choose a heading level between 1 and 6")
    p.style = f"Heading {level}"
    return {"paragraph": spec.paragraph, "style": p.style.name}


def text_runs(p, text):
    runs = [Run(node, p) for node in p._p.xpath("./w:r | ./w:hyperlink/w:r")]
    if text is None:
        return runs
    content = "".join(run.text for run in runs)
    begin = content.find(text)
    if not text or begin < 0 or content.find(text, begin + 1) >= 0:
        raise ValueError("Select text occurring exactly once in the paragraph")
    end = begin + len(text)
    selected = []
    offset = 0
    for run in runs:
        value = run.text
        left, right = max(0, begin-offset), min(len(value), end-offset)
        offset += len(value)
        if left >= right:
            continue
        if left or right < len(value):
            if any(child.tag not in (qn("w:t"), qn("w:rPr")) for child in run._r):
                raise ValueError("Cannot split a run containing a field, break or drawing")
            if left:
                prefix = deepcopy(run._r)
                run._r.addprevious(prefix)
                Run(prefix, p).text = value[:left]
            if right < len(value):
                suffix = deepcopy(run._r)
                run._r.addnext(suffix)
                Run(suffix, p).text = value[right:]
            run.text = value[left:right]
        selected.append(run)
    return selected


def formatting(doc, spec):
    attrs = spec.model_dump(exclude={"target", "file_id", "paragraph", "text", "style"}, exclude_none=True)
    if not attrs:
        raise ValueError("Supply at least one formatting property")
    if spec.target == "style":
        if spec.paragraph is not None or spec.text is not None:
            raise ValueError("Choose only a style for a global style update")
        if not spec.style or spec.style not in doc.styles or doc.styles[spec.style].type != WD_STYLE_TYPE.PARAGRAPH:
            raise ValueError("Choose an existing paragraph style")
        target = doc.styles[spec.style]
        fonts = [target.font]
    else:
        if spec.style is not None:
            raise ValueError("Use the style target to change a named style")
        if spec.target == "paragraph" and spec.text is not None:
            raise ValueError("Use the text target to format a text selection")
        target = _paragraph(doc, spec.paragraph)
        if spec.target == "text" and (not spec.text or spec.alignment or spec.line_spacing):
            raise ValueError("Text formatting needs exact text and character properties only")
        fonts = [r.font for r in text_runs(target, spec.text if spec.target == "text" else None)]
        if not fonts and any(k not in ("alignment", "line_spacing") for k in attrs):
            raise ValueError("Choose a paragraph containing text or change its named style")
    for font in fonts:
        for key in ("bold", "italic", "underline"):
            if key in attrs:
                setattr(font, key, attrs[key])
        if spec.font:
            font.name = spec.font
        if spec.color:
            font.color.rgb = RGBColor.from_string(spec.color.upper())
        if spec.size_pt:
            font.size = Pt(spec.size_pt)
        if spec.highlight:
            font.highlight_color = WD_COLOR_INDEX[spec.highlight.upper()]
    if spec.line_spacing:
        target.paragraph_format.line_spacing = spec.line_spacing
    if spec.alignment:
        target.paragraph_format.alignment = WD_ALIGN_PARAGRAPH[spec.alignment.upper()]
    return attrs


def toc(doc, spec):
    body = doc.element.body
    existing = body.xpath("./w:sdt[w:sdtPr/w:tag[@w:val='SmartDocTOC']]")
    if spec.action == "insert" and existing:
        raise ValueError("A SmartDoc TOC already exists; use update")
    if spec.action == "update" and len(existing) != 1:
        raise ValueError("Choose a document with one SmartDoc TOC to update")
    headings = [(p, int(p.style.name[-1])) for p in doc.paragraphs
                if p.style.name in {f"Heading {i}" for i in range(1, spec.max_level+1)} and p.text.strip()]
    if not headings:
        raise ValueError("Add an H1-H6 heading in the selected TOC levels first")
    box = OxmlElement("w:sdt")
    props = OxmlElement("w:sdtPr")
    tag = OxmlElement("w:tag")
    tag.set(qn("w:val"), "SmartDocTOC")
    props.append(tag)
    box.append(props)
    contents = OxmlElement("w:sdtContent")
    box.append(contents)
    if existing:
        body.replace(existing[0], box)
    elif spec.location is not None:
        _paragraph(doc, spec.location)._p.addprevious(box)
    else:
        body.insert(0, box)
    used = set(doc.element.xpath(".//w:bookmarkStart/@w:name"))
    next_id = 1 + max((int(i) for i in doc.element.xpath(".//w:bookmarkStart/@w:id")), default=-1)
    for index, (heading, level) in enumerate(headings):
        anchors = heading._p.xpath("./w:bookmarkStart[starts-with(@w:name, 'SmartDocHeading')]/@w:name")
        if anchors:
            anchor = anchors[0]
        else:
            while f"SmartDocHeading{next_id}" in used:
                next_id += 1
            anchor = f"SmartDocHeading{next_id}"
            start, end = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
            start.set(qn("w:name"), anchor)
            start.set(qn("w:id"), str(next_id))
            end.set(qn("w:id"), str(next_id))
            heading._p.get_or_add_pPr().addnext(start)
            heading._p.append(end)
            next_id += 1
        p = OxmlElement("w:p")
        contents.append(p)
        if index == 0:
            for field_type in ("begin", "separate"):
                run = OxmlElement("w:r")
                field = OxmlElement("w:fldChar")
                field.set(qn("w:fldCharType"), field_type)
                if field_type == "begin":
                    field.set(qn("w:dirty"), "true")
                run.append(field)
                p.append(run)
                if field_type == "begin":
                    run = OxmlElement("w:r")
                    code = OxmlElement("w:instrText")
                    code.text = f' TOC \\o "1-{spec.max_level}" \\h '
                    run.append(code)
                    p.append(run)
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), anchor)
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = heading.text
        r.append(t)
        link.append(r)
        p.append(link)
    run = OxmlElement("w:r")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run.append(end)
    p.append(run)
    refresh_fields(doc)
    return {"headings": len(headings), "fields": "Word refreshes TOC entries and page numbers on open; it may request approval."}


HANDLERS = {"word_structure": structure, "word_metadata": metadata, "word_outline": outline,
            "word_format": formatting, "word_running_content": running_content, "word_toc": toc}


def readonly(name, args):
    return (name == "word_metadata" and args.get("action") == "read"
            or name == "word_structure" and args.get("action") in {"inspect", "jump"})


def snapshot(doc, name, spec):
    if name == "word_metadata":
        return {"metadata": doc.core_properties._element}
    if name == "word_structure" and spec.action == "layout" and spec.section is not None and spec.section < len(doc.sections):
        return {"section layout": doc.sections[spec.section]._sectPr}
    if name == "word_format" and spec.target == "style":
        return {"style": doc.styles[spec.style]._element} if spec.style in doc.styles else {}
    if name in {"word_outline", "word_format"} and not (name == "word_outline" and spec.action == "move"):
        return {"paragraph": _paragraph(doc, spec.paragraph)._p}
    parts = {"document": doc.element.body}
    if name == "word_running_content":
        for part in doc.part.package.parts:
            if str(part.partname).startswith(("/word/header", "/word/footer")):
                parts[str(part.partname)] = part.element
    return parts


def edit(path, name, spec):
    if path.suffix.lower() != ".docx":
        raise ValueError("Import this file as DOCX before editing")
    doc = Document(path)
    if readonly(name, spec.model_dump()):
        return HANDLERS[name](doc, spec)
    def lines():
        return {key: etree.tostring(node, encoding="unicode", pretty_print=True).splitlines()
                for key, node in snapshot(doc, name, spec).items()}
    before = lines()
    result = HANDLERS[name](doc, spec)
    after = lines()
    changes = result.pop("changes", [])
    for key in dict.fromkeys([*before, *after]):
        left, right = before.get(key, []), after.get(key, [])
        if left == right:
            continue
        for tag, a, b, c, d in SequenceMatcher(None, left, right).get_opcodes():
            if tag != "equal":
                changes.append([key, "\n".join(left[a:b]), "\n".join(right[c:d])])
    doc.save(path)
    return {**result, "changes": changes}
