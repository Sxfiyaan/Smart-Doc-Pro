"""Word review, reference, audit, and cross-file operations for W3."""

from datetime import datetime, timezone
from pathlib import Path
import re
import uuid
from difflib import SequenceMatcher

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree
from openpyxl import load_workbook
from pydantic import BaseModel, ConfigDict, Field
from typing import Literal

from backend.tools import word_tools
from backend.word.structure import text_runs


class Target(BaseModel):
    model_config = ConfigDict(strict=True, extra="forbid")
    file_id: str


class Reference(Target):
    action: Literal["add_note", "edit_note", "delete_note", "citation", "cross_reference", "bibliography"]
    note_type: Literal["footnote", "endnote"] | None = None
    note_id: int | None = None
    paragraph: int | None = Field(default=None, ge=0)
    target_paragraph: int | None = Field(default=None, ge=0)
    text: str | None = None
    sources: list[str] = Field(default_factory=list)


class Revision(Target):
    action: Literal["track_replace", "list", "accept", "reject"]
    paragraph: int | None = Field(default=None, ge=0)
    original: str | None = None
    replacement: str | None = None
    category: Literal["spelling", "grammar", "clarity", "tone", "other"] | None = None
    revision_id: int | None = Field(default=None, ge=1)


class Comment(Target):
    action: Literal["add", "reply", "list", "resolve"]
    paragraph: int | None = Field(default=None, ge=0)
    text: str | None = None
    selection: str | None = None
    comment_id: int | None = Field(default=None, ge=0)
    author: str = "SmartDoc"


class Audit(Target):
    action: Literal["accessibility", "proofread_text"]


class CrossFile(Target):
    action: Literal["snapshot_table", "refresh_table"]
    source_file_id: str
    sheet: str | None = None
    cell_range: str | None = None
    table_index: int | None = Field(default=None, ge=0)
    paragraph: int | None = Field(default=None, ge=0)


class MailMerge(Target):
    data_file_id: str
    sheet: str | None = None


CATALOG = {
    "word_reference": (Reference, "Add, edit, or delete footnotes and endnotes; insert citations, bibliography text, or a clickable cross-reference field."),
    "word_revision": (Revision, "Create a tracked paragraph replacement, list SmartDoc revisions, or accept/reject a revision by ID or category."),
    "word_comment": (Comment, "Add a comment anchored to the whole paragraph or one exact text selection; reply to a comment, list comments, or resolve a thread."),
    "word_audit": (Audit, "Run a read-only accessibility audit or extract document text for proofreading. Returns a report without editing the file."),
    "word_crossfile": (CrossFile, "Insert a snapshot of an Excel or CSV range as a Word table, or explicitly refresh a prior snapshot from its current source."),
    "word_mail_merge": (MailMerge, "Create a new DOCX with one personalized letter per spreadsheet row by replacing {{Header}} placeholders in a DOCX template."),
}


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
MAX_MAIL_MERGE_ROWS = 500


def readonly(name, args):
    return (name == "word_audit" or name == "word_comment" and args.get("action") == "list"
            or name == "word_revision" and args.get("action") == "list")


def _related(doc, reltype, partname, content_type, root_tag):
    for rel in doc.part.rels.values():
        if rel.reltype == reltype:
            return rel.target_part
    root = etree.Element(root_tag, nsmap={"w": W})
    part = Part(PackURI(partname), content_type,
                etree.tostring(root, xml_declaration=True, encoding="UTF-8"), doc.part.package)
    doc.part.relate_to(part, reltype)
    return part


def _note_part(doc, kind):
    plural = "footnotes" if kind == "footnote" else "endnotes"
    part = _related(doc, REL + plural, f"/word/{plural}.xml",
                    f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml",
                    f"{{{W}}}{plural}")
    root = etree.fromstring(part.blob)
    if not len(root):
        for note_id, note_kind in ((-1, "separator"), (-2, "continuationSeparator")):
            note = OxmlElement(f"w:{kind}"); note.set(qn("w:id"), str(note_id))
            para, run, marker = OxmlElement("w:p"), OxmlElement("w:r"), OxmlElement(f"w:{note_kind}")
            run.append(marker); para.append(run); note.append(para); root.append(note)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    return part


def _next_id(root):
    ids = [int(node.get(qn("w:id"))) for node in root if node.get(qn("w:id")) and node.get(qn("w:id")).isdigit()]
    return max([0, *ids]) + 1


def _renumber_notes(doc, root, kind):
    notes = [node for node in root if (node.get(qn("w:id")) or "").isdigit()]
    mapping = {}
    for new_id, note in enumerate(notes, 1):
        mapping[note.get(qn("w:id"))] = str(new_id)
        note.set(qn("w:id"), str(new_id))
    for ref in doc.element.xpath(f".//w:{kind}Reference"):
        if ref.get(qn("w:id")) in mapping:
            ref.set(qn("w:id"), mapping[ref.get(qn("w:id"))])


def _run_text(parent, text, tag="w:t"):
    run = OxmlElement("w:r")
    node = OxmlElement(tag)
    node.text = text
    run.append(node)
    parent.append(run)


def reference(doc, spec):
    if spec.action in {"add_note", "edit_note", "delete_note"}:
        if spec.note_type is None:
            raise ValueError("Choose footnote or endnote")
        part = _note_part(doc, spec.note_type)
        root = etree.fromstring(part.blob)
        if spec.action == "add_note":
            if spec.paragraph is None or spec.paragraph >= len(doc.paragraphs) or not spec.text:
                raise ValueError("Supply a valid paragraph and non-empty note text")
            note_id = _next_id(root)
            note = OxmlElement(f"w:{spec.note_type}"); note.set(qn("w:id"), str(note_id))
            para = OxmlElement("w:p"); note.append(para)
            _run_text(para, spec.text)
            root.append(note)
            run = OxmlElement("w:r")
            ref = OxmlElement(f"w:{spec.note_type}Reference"); ref.set(qn("w:id"), str(note_id)); run.append(ref)
            doc.paragraphs[spec.paragraph]._p.append(run)
            result = {"note_id": note_id, "note_type": spec.note_type}
        else:
            notes = [n for n in root if n.get(qn("w:id")) == str(spec.note_id)]
            if not notes:
                raise ValueError("Choose an existing note ID")
            if spec.action == "edit_note":
                if not spec.text:
                    raise ValueError("Supply non-empty note text")
                note = notes[0]
                for child in list(note): note.remove(child)
                para = OxmlElement("w:p"); note.append(para); _run_text(para, spec.text)
            else:
                notes[0].getparent().remove(notes[0])
                for ref in doc.element.xpath(f".//w:{spec.note_type}Reference[@w:id='{spec.note_id}']"):
                    ref.getparent().getparent().remove(ref.getparent())
                _renumber_notes(doc, root, spec.note_type)
            result = {"note_id": spec.note_id, "action": spec.action}
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
        return result
    if spec.action == "citation":
        if spec.paragraph is None or spec.paragraph >= len(doc.paragraphs) or not spec.text:
            raise ValueError("Supply a valid paragraph and citation text")
        doc.paragraphs[spec.paragraph].add_run(f" ({spec.text})")
        return {"citation": spec.text}
    if spec.action == "bibliography":
        if not spec.sources:
            raise ValueError("Supply at least one bibliography source")
        doc.add_heading("References", level=1)
        for source in spec.sources: doc.add_paragraph(source, style="List Number")
        return {"sources": len(spec.sources)}
    if spec.target_paragraph is None or spec.paragraph is None:
        raise ValueError("Supply the target and insertion paragraph indexes")
    if spec.target_paragraph >= len(doc.paragraphs) or spec.paragraph >= len(doc.paragraphs):
        raise ValueError("Choose valid target and insertion paragraph indexes")
    target = doc.paragraphs[spec.target_paragraph]
    bookmark = f"SmartDocRef{spec.target_paragraph + 1}"
    starts = target._p.xpath("./w:bookmarkStart")
    if starts:
        bookmark = starts[0].get(qn("w:name"))
    else:
        next_id = max((int(i) for i in doc.element.xpath(".//w:bookmarkStart/@w:id")), default=0) + 1
        start, end = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
        start.set(qn("w:id"), str(next_id)); start.set(qn("w:name"), bookmark)
        end.set(qn("w:id"), str(next_id)); target._p.insert(0, start); target._p.append(end)
    field = OxmlElement("w:fldSimple"); field.set(qn("w:instr"), f"REF {bookmark} \\h"); field.set(qn("w:dirty"), "true")
    _run_text(field, target.text or "Reference")
    doc.paragraphs[spec.paragraph]._p.append(field)
    return {"bookmark": bookmark, "fields": "Word updates cross-reference fields on open."}


def _revision_nodes(doc):
    return [node for node in doc.element.xpath(".//w:ins | .//w:del")]


def revision(doc, spec):
    if spec.action == "track_replace":
        if spec.paragraph is None or spec.original is None or not spec.replacement:
            raise ValueError("Supply a paragraph, original text, and replacement text")
        p = word_tools._paragraph(doc, spec.paragraph)
        if p.text.count(spec.original) != 1:
            raise ValueError("Select original text occurring exactly once in the paragraph")
        if p._p.xpath(".//w:commentRangeStart | .//w:commentRangeEnd | .//w:drawing"):
            raise ValueError("Tracked replacement cannot cross comments or drawings")
        original_text = p.text
        new_text = original_text.replace(spec.original, spec.replacement, 1)
        for child in list(p._p):
            if child.tag != qn("w:pPr"): p._p.remove(child)
        category = spec.category or "other"
        for tag, text in (("w:del", original_text), ("w:ins", new_text)):
            node = OxmlElement(tag); node.set(qn("w:id"), str(max([int(n.get(qn("w:id"), "0")) for n in _revision_nodes(doc)] + [0]) + 1))
            node.set(qn("w:author"), f"SmartDoc:{category}")
            node.set(qn("w:date"), datetime.now(timezone.utc).isoformat(timespec="seconds"))
            _run_text(node, text, "w:delText" if tag == "w:del" else "w:t")
            p._p.append(node)
        return {"category": spec.category, "paragraph": spec.paragraph, "revisions": 2}
    nodes = _revision_nodes(doc)
    if spec.action == "list":
        return {"revisions": [{"id": int(n.get(qn("w:id"))), "kind": n.tag.rsplit("}", 1)[-1],
                               "author": n.get(qn("w:author")), "text": "".join(n.itertext())} for n in nodes]}
    selected = [n for n in nodes if (spec.revision_id is None or n.get(qn("w:id")) == str(spec.revision_id))
                and (spec.category is None or n.get(qn("w:author")) == f"SmartDoc:{spec.category}")]
    if not selected:
        raise ValueError("Choose an existing revision ID or category")
    for node in selected:
        parent = node.getparent()
        keep = (node.tag == qn("w:ins")) if spec.action == "accept" else (node.tag == qn("w:del"))
        if not keep:
            parent.remove(node)
            continue
        index = parent.index(node)
        for child in list(node):
            if child.tag == qn("w:r"):
                for text_node in child.xpath(".//w:delText"):
                    text_node.tag = qn("w:t")
            parent.insert(index, child); index += 1
        parent.remove(node)
    return {"resolved_revisions": len(selected), "action": spec.action}


def comment(doc, spec):
    if spec.action == "list":
        comments = next((rel.target_part for rel in doc.part.rels.values() if rel.reltype.endswith("/comments")), None)
        if comments is None: return {"comments": []}
        root = etree.fromstring(comments.blob)
        extended = next((rel.target_part for rel in doc.part.rels.values()
                         if rel.reltype.endswith("/commentsExtended")), None)
        metadata = {e.get(f"{{{W15}}}paraId"): e for e in etree.fromstring(extended.blob)} if extended else {}
        result = []
        para_to_id = {}
        for c in root:
            para = c.find(f".//{{{W}}}p")
            para_id = para.get(f"{{{W14}}}paraId") if para is not None else None
            if para_id: para_to_id[para_id] = int(c.get(qn("w:id")))
            info = metadata.get(para_id)
            result.append({"id": int(c.get(qn("w:id"))), "author": c.get(qn("w:author")),
                           "text": "".join(c.itertext()), "resolved": info is not None and info.get(f"{{{W15}}}done") == "1",
                           "parent_para": info.get(f"{{{W15}}}paraIdParent") if info is not None else None})
        for entry in result:
            entry["parent"] = para_to_id.get(entry.pop("parent_para"))
        return {"comments": result}
    if spec.action in {"add", "reply"}:
        if spec.paragraph is None or not spec.text:
            raise ValueError("Supply a paragraph and non-empty comment text")
        p = word_tools._paragraph(doc, spec.paragraph)
        runs = text_runs(p, spec.selection) if spec.selection else p.runs
        parent = None
        if spec.action == "reply":
            if spec.comment_id is None: raise ValueError("Supply the parent comment ID")
            comment_part = next((rel.target_part for rel in doc.part.rels.values() if rel.reltype.endswith("/comments")), None)
            parent = next((c for c in etree.fromstring(comment_part.blob) if c.get(qn("w:id")) == str(spec.comment_id)), None) if comment_part else None
            if parent is None:
                raise ValueError("Choose an existing parent comment ID")
        if not runs: runs = [p.add_run()]
        created = doc.add_comment(runs, text=spec.text, author=spec.author)
        extended = _comments_extended(doc)
        root = etree.fromstring(extended.blob)
        paragraph = created._comment_elm[0]
        para_id = uuid.uuid4().hex[:8].upper()
        paragraph.set(f"{{{W14}}}paraId", para_id)
        entry = etree.Element(f"{{{W15}}}commentEx", nsmap={"w15": W15})
        entry.set(f"{{{W15}}}paraId", para_id)
        entry.set(f"{{{W15}}}done", "0")
        if parent is not None:
            parent_para = parent.find(f".//{{{W}}}p")
            parent_pid = parent_para.get(f"{{{W14}}}paraId") if parent_para is not None else None
            if not parent_pid: raise ValueError("The parent comment has no thread metadata and cannot receive a reply")
            entry.set(f"{{{W15}}}paraIdParent", parent_pid)
        root.append(entry); extended._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
        return {"comment_id": int(created._comment_elm.get(qn("w:id"))), "action": spec.action}
    if spec.action == "resolve":
        if spec.comment_id is None: raise ValueError("Supply the comment ID to resolve")
        comments = next((rel.target_part for rel in doc.part.rels.values() if rel.reltype.endswith("/comments")), None)
        if comments is None: raise ValueError("Choose an existing comment ID")
        comment_node = next((c for c in etree.fromstring(comments.blob) if c.get(qn("w:id")) == str(spec.comment_id)), None)
        if comment_node is None: raise ValueError("Choose an existing comment ID")
        para = comment_node.find(f".//{{{W}}}p")
        para_id = para.get(f"{{{W14}}}paraId") if para is not None else None
        if not para_id: raise ValueError("This comment has no thread metadata and cannot be resolved")
        extended = _comments_extended(doc); root = etree.fromstring(extended.blob)
        targets = [e for e in root if e.get(f"{{{W15}}}paraId") == para_id]
        if not targets: raise ValueError("This comment has no thread metadata and cannot be resolved")
        replies = [e for e in root if e.get(f"{{{W15}}}paraIdParent") == para_id]
        for entry in [*targets, *replies]: entry.set(f"{{{W15}}}done", "1")
        extended._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
        return {"comment_id": spec.comment_id, "resolved": True}
    raise ValueError("Choose add, reply, list or resolve")


def _comments_extended(doc):
    reltype = "http://schemas.microsoft.com/office/word/2018/wordml/commentsExtended"
    part = _related(doc, reltype, "/word/commentsExtended.xml", "application/vnd.ms-word.commentsExt+xml",
                    f"{{{W15}}}commentsEx")
    root = etree.fromstring(part.blob)
    if root.tag != f"{{{W15}}}commentsEx":
        root = etree.Element(f"{{{W15}}}commentsEx", nsmap={"w15": W15})
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    return part


def audit(doc, spec):
    if spec.action == "proofread_text":
        paragraphs = doc.paragraphs
        return {"paragraphs": [{"index": i, "text": p.text[:3000], "style": p.style.name}
                               for i, p in enumerate(paragraphs[:120])],
                "truncated": len(paragraphs) > 120}
    issues = []
    previous_level = 0
    for index, p in enumerate(doc.paragraphs):
        match = re.fullmatch(r"Heading ([1-6])", p.style.name)
        if match:
            level = int(match.group(1))
            if not p.text.strip(): issues.append({"type": "empty_heading", "paragraph": index})
            if previous_level and level > previous_level + 1:
                issues.append({"type": "heading_level_skip", "paragraph": index, "from": previous_level, "to": level})
            previous_level = level
    for index, drawing in enumerate(doc.element.xpath(".//wp:docPr")):
        if not drawing.get("descr"):
            issues.append({"type": "image_missing_alt_text", "drawing_id": drawing.get("id"), "index": index})
    for index, table in enumerate(doc.tables):
        if table.rows and not table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"):
            issues.append({"type": "table_header_not_marked", "table": index})
    return {"issues": issues, "count": len(issues), "note": "Contrast and physical page layout need a Word renderer and are not checked."}


def _sheet_values(path, sheet, cell_range):
    if path.suffix.lower() == ".csv":
        import pandas as pd
        values = pd.read_csv(path, header=None, dtype=object).values.tolist()
    elif path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = sheet or wb.active.title
            if sheet not in wb.sheetnames: raise ValueError("Choose an existing source worksheet")
            ws = wb[sheet]
            values = [[v for v in row] for row in ws[cell_range]]
        finally: wb.close()
    else:
        raise ValueError("Cross-file Word tables require an XLSX or CSV source")
    if path.suffix.lower() == ".csv" and cell_range:
        from openpyxl.utils.cell import range_boundaries
        left, top, right, bottom = range_boundaries(cell_range)
        values = [row[left-1:right] for row in values[top-1:bottom]]
    return [["" if value is None else str(value) for value in row] for row in values], sheet or "Sheet1"


def crossfile(doc, spec, working_paths):
    source = working_paths.get(spec.source_file_id)
    if source is None: raise ValueError("Choose a source spreadsheet from this session")
    if spec.action == "snapshot_table":
        if not spec.cell_range: raise ValueError("Supply a source cell range")
        values, sheet = _sheet_values(source, spec.sheet, spec.cell_range)
        if not values or not values[0]: raise ValueError("The selected source range is empty")
        table = doc.add_table(rows=len(values), cols=len(values[0]))
        table.style = "Table Grid"
        header = OxmlElement("w:tblHeader")
        table.rows[0]._tr.get_or_add_trPr().append(header)
        for r, row in enumerate(values):
            for c, value in enumerate(row): table.cell(r, c).text = value
        marker = OxmlElement("w:tblCaption")
        marker.set(qn("w:val"), f"SmartDocLink|{spec.source_file_id}|{sheet}|{spec.cell_range}")
        table._tbl.tblPr.append(marker)
        if spec.paragraph is not None:
            if spec.paragraph >= len(doc.paragraphs): raise ValueError("Choose a valid insertion paragraph")
            doc.paragraphs[spec.paragraph]._p.addnext(table._tbl)
        return {"rows": len(values), "columns": len(values[0]), "link": "snapshot; refresh explicitly after the source changes"}
    if spec.table_index is None or spec.table_index >= len(doc.tables): raise ValueError("Choose an existing linked table")
    table = doc.tables[spec.table_index]
    marker = table._tbl.tblPr.find(qn("w:tblCaption"))
    if marker is None or not marker.get(qn("w:val"), "").startswith("SmartDocLink|"):
        raise ValueError("The selected table is not a SmartDoc spreadsheet snapshot")
    _, source_id, sheet, cell_range = marker.get(qn("w:val")).split("|", 3)
    if source_id != spec.source_file_id: raise ValueError("Choose the spreadsheet linked to this table")
    values, _ = _sheet_values(source, sheet, cell_range)
    if len(values) != len(table.rows) or len(values[0]) != len(table.columns):
        raise ValueError("Source range dimensions changed; remove and insert the snapshot again")
    for r, row in enumerate(values):
        for c, value in enumerate(row): table.cell(r, c).text = value
    return {"table": spec.table_index, "rows": len(values), "refreshed": True}


def _replace_placeholders(doc, values):
    for p in doc.paragraphs:
        for key, value in values.items():
            token = "{{" + key + "}}"
            if token in p.text: p.text = p.text.replace(token, value)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, value in values.items():
                    token = "{{" + key + "}}"
                    if token in cell.text: cell.text = cell.text.replace(token, value)
    for section in doc.sections:
        for part in (section.header, section.footer):
            for p in part.paragraphs:
                for key, value in values.items():
                    token = "{{" + key + "}}"
                    if token in p.text: p.text = p.text.replace(token, value)


def mail_merge(template_path, data_path, output_path, sheet):
    if data_path.suffix.lower() == ".csv":
        import pandas as pd
        rows = pd.read_csv(data_path, dtype=str, keep_default_na=False).to_dict("records")
    elif data_path.suffix.lower() == ".xlsx":
        wb = load_workbook(data_path, read_only=True, data_only=True)
        try:
            sheet = sheet or wb.active.title
            if sheet not in wb.sheetnames: raise ValueError("Choose an existing recipient worksheet")
            rows = list(wb[sheet].values)
        finally: wb.close()
        if not rows: raise ValueError("The recipient list is empty")
        headers = ["" if value is None else str(value).strip() for value in rows[0]]
        if any(not value for value in headers) or len(headers) != len(set(headers)):
            raise ValueError("Recipient list headers must be non-empty and unique")
        rows = [dict(zip(headers, row)) for row in rows[1:]
                if any(value is not None and str(value).strip() for value in row)]
    else:
        raise ValueError("Mail merge data must be XLSX or CSV")
    if not rows: raise ValueError("The recipient list has no data rows")
    if len(rows) > MAX_MAIL_MERGE_ROWS: raise ValueError(f"Recipient count exceeds the limit of {MAX_MAIL_MERGE_ROWS}")
    template = Document(template_path)
    paragraphs = [p.text for p in template.paragraphs]
    paragraphs.extend(cell.text for table in template.tables for row in table.rows for cell in row.cells)
    paragraphs.extend(p.text for section in template.sections for part in (section.header, section.footer) for p in part.paragraphs)
    placeholders = set(re.findall(r"\{\{([^{}]+)\}\}", "\n".join(paragraphs)))
    missing = placeholders - set(map(str, rows[0]))
    if missing: raise ValueError("Recipient data is missing template fields: " + ", ".join(sorted(missing)))
    letters = []
    for row in rows:
        doc = Document(template_path)
        _replace_placeholders(doc, {str(k): "" if v is None else str(v) for k, v in row.items()})
        letter = output_path.parent / f"merge-{uuid.uuid4().hex}.docx"
        doc.save(letter); letters.append(letter)
    if len(letters) == 1:
        letters[0].replace(output_path)
    else:
        word_tools.merge_documents(letters, output_path)
    for letter in letters: letter.unlink(missing_ok=True)
    return {"letters": len(rows), "fields": sorted(rows[0])}


HANDLERS = {"word_reference": reference, "word_revision": revision, "word_comment": comment,
            "word_audit": audit, "word_crossfile": crossfile}


def edit(path, name, spec, working_paths):
    doc = Document(path)
    before = {str(part.partname): etree.tostring(etree.fromstring(part.blob), encoding="unicode", pretty_print=True).splitlines()
              for part in doc.part.package.parts if part.content_type.endswith("+xml") or part.content_type in {"application/xml", "text/xml"}}
    if name == "word_crossfile": result = crossfile(doc, spec, working_paths)
    else: result = HANDLERS[name](doc, spec)
    after = {str(part.partname): etree.tostring(etree.fromstring(part.blob), encoding="unicode", pretty_print=True).splitlines()
             for part in doc.part.package.parts if part.content_type.endswith("+xml") or part.content_type in {"application/xml", "text/xml"}}
    changes = [[key, "\n".join(left[a:b]), "\n".join(right[c:d])]
               for key in dict.fromkeys([*before, *after])
               for left, right in [(before.get(key, []), after.get(key, []))]
               for tag, a, b, c, d in SequenceMatcher(None, left, right).get_opcodes() if tag != "equal"]
    if not readonly(name, spec.model_dump()): doc.save(path)
    return {**result, "changes": changes}
