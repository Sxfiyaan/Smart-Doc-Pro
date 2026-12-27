from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
import pytest

from backend.word import w3
from word_package_checks import valid


def edit(path, name, **args):
    spec = w3.CATALOG[name][0](file_id="doc", **args)
    result = w3.edit(path, name, spec, {})
    valid(path)
    return result


def test_footnotes_endnotes_citations_and_cross_reference(tmp_path):
    path = tmp_path / "references.docx"
    doc = Document(); doc.add_paragraph("Claim"); doc.add_paragraph("Source target"); doc.save(path)
    foot = edit(path, "word_reference", action="add_note", note_type="footnote", paragraph=0, text="Footnote text")
    edit(path, "word_reference", action="add_note", note_type="footnote", paragraph=1, text="Second footnote")
    end = edit(path, "word_reference", action="add_note", note_type="endnote", paragraph=1, text="Endnote text")
    edit(path, "word_reference", action="edit_note", note_type="footnote", note_id=foot["note_id"], text="Updated footnote")
    edit(path, "word_reference", action="citation", paragraph=0, text="Smith, 2026")
    result = edit(path, "word_reference", action="cross_reference", paragraph=0, target_paragraph=1)
    assert result["fields"].startswith("Word updates")
    edit(path, "word_reference", action="bibliography", sources=["Smith, A. (2026). Example."])
    edit(path, "word_reference", action="delete_note", note_type="footnote", note_id=foot["note_id"])
    edit(path, "word_reference", action="delete_note", note_type="endnote", note_id=end["note_id"])
    check = Document(path)
    assert check.paragraphs[1]._p.xpath(".//w:footnoteReference[@w:id='1']")
    assert check.paragraphs[1]._p.xpath(".//w:bookmarkStart")
    with ZipFile(path) as package:
        assert "word/footnotes.xml" in package.namelist()
        assert "word/endnotes.xml" in package.namelist()
        assert b"Second footnote" in package.read("word/footnotes.xml")


def test_tracked_revisions_can_be_grouped_and_accepted_or_rejected(tmp_path):
    path = tmp_path / "revisions.docx"
    doc = Document(); doc.add_paragraph("The adress is wrong."); doc.add_paragraph("The tone is stiff."); doc.save(path)
    edit(path, "word_revision", action="track_replace", paragraph=0, original="adress", replacement="address", category="spelling")
    edit(path, "word_revision", action="track_replace", paragraph=1, original="stiff", replacement="clear", category="tone")
    listed = edit(path, "word_revision", action="list")
    assert len(listed["revisions"]) == 4
    edit(path, "word_revision", action="accept", category="spelling")
    check = Document(path)
    assert "address" in check.paragraphs[0].text and "adress" not in check.paragraphs[0].text
    assert check.paragraphs[1]._p.xpath(".//w:del")
    edit(path, "word_revision", action="reject", category="tone")
    assert "stiff" in Document(path).paragraphs[1].text
    assert not Document(path).element.xpath(".//w:ins | .//w:del")


def test_comments_support_anchor_reply_list_and_resolve(tmp_path):
    path = tmp_path / "comments.docx"
    doc = Document(); doc.add_paragraph("Review this sentence."); doc.save(path)
    added = edit(path, "word_comment", action="add", paragraph=0, selection="this sentence",
                 text="Please verify this.", author="Ada")
    assert Document(path).paragraphs[0]._p.xpath(".//w:commentRangeStart")
    reply = edit(path, "word_comment", action="reply", paragraph=0, comment_id=added["comment_id"], text="Verified.", author="Sam")
    listed = edit(path, "word_comment", action="list")
    assert [item["id"] for item in listed["comments"]] == [added["comment_id"], reply["comment_id"]]
    assert listed["comments"][1]["parent"] == added["comment_id"]
    edit(path, "word_comment", action="resolve", comment_id=added["comment_id"])
    with ZipFile(path) as package:
        assert "word/commentsExtended.xml" in package.namelist()
        from lxml import etree
        root = etree.fromstring(package.read("word/commentsExtended.xml"))
        assert any(node.get("{http://schemas.microsoft.com/office/word/2012/wordml}done") == "1" for node in root)
        assert all(node.get("{http://schemas.microsoft.com/office/word/2012/wordml}done") == "1" for node in root)


def test_accessibility_audit_is_read_only_and_reports_structure(tmp_path):
    path = tmp_path / "audit.docx"
    doc = Document(); doc.add_heading("", 1); doc.add_heading("Skipped level", 3)
    table = doc.add_table(rows=1, cols=1); table.cell(0, 0).text = "Data"
    doc.save(path); original = path.read_bytes()
    result = edit(path, "word_audit", action="accessibility")
    assert {issue["type"] for issue in result["issues"]} >= {"empty_heading", "heading_level_skip", "table_header_not_marked"}
    assert path.read_bytes() == original
    assert edit(path, "word_audit", action="proofread_text")["paragraphs"][0]["style"] == "Heading 1"


def test_spreadsheet_snapshot_refresh_and_mail_merge(tmp_path):
    data_path = tmp_path / "people.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "People"
    ws.append(["Name", "City"]); ws.append(["Asha", "Pune"]); ws.append(["Ben", "Delhi"]); wb.save(data_path)
    doc_path = tmp_path / "template.docx"
    doc = Document(); doc.add_paragraph("Hello {{Name}} from {{City}}."); doc.save(doc_path)
    source_id = "sheet1"
    result = w3.edit(doc_path, "word_crossfile", w3.CrossFile(file_id="doc", action="snapshot_table",
                    source_file_id=source_id, sheet="People", cell_range="A1:B3"), {source_id: data_path})
    assert result["rows"] == 3
    wb = load_workbook(data_path); wb["People"]["A2"] = "Asha Rao"; wb.save(data_path); wb.close()
    result = w3.edit(doc_path, "word_crossfile", w3.CrossFile(file_id="doc", action="refresh_table",
                    source_file_id=source_id, table_index=0), {source_id: data_path})
    assert result["refreshed"] is True
    valid(doc_path)
    output = tmp_path / "letters.docx"
    result = w3.mail_merge(doc_path, data_path, output, "People")
    assert result["letters"] == 2
    merged = Document(output)
    text = "\n".join(p.text for p in merged.paragraphs)
    assert "Asha Rao" in text and "Ben" in text
    valid(output)


def test_mail_merge_rejects_missing_template_fields_before_writing(tmp_path):
    template = tmp_path / "template.docx"; doc = Document(); doc.add_paragraph("Hello {{FirstName}}"); doc.save(template)
    data = tmp_path / "recipients.csv"; data.write_text("Name\nAsha\n", encoding="utf-8")
    output = tmp_path / "letters.docx"
    with pytest.raises(ValueError, match="Recipient data is missing template fields: FirstName"):
        w3.mail_merge(template, data, output, None)
    assert not output.exists()


@pytest.mark.parametrize("name,args,error", [
    ("word_reference", {"action": "add_note", "note_type": "footnote", "paragraph": 0}, "Supply a valid paragraph and non-empty note text"),
    ("word_revision", {"action": "accept", "revision_id": 99}, "Choose an existing revision ID or category"),
    ("word_comment", {"action": "reply", "paragraph": 0, "comment_id": 99, "text": "Reply"}, "Choose an existing parent comment ID"),
])
def test_invalid_w3_requests_leave_docx_unchanged(tmp_path, name, args, error):
    path = tmp_path / "invalid.docx"; doc = Document(); doc.add_paragraph("Text"); doc.save(path)
    original = path.read_bytes()
    with pytest.raises(ValueError, match=error):
        edit(path, name, **args)
    assert path.read_bytes() == original
