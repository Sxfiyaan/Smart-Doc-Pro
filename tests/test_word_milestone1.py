from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import pytest

from backend.word import structure as ops
from docx.enum.text import WD_BREAK
from word_package_checks import valid, untouched_parts


@pytest.fixture
def source(tmp_path):
    path = tmp_path / "brief.docx"
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Internal"
    doc.sections[0].footer.paragraphs[0].text = "Original footer"
    doc.add_heading("Overview", 1)
    p = doc.add_paragraph("First ")
    p.add_run("draft").italic = True
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Preserve table"
    doc.add_section(WD_SECTION_START.NEW_PAGE)
    doc.add_heading("Appendix", 2)
    p = doc.add_paragraph("Protected")
    doc.add_comment(p.runs[0], text="Keep comment", author="Sam")
    ins = OxmlElement("w:ins")
    ins.set(qn("w:id"), "42")
    ins.set(qn("w:author"), "Sam")
    ins.append(p.add_run(" revision")._r)
    p._p.append(ins)
    doc.save(path)
    return path


def edit(path, tool, **args):
    spec = ops.CATALOG[tool][0](file_id="f", **args)
    before = untouched_parts(path, tool, args)
    result = ops.edit(path, tool, spec)
    valid(path)
    assert untouched_parts(path, tool, dict(args, _after_move=tool == "word_outline" and args.get("action") == "move")) == before
    return result


def test_metadata_and_format(source):
    edit(source, "word_metadata", action="set", title="Plan", author="Ada")
    edit(source, "word_format", target="text", paragraph=1, text="st dra", bold=True)
    doc = Document(source)
    assert doc.core_properties.title == "Plan"
    assert "".join(r.text for r in doc.paragraphs[1].runs if r.bold) == "st dra"
    assert doc.paragraphs[1].runs[-1].italic


def test_section_local_layout_and_footer(source):
    edit(source, "word_structure", action="layout", section=1, orientation="landscape", columns=2)
    edit(source, "word_running_content", action="set", section=0, part="footer", text="Page ", fields=["PAGE"])
    doc = Document(source)
    assert doc.sections[1].page_width > doc.sections[1].page_height
    assert doc.sections[0].page_width < doc.sections[0].page_height
    assert doc.sections[1].footer.paragraphs[0].text == "Original footer"
    assert doc.sections[0].footer._element.xpath(".//w:fldSimple")[0].get(qn("w:instr")) == "PAGE"


def test_outline_toc(source):
    edit(source, "word_outline", action="promote", paragraph=3)
    edit(source, "word_toc", action="insert")
    edit(source, "word_toc", action="update")
    doc = Document(source)
    assert doc.paragraphs[3].style.name == "Heading 1"
    anchors = doc.element.xpath(".//w:hyperlink/@w:anchor")
    assert len(anchors) == 2
    assert set(anchors) <= set(doc.element.xpath(".//w:bookmarkStart/@w:name"))


@pytest.mark.parametrize("tool,args", [
    ("word_metadata", {"action":"set", "description":"Updated"}),
    ("word_outline", {"action":"set_level", "paragraph":0, "level":3}),
    ("word_format", {"target":"style", "style":"Normal", "line_spacing":1.15}),
    ("word_format", {"target":"paragraph", "paragraph":0, "size_pt":18, "color":"000080",
                     "highlight":"yellow", "font":"Arial", "underline":True, "alignment":"center"}),
    ("word_toc", {"action":"insert", "max_level":1}),
    ("word_structure", {"action":"layout", "section":0, "columns":3}),
    ("word_running_content", {"action":"set", "part":"footer", "section":0, "variant":"first", "text":"Draft"}),
])
def test_fidelity(source, tool, args):
    def protected_parts():
        doc = Document(source)
        with ZipFile(source) as package:
            return (doc.tables[0]._tbl.xml, doc.paragraphs[-1]._p.xml, package.read("word/comments.xml"),
                    package.read("word/header1.xml"), package.read("word/footer1.xml"),
                    doc.styles["Caption"]._element.xml)
    before = protected_parts()
    edit(source, tool, **args)
    assert protected_parts() == before


@pytest.mark.parametrize("tool,args,error", [
    ("word_structure", {"action":"layout", "section":7}, "Choose a section index from 0 to 1"),
    ("word_structure", {"action":"layout", "section":1}, "Supply orientation or columns"),
    ("word_structure", {"action":"remove_break", "section":1}, "The last section has no following section break"),
    ("word_structure", {"action":"move_section", "section":0, "destination":4}, "Choose a destination section index from 0 to 1"),
    ("word_structure", {"action":"delete_page", "page":0}, "Move or delete page blocks within a single-section document"),
    ("word_structure", {"action":"jump", "page":7}, "Choose an explicit page index from 0 to 0"),
    ("word_outline", {"action":"promote", "paragraph":0}, "Choose a heading level between 1 and 6"),
    ("word_outline", {"action":"demote", "paragraph":1}, "Select an H1-H6 heading to promote or demote"),
    ("word_outline", {"action":"move", "paragraph":0, "destination":3}, "Move paragraphs within a section; use move_section for a section boundary"),
    ("word_format", {"target":"text", "paragraph":1, "text":"missing", "bold":True}, "Select text occurring exactly once in the paragraph"),
    ("word_format", {"target":"style", "style":"Missing", "bold":True}, "Choose an existing paragraph style"),
    ("word_format", {"target":"paragraph", "paragraph":0}, "Supply at least one formatting property"),
    ("word_metadata", {"action":"set"}, "Supply at least one metadata property"),
    ("word_metadata", {"action":"read","author":"Wrong"}, "Use set to change metadata"),
    ("word_running_content", {"section":0,"action":"remove","part":"footer","text":"x"}, "Omit text and fields when removing running content"),
    ("word_running_content", {"section":0,"action":"set","part":"header"}, "Supply text or fields for the running content"),
    ("word_toc", {"action":"update"}, "Choose a document with one SmartDoc TOC to update"),
])
def test_invalid_request_leaves_package_intact(source, tool, args, error):
    original = source.read_bytes()
    with pytest.raises(ValueError) as caught:
        edit(source, tool, **args)
    assert str(caught.value) == error
    assert source.read_bytes() == original


def test_empty_document_and_read_only_queries(tmp_path):
    path = tmp_path / "blank.docx"
    Document().save(path)
    original = path.read_bytes()
    assert edit(path, "word_structure", action="inspect")["sections"][0]["blocks"] == 0
    assert edit(path, "word_structure", action="jump", section=0)["excerpt"] == []
    assert edit(path, "word_metadata", action="read")["title"] == ""
    for name, args, error in [
        ("word_toc", {"action":"insert"}, "Add an H1-H6 heading in the selected TOC levels first"),
        ("word_structure", {"action":"delete_section_contents","section":0}, "Keep at least one section"),
        ("word_structure", {"action":"delete_page","page":0}, "No explicit page boundary; Word determines physical pagination"),
    ]:
        with pytest.raises(ValueError) as caught:
            edit(path, name, **args)
        assert str(caught.value) == error
    assert path.read_bytes() == original


def test_reorder_delete_sections_and_inheritance(source):
    edit(source, "word_structure", action="move_section", section=1, destination=0)
    doc = Document(source)
    assert doc.paragraphs[0].text == "Appendix"
    assert doc.paragraphs[-3].text == "Overview"
    assert [s.footer.paragraphs[0].text for s in doc.sections] == ["Original footer"] * 2
    assert doc.paragraphs[1]._p.xpath(".//w:ins")
    edit(source, "word_structure", action="delete_section_contents", section=1)
    doc = Document(source)
    assert len(doc.sections) == 1 and not doc.tables
    assert doc.paragraphs[0].text == "Appendix"


def test_breaks_navigation_and_outline_moves(tmp_path):
    p = tmp_path / "pages.docx"
    doc = Document()
    for text in ("One", "Two", "Three"):
        doc.add_paragraph(text)
    doc.save(p)
    edit(p, "word_structure", action="page_break", paragraph=1)
    assert edit(p, "word_structure", action="jump", page=1)["excerpt"] == ["Two", "Three"]
    edit(p, "word_structure", action="move_page", page=1, destination=0)
    assert [x.text for x in Document(p).paragraphs] == ["Two", "Three", "One"]
    edit(p, "word_structure", action="delete_page", page=1)
    edit(p, "word_outline", action="move", paragraph=0, destination=1)
    edit(p, "word_outline", action="set_level", paragraph=1, level=3)
    edit(p, "word_outline", action="demote", paragraph=1)
    assert Document(p).paragraphs[1].style.name == "Heading 4"
    edit(p, "word_structure", action="section_break", paragraph=0, break_type="continuous")
    assert len(Document(p).sections) == 2
    edit(p, "word_structure", action="remove_break", section=0)
    assert [x.text for x in Document(p).paragraphs] == ["Three", "Two"]
    edit(p, "word_structure", action="append_section", break_type="odd_page")
    assert Document(p).sections[1].start_type == WD_SECTION_START.ODD_PAGE


@pytest.mark.parametrize("action,break_type,expected", [
    ("section_break", None, WD_SECTION_START.NEW_PAGE),
    ("section_break", "next_page", WD_SECTION_START.NEW_PAGE),
    ("section_break", "continuous", WD_SECTION_START.CONTINUOUS),
    ("section_break", "odd_page", WD_SECTION_START.ODD_PAGE),
    ("section_break", "even_page", WD_SECTION_START.EVEN_PAGE),
    ("append_section", None, WD_SECTION_START.NEW_PAGE),
    ("append_section", "next_page", WD_SECTION_START.NEW_PAGE),
    ("append_section", "continuous", WD_SECTION_START.CONTINUOUS),
    ("append_section", "odd_page", WD_SECTION_START.ODD_PAGE),
    ("append_section", "even_page", WD_SECTION_START.EVEN_PAGE),
])
def test_section_start_types_preserve_paragraphs(tmp_path, action, break_type, expected):
    path = tmp_path / f"{action}-{break_type or 'default'}.docx"
    doc = Document(); doc.add_paragraph("Anchor"); doc.add_paragraph("Untouched"); doc.save(path)
    before = [paragraph.text for paragraph in Document(path).paragraphs]
    args = {"action": action}
    if action == "section_break": args["paragraph"] = 0
    if break_type is not None: args["break_type"] = break_type
    edit(path, "word_structure", **args)
    after = Document(path)
    assert after.sections[1].start_type == expected
    assert [paragraph.text for paragraph in after.paragraphs[:len(before)]] == before


def test_running_content_variants(source):
    for kind in ["even", "first", "default"]:
        edit(source, "word_running_content", action="set", section=1, part="header", variant=kind,
             text="Confidential ", fields=["TITLE", "DATE"])
    doc = Document(source)
    assert doc.settings.odd_and_even_pages_header_footer and doc.sections[1].different_first_page_header_footer
    assert doc.sections[0].header.paragraphs[0].text == "Internal"
    assert doc.sections[1].even_page_header._element.xpath(".//w:fldSimple/@w:instr") == ["TITLE", "DATE"]
    edit(source, "word_running_content", action="remove", section=1, part="header")
    assert Document(source).sections[1].header.paragraphs[0].text == ""


def test_file_formats(source, tmp_path, monkeypatch):
    from backend.word import formats
    from reportlab.pdfgen.canvas import Canvas
    def convert(src, filename, action, fmt="docx", **args):
        out = tmp_path / filename
        formats.output(src, out, formats.WordFileSpec(action=action, format=fmt, **args))
        if out.suffix == ".docx":
            valid(out)
        return out
    assert convert(source, "clone.docx", "clone").read_bytes() == source.read_bytes()
    assert convert(source, "open.docx", "import").read_bytes() == source.read_bytes()
    blank = convert(None, "blank.docx", "blank", title="New")
    assert Document(blank).core_properties.title == "New" and not Document(blank).paragraphs
    md = tmp_path / "brief.md"
    md.write_text("# Brief\n\nBody", encoding="utf-8")
    imported = convert(md, "md.docx", "import")
    assert Document(imported).paragraphs[0].style.name == "Heading 1"
    assert convert(imported, "result.md", "export", "md").read_text(encoding="utf-8") == md.read_text()
    pdf = tmp_path / "source.pdf"
    canvas = Canvas(str(pdf))
    canvas.drawString(50, 600, "Extract this text")
    canvas.save()
    assert "Extract this text" in Document(convert(pdf, "pdf.docx", "import")).paragraphs[0].text
    canvas = Canvas(str(pdf))
    canvas.showPage()
    canvas.save()
    with pytest.raises(ValueError, match="OCR is required"):
        convert(pdf, "scan.docx", "import")
    with pytest.raises(ValueError, match="document contains a table"):
        convert(source, "tables.md", "export", "md")
    monkeypatch.setattr(formats, "soffice", lambda: None)
    with pytest.raises(ValueError, match="Install LibreOffice to export DOCX as PDF"):
        convert(source, "result.pdf", "export", "pdf")


def test_blank_document_clears_default_properties_and_keeps_title(tmp_path):
    from backend.word import formats
    path = tmp_path / "blank-metadata.docx"
    formats.output(None, path, formats.WordFileSpec(action="blank", title="New document"))
    properties = Document(path).core_properties
    assert properties.author == ""
    assert properties.comments == ""
    assert properties.title == "New document"


@pytest.mark.parametrize("approve", [True, False])
def test_compound_command_preview_cancel_and_undo(source, monkeypatch, approve):
    from fastapi.testclient import TestClient
    from backend import main
    from test_agent_api import FakeMessage, tool_call, use_fake_groq, wait_for_command
    monkeypatch.setattr(main, "STORAGE_ROOT", source.parent / "sessions")
    original = source.read_bytes()
    with TestClient(main.app) as client:
        sid = client.post("/api/sessions").json()["session_id"]
        base = f"/api/sessions/{sid}"
        fid = client.post(base + "/files", files=[("files", ("brief.docx", original))]).json()["files"][0]["file_id"]
        calls = [("word_metadata", {"action":"set","title":"Updated"}),
                 ("word_structure", {"action":"delete_section_contents","section":0})]
        use_fake_groq(monkeypatch, *[tool_call(str(i), name, dict(args, file_id=fid)) for i,(name,args) in enumerate(calls)],
                      FakeMessage("Removed the first section and changed the title."))
        command = "Delete the first section and its contents, then set the title to Updated."
        result = wait_for_command(client, sid, client.post(base+"/commands", json={"command":command}))
        assert result["status"] == "confirmation_required"
        steps = result["confirmation"]["steps"]
        assert [step["action"] for step in steps] == [name for name, _ in calls]
        assert "Preserve table" in str(steps[1]["exact"])
        assert all(item["command"] == command for item in result["activity"] if "command_id" in item)
        result = wait_for_command(client, sid, client.post(base+"/commands/confirm", json={
            "confirmed":approve, "confirmation_id":result["confirmation_id"]}))
        if approve:
            out = source.parent / "download.docx"
            out.write_bytes(client.get(result["files"][0]["download_url"]).content)
            valid(out)
            doc = Document(out)
            assert doc.core_properties.title == "Updated" and not doc.tables
            assert doc.paragraphs[0].text == "Appendix"
            assert client.post(base+"/undo").json()["current_files"][0]["file_id"] == fid
        else:
            assert result["status"] == "cancelled"
        assert client.get(base + f"/files/{fid}/download").content == original


def test_scope_checks(source):
    from backend.core.scope import Scope
    scope = Scope(file_id="f",kind="section",first=2).resolve(source)
    scope.check("word_structure", {"file_id":"f","action":"layout","section":1})
    scope.check("word_format", {"file_id":"f","target":"paragraph","paragraph":3})
    for tool, args in [
        ("word_structure", {"action":"layout","section":0}),
        ("word_format", {"target":"style","style":"Normal","paragraph":3}),
        ("word_outline", {"action":"move","paragraph":3,"destination":0}),
        ("word_running_content", {"part":"footer","section":0}),
    ]:
        with pytest.raises(ValueError, match="exceeds the selected scope"):
            scope.check(tool, dict(file_id="f", **args))


def test_libreoffice_pdf_smoke(source, tmp_path):
    from backend.word.formats import output, WordFileSpec, soffice
    if not soffice():
        pytest.skip("LibreOffice is not installed")
    dest = tmp_path / "render.pdf"
    output(source, dest, WordFileSpec(action="export", format="pdf"))
    assert dest.read_bytes().startswith(b"%PDF")


def test_blank_heading_toc_and_misaddressed_page(source):
    original = source.read_bytes()
    with pytest.raises(ValueError, match="Choose either a section or an explicit page"):
        edit(source, "word_structure", action="jump", section=0, page=0)
    assert source.read_bytes() == original


def test_deleted_section_preview_includes_its_text_and_complete_tables(source):
    result = edit(source, "word_structure", action="delete_section_contents", section=0)
    assert ["Removed section 1", "Overview\nFirst draft\nPreserve table\n", ""] in result["changes"]


def test_file_rejects_corrupt_clone(tmp_path):
    from backend.word.formats import WordFileSpec, output
    path = tmp_path / "bad.docx"
    path.write_bytes(b"invalid")
    dest = tmp_path / "clone.docx"
    with pytest.raises(ValueError, match="Choose a readable DOCX document"):
        output(path, dest, WordFileSpec(action="clone", file_id="f"))
    assert not dest.exists()


def test_running_content_preview_shows_effective_text_and_global_setting(source):
    result = edit(source, "word_running_content", action="set", section=0, part="footer", text="New")
    assert ["Effective footer", "Original footer", "New"] in result["changes"]
    result = edit(source, "word_running_content", action="set", section=1, part="header", variant="even", text="Even")
    assert any("odd/even" in str(row).lower() for row in result["changes"])


def test_navigation_does_not_promise_physical_page_numbers(source):
    doc = Document(source)
    doc.paragraphs[1].add_run().add_break(WD_BREAK.PAGE)
    doc.save(source)
    original = source.read_bytes()
    with pytest.raises(ValueError, match="inline breaks need Word"):
        edit(source, "word_structure", action="jump", page=0)
    assert source.read_bytes() == original


def test_format_rejects_wrong_scope_and_unsafe_selection(source):
    original = source.read_bytes()
    with pytest.raises(ValueError, match="Use the style target to change a named style"):
        edit(source, "word_format", target="paragraph", paragraph=0, style="Normal", bold=True)
    assert source.read_bytes() == original


@pytest.mark.parametrize("name,args,msg", [
    ("word_outline", {"action":"move", "paragraph":0}, "Choose a destination paragraph"),
    ("word_outline", {"action":"set_level", "paragraph":20, "level":2}, "Paragraph 20 was not found; valid indexes are 0 to 4"),
    ("word_structure", {"action":"section_break","paragraph":2}, "This paragraph already ends a section"),
    ("word_structure", {"action":"move_page","page":0,"destination":2}, "Move or delete page blocks within a single-section document"),
    ("word_running_content", {"action":"remove","part":"footer","section":9}, "Choose a section index from 0 to 1"),
    ("word_toc", {"action":"insert","location":30}, "Paragraph 30 was not found; valid indexes are 0 to 4"),
])
def test_structure_target_errors(source, name, args, msg):
    original = source.read_bytes()
    with pytest.raises(ValueError) as caught:
        edit(source, name, **args)
    assert str(caught.value) == msg
    assert source.read_bytes() == original


def test_toc_updates_existing_links_and_rejects_second_insert(source):
    edit(source, "word_toc", action="insert", location=1)
    before = source.read_bytes()
    with pytest.raises(ValueError, match="A SmartDoc TOC already exists; use update"):
        edit(source, "word_toc", action="insert")
    assert source.read_bytes() == before
    doc = Document(source)
    doc.paragraphs[0].runs[0].text = "New overview"
    doc.save(source)
    edit(source, "word_toc", action="update", max_level=1)
    doc = Document(source)
    assert doc.element.xpath(".//w:sdt//w:hyperlink//w:t/text()") == ["New overview"]
    assert doc.settings.element.xpath("./w:updateFields/@w:val") == ["true"]


def test_format_rejects_ambiguous_selection_and_invalid_target(source):
    original = source.read_bytes()
    for args, message in [
        (dict(target="paragraph", paragraph=1, text="draft", bold=True), "Use the text target to format a text selection"),
        (dict(target="style", paragraph=1, style="Normal", bold=True), "Choose only a style for a global style update"),
    ]:
        with pytest.raises(ValueError) as caught:
            edit(source, "word_format", **args)
        assert str(caught.value) == message
        assert source.read_bytes() == original


def test_section_scope_context_excludes_other_sections(source):
    from backend import agent, main
    from backend.core.scope import Scope
    session = main.Session("test", source.parent)
    session.files["f"] = main.SessionFile("f", "brief.docx", source, source.stat().st_size)
    session.current_file_ids = ["f"]
    ctx = agent.start_command(session, "Make the appendix landscape", scope=Scope(file_id="f",kind="section",first=2))
    try:
        assert "Overview" not in ctx.messages[-1]["content"]
        assert "Appendix" in ctx.messages[-1]["content"] and "section index 1" in ctx.messages[0]["content"]
    finally:
        agent.abort_context(ctx)


def test_blank_creation_and_import_through_api(tmp_path, monkeypatch):
    from fastapi.testclient import TestClient
    from backend import main
    from test_agent_api import FakeMessage, tool_call, use_fake_groq, wait_for_command
    monkeypatch.setattr(main, "STORAGE_ROOT", tmp_path/"sessions")
    with TestClient(main.app) as client:
        sid = client.post("/api/sessions").json()["session_id"]
        base = f"/api/sessions/{sid}"
        use_fake_groq(monkeypatch, tool_call("blank","word_file",{"action":"blank","title":"Draft"}))
        result = wait_for_command(client, sid, client.post(base+"/commands",json={
            "command":"Create a blank Word document","output_format":"docx"}))
        path = tmp_path/"blank.docx"
        path.write_bytes(client.get(result["files"][0]["download_url"]).content)
        valid(path)
        assert Document(path).core_properties.title == "Draft"
        uploaded = client.post(base+"/files",files=[("files", ("notes.md", b"# Agenda\n\nDiscuss"))])
        assert uploaded.status_code == 201
        fid = uploaded.json()["files"][0]["file_id"]
        use_fake_groq(monkeypatch, tool_call("import","word_file",{"action":"import","file_id":fid}),
                      FakeMessage("Imported the Markdown."))
        result = wait_for_command(client, sid, client.post(base+"/commands",json={"command":"Import notes.md into Word"}))
        path.write_bytes(client.get(result["files"][0]["download_url"]).content)
        valid(path)
        assert Document(path).paragraphs[0].style.name == "Heading 1"


def test_page_reorder_preserves_bookmarks_crossing_destination(tmp_path):
    p = tmp_path / "bookmarks.docx"
    doc = Document()
    for text in ("One","Two","Three"):
        para = doc.add_paragraph(text)
        if text != "One":
            para.paragraph_format.page_break_before = True
    for i, tag in [(0,"bookmarkStart"),(1,"bookmarkEnd")]:
        marker = OxmlElement("w:"+tag)
        marker.set(qn("w:id"),"7")
        if i == 0:
            marker.set(qn("w:name"),"Span")
        doc.paragraphs[i]._p.append(marker)
    doc.save(p)
    before = p.read_bytes()
    with pytest.raises(ValueError, match="bookmark or comment boundary"):
        edit(p,"word_structure",action="move_page",page=0,destination=2)
    assert p.read_bytes() == before


def test_ambiguous_delete_asks_before_model_or_file_changes(source, monkeypatch):
    from backend import agent, main
    session = main.Session("test", source.parent)
    session.files["f"] = main.SessionFile("f", "brief.docx", source, source.stat().st_size)
    session.current_file_ids = ["f"]
    ctx = agent.start_command(session, "Delete section 2.")
    monkeypatch.setattr(agent, "_model_client", lambda: pytest.fail("Ambiguous deletion reached the model"))
    result = agent.run_loop(session, ctx)
    assert not result["files"] and not session.undo_history
    assert "break" in result["summary"] and "contents" in result["summary"]


def test_deleted_table_preview_includes_rows_beyond_ten(source):
    from backend.tools.word_tools import destructive_preview
    doc = Document(source)
    for i in range(11):
        doc.tables[0].add_row().cells[0].text = f"Row {i}"
    doc.save(source)
    preview = destructive_preview(source, "delete_table", {"table_index":0})
    assert len(preview["values"]) == 12 and preview["values"][-1] == ["Row 10"]


def test_clear_preview_includes_body_and_running_content(source):
    from backend import main, agent
    session = main.Session("test", source.parent)
    session.files["f"] = main.SessionFile("f", "brief.docx", source, source.stat().st_size)
    session.current_file_ids = ["f"]
    ctx = agent.start_command(session, "delete all the content from the file")
    try:
        result = agent.run_loop(session, ctx)
        exact = str(result["confirmation"]["exact"])
        assert "Original footer" in exact and "Preserve table" in exact and "revision" in exact
    finally:
        agent.abort_context(ctx)
