from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image
import pytest
from zipfile import ZipFile

from backend.word import content as ops
from word_package_checks import valid


def edit(path, name, image_path=None, **args):
    result = ops.edit(path, name, ops.CATALOG[name][0](file_id="doc", **args),
                      {"img": image_path} if image_path else {})
    valid(path)
    return result


def test_content_editing_sections_and_bad_indexes(tmp_path):
    path = tmp_path / "content.docx"
    doc = Document()
    doc.add_heading("Intro", 1)
    doc.add_paragraph("Keep this. Remove this sentence.")
    doc.add_heading("Details", 1)
    doc.add_paragraph("Section text")
    doc.add_heading("End", 1)
    doc.save(path)
    edit(path, "word_content", action="delete_sentence", index=1, text="Remove this sentence.")
    edit(path, "word_content", action="move_section", heading="Details", destination=4)
    check = Document(path)
    assert check.paragraphs[1].text == "Keep this."
    assert [p.text for p in check.paragraphs].index("Details") < [p.text for p in check.paragraphs].index("End")
    before = path.read_bytes()
    with pytest.raises(ValueError, match="Select an exact heading occurring once"):
        edit(path, "word_content", action="delete_section", heading="Missing")
    assert path.read_bytes() == before


def test_section_deletion_and_replacement(tmp_path):
    path = tmp_path / "sections.docx"
    doc = Document(); doc.add_heading("A", 1); doc.add_paragraph("one"); doc.add_heading("B", 1); doc.save(path)
    edit(path, "word_content", action="replace", index=1, text="rewritten")
    edit(path, "word_content", action="delete_section", heading="A")
    check = Document(path)
    assert [p.text for p in check.paragraphs] == ["B"]
    with pytest.raises(ValueError, match="Supply non-empty text to insert"):
        edit(path, "word_content", action="insert", text=" ")


def test_untouched_word_parts_survive_content_insertion(tmp_path):
    path = tmp_path / "fidelity.docx"; doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Private header"
    doc.sections[0].footer.paragraphs[0].text = "Private footer"
    p = doc.add_paragraph("Keep commented content")
    doc.add_comment(p.runs[0], text="Keep review note", author="Reviewer")
    tracked = doc.add_paragraph()
    ins = OxmlElement("w:ins"); ins.set(qn("w:id"), "17"); ins.set(qn("w:author"), "Reviewer")
    ins.append(tracked.add_run("insertion")._r); tracked._p.append(ins)
    table = doc.add_table(rows=1, cols=1); table.cell(0, 0).text = "Keep table"
    doc.save(path)
    with ZipFile(path) as package:
        before = {name: package.read(name) for name in ("word/comments.xml", "word/header1.xml", "word/footer1.xml", "word/styles.xml")}
    edit(path, "word_content", action="insert", index=0, text="Added in the body")
    with ZipFile(path) as package:
        assert {name: package.read(name) for name in before} == before
    check = Document(path)
    assert check.tables[0].cell(0, 0).text == "Keep table"
    assert check.element.xpath('.//w:ins')


@pytest.mark.parametrize("kind,style", [("bullet", "List Bullet"), ("numbered", "List Number"),
                                          ("blockquote", "Quote"), ("normal", "Normal")])
def test_list_conversions(tmp_path, kind, style):
    path = tmp_path / "lists.docx"; doc = Document(); doc.add_paragraph("Item"); doc.save(path)
    edit(path, "word_list", action="convert", paragraph=0, kind=kind)
    assert Document(path).paragraphs[0].style.name == style


def test_checklist_callout_and_invalid_kind(tmp_path):
    path = tmp_path / "callout.docx"; doc = Document(); doc.add_paragraph("Review"); doc.add_paragraph("Alert"); doc.save(path)
    edit(path, "word_list", action="convert", paragraph=0, kind="checklist")
    edit(path, "word_list", action="convert", paragraph=1, kind="callout")
    check = Document(path)
    assert check.paragraphs[0].text == "\u2610 Review"
    assert check.paragraphs[1]._p.xpath("./w:pPr/w:shd")
    with pytest.raises(ValueError, match="Choose bullet, numbered, checklist, callout, blockquote or normal"):
        edit(path, "word_list", action="convert", paragraph=0, kind="bad")


def test_table_style_sort_resize_and_merge(tmp_path):
    path = tmp_path / "table.docx"; doc = Document(); table = doc.add_table(rows=3, cols=2)
    for row, values in enumerate((("Name", "Value"), ("Zed", "2"), ("Amy", "1"))):
        for col, value in enumerate(values): table.cell(row, col).text = value
    doc.save(path)
    edit(path, "word_table", action="style", table_index=0, style="Table Grid")
    edit(path, "word_table", action="sort", table_index=0, column=0)
    edit(path, "word_table", action="resize", table_index=0, column=0, width_inches=1.5, row=1, height_inches=0.4)
    check = Document(path)
    assert check.tables[0].cell(1, 0).text == "Amy"
    edit(path, "word_table", action="merge_cells", table_index=0, row=1, column=0, end_row=1, end_column=1)
    assert len(Document(path).tables[0].rows) == 3
    with pytest.raises(ValueError, match="Choose a sort column from 0 to 1"):
        edit(path, "word_table", action="sort", table_index=0, column=2)


def test_images_equations_and_basic_shapes(tmp_path):
    image_path = tmp_path / "picture.png"
    Image.new("RGB", (40, 20), "red").save(image_path)
    path = tmp_path / "graphics.docx"; Document().save(path)
    edit(path, "word_graphic", image_path, action="insert_image", image_file_id="img", width_inches=1)
    edit(path, "word_graphic", action="resize_image", image_index=0, width_inches=2)
    edit(path, "word_graphic", action="align_image", image_index=0, alignment="center")
    edit(path, "word_graphic", action="caption_image", image_index=0, caption="A red image")
    edit(path, "word_graphic", action="insert_equation", text="x^2 + y^2 = z^2")
    edit(path, "word_graphic", action="insert_shape", shape="rectangle")
    check = Document(path)
    assert len(check.inline_shapes) == 1
    assert any(p.text == "A red image" for p in check.paragraphs)
    assert any(p.text == "x^2 + y^2 = z^2" for p in check.paragraphs)
    edit(path, "word_graphic", action="delete_image", image_index=0)
    assert len(Document(path).inline_shapes) == 0
    with pytest.raises(ValueError, match="Supported shapes are rectangle, circle, ellipse, arrow and line"):
        edit(path, "word_graphic", action="insert_shape", shape="star")


def test_shapes_and_equations_can_be_resized_aligned_and_deleted(tmp_path):
    path = tmp_path / "objects.docx"; Document().save(path)
    edit(path, "word_graphic", action="insert_shape", shape="circle")
    edit(path, "word_graphic", action="resize_shape", shape_index=0, width_inches=2, height_inches=2)
    edit(path, "word_graphic", action="align_shape", shape_index=0, alignment="center")
    edit(path, "word_graphic", action="insert_equation", text="a + b = c")
    edit(path, "word_graphic", action="resize_equation", equation_index=0, size_pt=18)
    edit(path, "word_graphic", action="align_equation", equation_index=0, alignment="center")
    assert len(Document(path).element.xpath('.//*[local-name()="rect" or local-name()="oval" or local-name()="line"]')) == 1
    edit(path, "word_graphic", action="delete_shape", shape_index=0)
    edit(path, "word_graphic", action="delete_equation", equation_index=0)
    assert len(Document(path).element.xpath('.//*[local-name()="rect" or local-name()="oval" or local-name()="line"]')) == 0
    assert all(not paragraph.text for paragraph in Document(path).paragraphs)


def test_graphic_requires_uploaded_image_and_rejects_complex_equation(tmp_path):
    path = tmp_path / "empty.docx"; Document().save(path)
    with pytest.raises(ValueError, match="Choose an uploaded image from this session"):
        ops.edit(path, "word_graphic", ops.Graphic(file_id="doc", action="insert_image", image_file_id="missing"), {})
    with pytest.raises(ValueError, match="Supply a plain-text equation using supported mathematical characters"):
        edit(path, "word_graphic", action="insert_equation", text="<math><mfrac/></math>")


def test_image_is_auxiliary_for_word_routing():
    from backend import agent
    assert agent.route("insert the uploaded image in the report", ["report.docx", "photo.JPG"]) == ("word_all", False)
    assert "word_graphic" in {item["function"]["name"] for item in agent.tools_for("word_all")}


def test_paragraph_scope_allows_only_selected_w2_content(tmp_path):
    from backend.core.scope import Scope
    path = tmp_path / "scope.docx"; doc = Document(); doc.add_paragraph("One"); doc.add_paragraph("Two"); doc.save(path)
    scope = Scope(file_id="doc", kind="paragraphs", first=1, last=1).resolve(path)
    scope.check("word_content", {"file_id": "doc", "action": "replace", "index": 0})
    scope.check("word_list", {"file_id": "doc", "action": "convert", "paragraph": 0})
    with pytest.raises(ValueError, match="This operation exceeds the selected scope"):
        scope.check("word_content", {"file_id": "doc", "action": "replace", "index": 1})
    with pytest.raises(ValueError, match="This operation exceeds the selected scope"):
        scope.check("word_table", {"file_id": "doc", "action": "sort", "table_index": 0, "column": 0})
