"""Word package and fidelity assertions shared by milestone tests."""
from pathlib import PurePosixPath
import posixpath
from tempfile import TemporaryDirectory
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from backend.word.formats import output, soffice, WordFileSpec


def valid(path):
    Document(path)
    with ZipFile(path) as package:
        names = set(package.namelist())
        for name in names:
            if not name.endswith((".xml", ".rels")):
                continue
            root = etree.fromstring(package.read(name))
            if name.endswith(".rels"):
                ids = [rel.get("Id") for rel in root]
                assert len(ids) == len(set(ids)), name
                base = str(PurePosixPath(name).parent.parent)
                for rel in root:
                    if rel.get("TargetMode") != "External":
                        dest = posixpath.normpath(posixpath.join(base, rel.get("Target")))
                        assert dest.lstrip("/") in names, (name, dest)
            for tag in ("bookmarkStart", "bookmarkEnd", "docPr", "footnote", "comment"):
                ids = [e.get(qn("w:id"), e.get("id")) for e in root.xpath(f'.//*[local-name()="{tag}"]')]
                assert len(ids) == len(set(ids)), (name, tag)
            starts, ends = ({e.get(qn("w:id")) for e in root.xpath(f'.//*[local-name()="{tag}"]')}
                            for tag in ("bookmarkStart","bookmarkEnd"))
            assert starts == ends, name
    if soffice():
        with TemporaryDirectory() as tmp:
            dest = Path(tmp) / "smoke.pdf"
            output(path, dest, WordFileSpec(action="export", format="pdf"))
            assert dest.read_bytes().startswith(b"%PDF")


def untouched_parts(path, tool, args):
    """Fingerprint content that this operation cannot legitimately edit."""
    with ZipFile(path) as package:
        result = {name: package.read(name) for name in package.namelist()
                  if name.startswith(("word/comments", "word/media/", "word/footnotes", "word/endnotes"))}
        if not (tool == "word_format" and args.get("target") == "style"):
            result["styles"] = package.read("word/styles.xml")
        if tool != "word_running_content":
            for name in package.namelist():
                if name.startswith(("word/header", "word/footer")):
                    result[name] = package.read(name)
    doc = Document(path)
    if tool == "word_running_content":
        # Word stores these section settings inside the preceding paragraph.
        refs = doc.element.xpath(".//w:sectPr/w:" + args["part"] + "Reference")
        for node in refs:
            if node.get(qn("w:type")) == args.get("variant", "default"):
                node.getparent().remove(node)
        if args.get("variant") == "first":
            for node in doc.element.xpath(".//w:sectPr/w:titlePg"):
                node.getparent().remove(node)
    if tool != "word_structure" or args.get("action") not in {"delete_page","delete_section_contents"}:
        result["tables"] = sorted(t._tbl.xml for t in doc.tables)
        result["revisions"] = sorted(etree.tostring(e,method="c14n") for e in doc.element.xpath(".//w:ins | .//w:del"))
    if tool in {"word_format", "word_outline", "word_metadata", "word_running_content"}:
        paragraphs = doc.paragraphs
        selected = args.get("paragraph")
        result["untouched_paragraphs"] = sorted(
            p._p.xml for i,p in enumerate(paragraphs)
            if selected is None or (i != (args["destination"] if args.get("_after_move") else selected)))
    return result
