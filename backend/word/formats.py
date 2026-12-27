"""Independent file outputs for the Word lifecycle tool."""
import re
import shutil
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Literal
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.text.paragraph import Paragraph
from pydantic import BaseModel, ConfigDict
from pypdf import PdfReader


class WordFileSpec(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True)
    action: Literal["blank", "clone", "import", "export"]
    file_id: str | None = None
    format: Literal["docx", "md", "pdf"] = "docx"
    title: str | None = None


def soffice():
    return shutil.which("soffice") or next((str(p) for p in (
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ) if p.is_file()), None)


def output(source, dest, spec):
    if spec.action != "export" and spec.format != "docx":
        raise ValueError("Blank, clone and import operations produce DOCX")
    if spec.action == "blank":
        if source is not None:
            raise ValueError("Omit file_id for a blank document")
        doc = Document()
        doc.core_properties.author = ""
        doc.core_properties.comments = ""
        if spec.title is not None:
            doc.core_properties.title = spec.title
        doc.save(dest)
        return
    if source is None:
        raise ValueError("Choose a source file")
    suffix = source.suffix.lower()
    if spec.action == "import" and suffix in {".md", ".pdf"}:
        doc = Document()
        if suffix == ".pdf":
            reader = PdfReader(source)
            if reader.is_encrypted:
                raise ValueError("Unlock the PDF before importing")
            for page in reader.pages:
                text = page.extract_text()
                if not text or not text.strip():
                    raise ValueError("PDF contains a page without extractable text; OCR is required")
                doc.add_paragraph(text)
            if not reader.pages:
                raise ValueError("PDF has no pages to import")
        else:
            for line in source.read_text(encoding="utf-8-sig").splitlines():
                match = re.fullmatch(r"(#{1,6}) (.+)", line)
                if match:
                    doc.add_heading(match[2], len(match[1]))
                elif line:
                    doc.add_paragraph(line)
        doc.save(dest)
        return
    if suffix != ".docx":
        raise ValueError("Choose a DOCX source or import Markdown or PDF first")
    if spec.format == "docx":
        try:
            Document(source)
        except (BadZipFile, PackageNotFoundError, KeyError, ValueError) as exc:
            raise ValueError("Choose a readable DOCX document") from exc
        shutil.copyfile(source, dest)
    elif spec.format == "md":
        doc = Document(source)
        lines = []
        for block in doc.iter_inner_content():
            if not isinstance(block, Paragraph):
                raise ValueError("Markdown export supports text and headings; the document contains a table")
            heading = re.fullmatch(r"Heading ([1-6])", block.style.name)
            lines.append(("#" * int(heading[1]) + " " if heading else "") + block.text)
        dest.write_text("\n\n".join(lines), encoding="utf-8")
    else:
        binary = soffice()
        if not binary:
            raise ValueError("Install LibreOffice to export DOCX as PDF")
        with TemporaryDirectory() as directory:
            tmp = Path(directory)
            process = subprocess.run([binary, "-env:UserInstallation=" + (tmp / "profile").as_uri(),
                                      "--headless", "--convert-to", "pdf", "--outdir", directory,
                                      str(source.resolve())], capture_output=True, timeout=120)
            converted = tmp / (source.stem + ".pdf")
            if process.returncode or not converted.is_file():
                raise ValueError("LibreOffice could not export this document as PDF")
            shutil.copyfile(converted, dest)
