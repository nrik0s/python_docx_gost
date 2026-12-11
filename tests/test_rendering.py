"""Optional layout regression tests; require LibreOffice and Poppler utilities."""

import shutil
import subprocess

import pytest
from docx import Document

from gost import TEMPLATE_ALIASES, process_document
from project_paths import TEMPLATES_DIR

pytestmark = pytest.mark.skipif(
    not (shutil.which("libreoffice") and shutil.which("pdftotext")),
    reason="LibreOffice and pdftotext are required for visual layout checks",
)


@pytest.mark.parametrize("template", ["ЛАБОРАТОРНАЯ.docx", "УЧЕБНО-ПРАКТИЧЕСКАЯ.docx"])
def test_full_title_is_followed_by_body_without_empty_page(tmp_path, template):
    doc = Document()
    doc.add_heading("Проверка оформления", 1)
    doc.add_paragraph("BODY_MARKER")
    source = tmp_path / "source.docx"
    doc.save(source)
    result = process_document(source, TEMPLATES_DIR / template, tmp_path / "result.docx")
    pages = render_pages(result, tmp_path)
    text = "\f".join(pages)
    assert len(pages) == 2, text
    assert "BODY_MARKER" not in pages[0]
    assert "BODY_MARKER" in pages[1]
    assert pages[1].rstrip().endswith("2")


def render_pages(result, tmp_path):
    run = subprocess.run(
        [
            "libreoffice",
            f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_path),
            str(result),
        ],
        capture_output=True,
        text=True,
        timeout=45,
    )
    assert run.returncode == 0, run.stdout + run.stderr
    pdf = tmp_path / "result.pdf"
    assert pdf.is_file()
    text = subprocess.run(
        ["pdftotext", "-layout", str(pdf), "-"],
        capture_output=True,
        text=True,
        check=True,
        timeout=10,
    ).stdout
    pages = text.split("\f")
    if not pages[-1].strip():
        pages.pop()
    return pages


@pytest.mark.parametrize("alias", [a for a in TEMPLATE_ALIASES if a.startswith(("up-", "pp-"))])
def test_practice_forms_render_without_blank_pages(tmp_path, alias):
    doc = Document()
    doc.add_paragraph("PRACTICE_BODY_MARKER")
    source = tmp_path / "source.docx"
    doc.save(source)
    result = process_document(
        source, TEMPLATES_DIR / TEMPLATE_ALIASES[alias], tmp_path / "result.docx"
    )
    pages = render_pages(result, tmp_path)
    assert "PRACTICE_BODY_MARKER" not in pages[0]
    assert "PRACTICE_BODY_MARKER" in pages[-1]
    assert sum(page.count("PRACTICE_BODY_MARKER") for page in pages) == 1
    # A page containing just a footer number is an unwanted empty page.
    assert all(page.strip().strip("0123456789").strip() for page in pages)
