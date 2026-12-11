import os
import subprocess
import sys

import pytest
from docx import Document
from docx.shared import Cm

from gost import TEMPLATE_ALIASES, process_document
from project_paths import PROJECT_DIR, TEMPLATES_DIR


@pytest.mark.parametrize("alias", TEMPLATE_ALIASES)
def test_cli_all_bundled_templates_from_another_directory(tmp_path, docx_bytes, alias):
    source = tmp_path / "Исходный документ.docx"
    original = docx_bytes("Текст учебной работы")
    source.write_bytes(original)
    result = tmp_path / "output" / f"{alias}.docx"
    run = subprocess.run(
        [sys.executable, "-B", str(PROJECT_DIR / "gost.py"), alias, str(source), "-o", str(result)],
        cwd=tmp_path,
        capture_output=True,
        text=True,
        env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1"},
    )
    assert run.returncode == 0, run.stderr
    assert source.read_bytes() == original
    doc = Document(result)
    assert any(p.text == "Текст учебной работы" for p in doc.paragraphs)
    body_paragraph = next(p for p in doc.paragraphs if p.text == "Текст учебной работы")
    assert body_paragraph.paragraph_format.page_break_before
    # Assignment forms deliberately put the plan on a second page. Preserve
    # those breaks without introducing an extra break paragraph on composition.
    template = Document(TEMPLATES_DIR / TEMPLATE_ALIASES[alias])
    assert len(doc._element.xpath('.//w:br[@w:type="page"]')) == len(
        template._element.xpath('.//w:br[@w:type="page"]')
    )
    assert len(doc.sections[0].footer._element.xpath(".//w:instrText")) == 1
    assert doc.sections[0].different_first_page_header_footer


@pytest.mark.parametrize("args", [[], ["unknown"], ["lab", "missing.docx"]])
def test_cli_input_errors_are_readable(tmp_path, args):
    run = subprocess.run(
        [sys.executable, "-B", str(PROJECT_DIR / "gost.py"), *args],
        cwd=tmp_path,
        capture_output=True,
        text=True,
    )
    assert run.returncode != 0
    assert "Traceback" not in run.stderr


def test_custom_template_margins_are_preserved(tmp_path, docx_bytes):
    source = tmp_path / "source.docx"
    source.write_bytes(docx_bytes())
    template = tmp_path / "custom.docx"
    doc = Document()
    doc.add_paragraph("Титул")
    doc.sections[0].left_margin = Cm(4)
    doc.sections[0].bottom_margin = Cm(3)
    doc.save(template)
    original_template = template.read_bytes()
    output = process_document(source, template, tmp_path / "result.docx")
    section = Document(output).sections[0]
    assert section.left_margin.twips == Cm(4).twips
    assert section.bottom_margin.twips == Cm(3).twips
    assert template.read_bytes() == original_template


@pytest.mark.parametrize("destination", ["source.docx", "title.docx"])
def test_pipeline_refuses_overwriting_inputs(tmp_path, docx_bytes, destination):
    source = tmp_path / "source.docx"
    template = tmp_path / "title.docx"
    source.write_bytes(docx_bytes())
    template.write_bytes(docx_bytes("Титул"))
    with pytest.raises(ValueError):
        process_document(source, template, tmp_path / destination)


def test_bundled_backups_cover_every_template():
    from project_paths import BACKUP_DIR

    for name in TEMPLATE_ALIASES.values():
        assert (BACKUP_DIR / name).is_file()
        assert Document(BACKUP_DIR / name) is not None
