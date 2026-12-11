"""Verify the new forms are reusable and available through every interface."""

import re
import shutil
from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document

from gost import TEMPLATE_ALIASES
from project_paths import BACKUP_DIR, TEMPLATES_DIR

PRACTICE_TEMPLATES = {
    alias: filename
    for alias, filename in TEMPLATE_ALIASES.items()
    if alias.startswith(("up-", "pp-"))
}


@pytest.mark.parametrize("alias, filename", PRACTICE_TEMPLATES.items())
def test_practice_forms_have_correct_type_and_clean_content(alias, filename):
    path = TEMPLATES_DIR / filename
    assert path.read_bytes() == (BACKUP_DIR / filename).read_bytes()
    document = Document(path)
    text = " ".join(document.element.xpath(".//w:t/text()"))
    practice = "учебн" if alias.startswith("up-") else "производственн"
    assert practice in text.lower()
    assert "[ФИО обучающегося]" in text
    assert "[Группа]" in text
    assert not re.search(r"\b\d{2}\.\d{2}\.\d{4}\b", text)
    if alias.endswith("-report"):
        assert "СОДЕРЖАНИЕ" not in text
        assert "ВВЕДЕНИЕ" not in text
        assert len(document.tables) == 3
    elif alias.endswith("-review"):
        assert "[СОДЕРЖАНИЕ ОТЗЫВА]" in text
        assert "Приобретённые навыки" not in text
    elif alias.endswith("-assignment"):
        assert "ПЛАН-ГРАФИК" in text
        assert "[Тема / виды работ]" in text
    elif alias.endswith("-logbook"):
        assert document.tables[-1].rows[0].cells[0].text == "Дата"
        assert all(
            not cell.text.strip() or "при необходимости" in cell.text
            for row in document.tables[-1].rows[1:]
            for cell in row.cells
        )
    # Inspect all XML parts, including metadata and orphaned report content.
    with ZipFile(path) as archive:
        xml = " ".join(
            archive.read(name).decode("utf-8")
            for name in archive.namelist()
            if name.endswith(".xml")
        )
        assert not any(
            word in xml for word in ["Кривоногов", "Васюков", "09с34", "09С34", "Рефакторинг кода"]
        )
        assert not any(name.startswith("word/media/") for name in archive.namelist())
    assert not document.core_properties.author
    assert not document.core_properties.last_modified_by


@pytest.mark.parametrize("alias, filename", PRACTICE_TEMPLATES.items())
def test_api_lists_downloads_and_applies_practice_forms(api, docx_bytes, alias, filename):
    client, templates, _ = api
    shutil.copyfile(TEMPLATES_DIR / filename, templates / filename)
    assert filename in client.get("/templates").json()["paths"]
    response = client.get("/templates/download", params={"templatename": filename})
    assert response.status_code == 200
    assert response.content == (templates / filename).read_bytes()
    response = client.post(
        "/apply_gost",
        params={"templatename": filename},
        files={"file": ("source.docx", docx_bytes("PRACTICE_BODY"))},
    )
    assert response.status_code == 200
    result = Document(BytesIO(response.content))
    assert any(p.text == "PRACTICE_BODY" for p in result.paragraphs)
    text = " ".join(result.element.xpath(".//w:t/text()"))
    assert ("учебн" if alias.startswith("up-") else "производственн") in text.lower()


def test_reset_restores_all_practice_forms(api):
    client, templates, backups = api
    for filename in PRACTICE_TEMPLATES.values():
        shutil.copyfile(BACKUP_DIR / filename, backups / filename)
        (templates / filename).write_bytes(b"corrupted")
    response = client.post("/templates/reset_templates")
    assert response.status_code == 200
    for filename in PRACTICE_TEMPLATES.values():
        assert filename in response.json()["paths"]
        result = Document(templates / filename)
        assert "[ФИО обучающегося]" in " ".join(result.element.xpath(".//w:t/text()"))
