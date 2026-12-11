from io import BytesIO

import pytest
from docx import Document
from fastapi.testclient import TestClient

import backend


@pytest.fixture
def docx_bytes():
    def make(text="Исходный документ"):
        doc = Document()
        doc.add_paragraph(text)
        stream = BytesIO()
        doc.save(stream)
        return stream.getvalue()

    return make


@pytest.fixture
def api(tmp_path, monkeypatch, docx_bytes):
    templates = tmp_path / "templates"
    backups = tmp_path / "templates_backup"
    templates.mkdir()
    backups.mkdir()
    (templates / "title.docx").write_bytes(docx_bytes("Титульный лист"))
    (backups / "title.docx").write_bytes(docx_bytes("Резервный титульный лист"))
    monkeypatch.setattr(backend, "TEMPLATES_DIR", templates)
    monkeypatch.setattr(backend, "BACKUP_DIR", backups)
    with TestClient(backend.app) as client:
        yield client, templates, backups
