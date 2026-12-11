from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from urllib.parse import unquote

import pytest
from docx import Document
from fastapi.testclient import TestClient

import backend


def upload(content, filename="input.docx"):
    return {"file": (filename, content, backend.DOCX_MEDIA_TYPE)}


def test_list_download_and_missing_template(api):
    client, _, _ = api
    assert client.get("/templates").json() == {"paths": ["title.docx"]}
    response = client.get("/templates/download", params={"templatename": "title.docx"})
    assert response.status_code == 200
    assert Document(BytesIO(response.content)).paragraphs[0].text == "Титульный лист"
    assert (
        client.get("/templates/download", params={"templatename": "missing.docx"}).status_code
        == 404
    )
    assert client.get("/openapi.json").status_code == 200


def test_new_upload_can_be_formatted_and_downloaded(api, docx_bytes, monkeypatch, tmp_path):
    client, templates, _ = api
    monkeypatch.chdir(tmp_path)
    original = (templates / "title.docx").read_bytes()
    response = client.post(
        "/apply_gost",
        params={"templatename": "title.docx"},
        files=upload(docx_bytes("Тест API"), "Учебная работа.docx"),
    )
    assert response.status_code == 200
    assert "Учебная работа.docx" in unquote(response.headers["content-disposition"])
    assert response.headers["content-type"] == backend.DOCX_MEDIA_TYPE
    result = Document(BytesIO(response.content))
    assert [p.text for p in result.paragraphs if p.text] == ["Титульный лист", "Тест API"]
    assert (templates / "title.docx").read_bytes() == original
    assert not (tmp_path / "gost_files").exists()


@pytest.mark.parametrize(
    "name", ["../outside.docx", "/tmp/outside.docx", "..\\outside.docx", "bad.txt"]
)
def test_rejects_unsafe_template_names(api, docx_bytes, name):
    client, _, _ = api
    assert client.get("/templates/download", params={"templatename": name}).status_code == 400
    response = client.post("/templates/add", files={"source_file": (name, docx_bytes())})
    # Some multipart clients strip Windows paths. The download endpoint above
    # exercises the original parameter without client-side normalization.
    assert response.status_code in {201, 400}
    if response.status_code == 201:
        assert name == "..\\outside.docx"


def test_symlink_cannot_escape_template_directory(api, tmp_path):
    client, templates, _ = api
    target = tmp_path / "private.docx"
    target.write_bytes(b"secret")
    (templates / "link.docx").symlink_to(target)
    response = client.get("/templates/download", params={"templatename": "link.docx"})
    assert response.status_code == 400
    assert "link.docx" not in client.get("/templates").json()["paths"]


def test_add_update_conflicts_and_validation_preserve_old_template(api, docx_bytes):
    client, templates, _ = api
    data = docx_bytes("Новый титул")
    response = client.post("/templates/add", files={"source_file": ("new.docx", data)})
    assert response.status_code == 201
    assert (
        client.post("/templates/add", files={"source_file": ("new.docx", data)}).status_code == 409
    )
    original = (templates / "new.docx").read_bytes()
    response = client.put(
        "/templates/update",
        params={"templatename": "new.docx"},
        files={"user_file": ("upload.docx", b"broken")},
    )
    assert response.status_code == 400
    assert (templates / "new.docx").read_bytes() == original
    response = client.put(
        "/templates/update",
        params={"templatename": "new.docx"},
        files={"user_file": ("upload.docx", docx_bytes("Обновлён"))},
    )
    assert response.status_code == 200
    assert Document(templates / "new.docx").paragraphs[0].text == "Обновлён"


def test_invalid_and_oversize_uploads(api, docx_bytes, monkeypatch):
    client, _, _ = api
    params = {"templatename": "title.docx"}
    assert client.post("/apply_gost", params=params, files=upload(b"broken")).status_code == 400
    assert (
        client.post("/apply_gost", params=params, files=upload(docx_bytes(), "bad.pdf")).status_code
        == 400
    )
    assert (
        client.post(
            "/apply_gost", params={"templatename": "absent.docx"}, files=upload(docx_bytes())
        ).status_code
        == 404
    )
    monkeypatch.setattr(backend, "MAX_UPLOAD_BYTES", 10)
    assert client.post("/apply_gost", params=params, files=upload(b"a" * 11)).status_code == 413


def test_reset_restores_backups_and_preserves_directories(api, docx_bytes):
    client, templates, _ = api
    nested = templates / "gost_files"
    nested.mkdir()
    (nested / "keep.docx").write_bytes(docx_bytes("Не удалять"))
    (templates / "notes.txt").write_text("keep")
    (templates / "custom.docx").write_bytes(docx_bytes())
    response = client.post("/templates/reset_templates")
    assert response.status_code == 200
    assert not (templates / "custom.docx").exists()
    assert (nested / "keep.docx").is_file()
    assert (templates / "notes.txt").read_text() == "keep"
    assert Document(templates / "title.docx").paragraphs[0].text == "Резервный титульный лист"


@pytest.mark.parametrize("broken", [False, True])
def test_reset_aborts_before_changes_if_backup_missing_or_invalid(api, broken):
    client, templates, backups = api
    original = (templates / "title.docx").read_bytes()
    if broken:
        (backups / "broken.docx").write_bytes(b"invalid")
    else:
        (backups / "title.docx").unlink()
    assert client.post("/templates/reset_templates").status_code == 503
    assert (templates / "title.docx").read_bytes() == original


def test_simultaneous_requests_with_equal_names_keep_their_content(api, docx_bytes):
    def convert(text):
        with TestClient(backend.app) as client:
            response = client.post(
                "/apply_gost",
                params={"templatename": "title.docx"},
                files=upload(docx_bytes(text), "same.docx"),
            )
            assert response.status_code == 200
            return [p.text for p in Document(BytesIO(response.content)).paragraphs if p.text][-1]

    expected = ["Документ A", "Документ B", "Документ C"]
    with ThreadPoolExecutor(max_workers=3) as executor:
        assert list(executor.map(convert, expected)) == expected
