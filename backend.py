"""Local HTTP API. Start with `python -m uvicorn backend:app --reload`."""

from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import RLock
from urllib.parse import quote

from fastapi import FastAPI, HTTPException, UploadFile
from fastapi.responses import Response

from document_io import InvalidDocumentError, atomic_save, read_document
from gost import process_document
from project_paths import BACKUP_DIR, TEMPLATES_DIR

app = FastAPI(title="python-docx-gost", version="0.2.0")
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
_template_lock = RLock()


def _safe_name(name):
    if (
        not name
        or "/" in name
        or "\\" in name
        or "\x00" in name
        or Path(name).name != name
        or Path(name).suffix.lower() != ".docx"
    ):
        raise HTTPException(400, "Требуется имя файла .docx без пути.")
    return name


def _template_path(name, *, must_exist=True):
    name = _safe_name(name)
    root = TEMPLATES_DIR.resolve()
    path = root / name
    if path.resolve().parent != root or path.is_symlink():
        raise HTTPException(400, "Недопустимый путь шаблона.")
    if must_exist and not path.is_file():
        raise HTTPException(404, f"Шаблон не найден: {name}")
    return path


def _uploaded_document(upload):
    _safe_name(upload.filename)
    content = upload.file.read(MAX_UPLOAD_BYTES + 1)
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, "Максимальный размер файла — 20 МиБ.")
    try:
        return read_document(BytesIO(content))
    except InvalidDocumentError as exc:
        raise HTTPException(400, str(exc)) from exc


def _file_response(content, filename):
    return Response(
        content,
        media_type=DOCX_MEDIA_TYPE,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename, safe='')}"},
    )


@app.get("/")
def root():
    return {"message": "python-docx-gost", "docs": "/docs"}


@app.get("/templates")
def get_templates_title() -> dict[str, list[str]]:
    with _template_lock:
        return {
            "paths": sorted(
                p.name for p in TEMPLATES_DIR.glob("*.docx") if p.is_file() and not p.is_symlink()
            )
        }


@app.get("/templates/download")
def get_gost_template(templatename: str):
    with _template_lock:
        return _file_response(_template_path(templatename).read_bytes(), templatename)


@app.put("/templates/update")
def update_gost_template(templatename: str, user_file: UploadFile):
    document = _uploaded_document(user_file)
    with _template_lock:
        atomic_save(document, _template_path(templatename))
    return {"message": "Шаблон обновлён.", "filename": templatename}


@app.get("/templates/reset_templates", deprecated=True, include_in_schema=False)
@app.post("/templates/reset_templates")
def reset_templates():
    with _template_lock:
        backups = sorted(p for p in BACKUP_DIR.glob("*.docx") if p.is_file() and not p.is_symlink())
        if not backups:
            raise HTTPException(503, "Резервные шаблоны не найдены. Сброс отменён.")
        # Validate every backup before changing any current template.
        try:
            documents = [(p.name, read_document(p)) for p in backups]
        except InvalidDocumentError as exc:
            raise HTTPException(503, "Повреждён резервный шаблон. Сброс отменён.") from exc
        destinations = [(doc, _template_path(name, must_exist=False)) for name, doc in documents]
        for doc, destination in destinations:
            atomic_save(doc, destination)
        names = {name for name, _ in documents}
        # Preserve subdirectories and files unrelated to DOCX templates.
        for path in TEMPLATES_DIR.glob("*.docx"):
            if path.is_file() and not path.is_symlink() and path.name not in names:
                path.unlink()
    return {"message": "Шаблоны восстановлены.", "paths": sorted(names)}


@app.post("/templates/add", status_code=201)
def upload_file(source_file: UploadFile):
    document = _uploaded_document(source_file)
    with _template_lock:
        path = _template_path(source_file.filename, must_exist=False)
        if path.exists():
            raise HTTPException(409, "Шаблон уже существует. Используйте обновление.")
        atomic_save(document, path)
    return {"message": "Шаблон добавлен.", "filename": path.name}


@app.post("/apply_gost")
def apply_gost_backend(file: UploadFile, templatename: str):
    document = _uploaded_document(file)
    # Each request owns its input and output, including requests with equal names.
    with TemporaryDirectory(prefix="docx-gost-api-") as temporary:
        root = Path(temporary)
        source = atomic_save(document, root / "source.docx")
        with _template_lock:
            template = _template_path(templatename)
            try:
                result = process_document(source, template, root / "result.docx")
            except InvalidDocumentError as exc:
                raise HTTPException(400, str(exc)) from exc
        content = result.read_bytes()
    return _file_response(content, file.filename)


def main():
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8000)


if __name__ == "__main__":
    main()
