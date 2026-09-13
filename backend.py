import os
import shutil
from pathlib import Path

import aiofiles
import uvicorn
from fastapi import FastAPI, UploadFile
from fastapi.exceptions import HTTPException
from fastapi.responses import FileResponse

from composing import compose_files
from gost import apply_gost

app = FastAPI()


@app.get("/")
async def root():
    return {"message": "Welcome!"}


def validate_path(file_path: Path, templatename: str):
    """Checks if the file or directory exists."""
    if not file_path.exists():
        raise HTTPException(
            status_code=404, detail=f"Error. No templates titled {templatename}"
        )


def get_name_templates() -> list[str]:
    """Returns a list of all template filenames."""
    path = Path("templates")
    if not path.is_dir():
        raise NotADirectoryError(f"Directory {path} is not found!")
    res = [p.name for p in path.glob("*.docx")]
    if not res:
        raise FileNotFoundError("No template files!")
    return res


@app.get("/templates")
async def get_templates_title() -> dict[str, list[str]]:
    """Returns a list of all template filenames."""
    return {"paths": get_name_templates()}


@app.get("/templates/download")
async def get_gost_template(templatename: str) -> FileResponse:
    """Returns a file response with the chosen template."""
    file_path = Path("templates") / templatename
    print(file_path)

    validate_path(file_path, templatename)

    return FileResponse(
        path=str(file_path),
        filename=templatename,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.put("/templates/update")
async def update_gost_template(templatename: str, user_file: UploadFile) -> UploadFile:
    """Updates the chosen template."""
    file_path = Path("templates") / templatename
    print(file_path)

    validate_path(file_path, templatename)

    os.remove(file_path)
    user_file.filename = templatename
    async with aiofiles.open(file_path, "wb") as f:
        content = await user_file.read()
        await f.write(content)

    return UploadFile(
        user_file.file,
        filename=templatename,
    )


@app.get("/templates/reset_templates")
async def reset_templates() -> None:
    """Resets the templates to the default templates."""
    path = Path("templates")
    for file in path.iterdir():
        os.remove(file)

    template_path = Path("templates_backup")
    if not template_path.is_dir():
        raise NotADirectoryError(f"Directory {template_path} is not found!")

    for file in template_path.iterdir():
        shutil.copy(file, path / file.name)


@app.post("/templates/add")
async def upload_file(source_file: UploadFile) -> dict[str, str]:
    """Adds a new template from the user's file."""
    file_name = str(source_file.filename)
    file_path = Path("templates") / file_name

    async with aiofiles.open(file_path, "wb") as f:
        content = await source_file.read()
        await f.write(content)

    return {"message": "templated added successfully"}


@app.post("/apply_gost")
async def apply_gost_backend(file: UploadFile, templatename: str) -> FileResponse:
    """
    Applies the GOST algorithm to the chosen source file and template.
    Returns a file, which is the result of the GOST algorithm.
    """
    source_file_name = str(file.filename)
    source_path = Path("gost_files") / source_file_name
    title_path = Path("templates") / templatename

    validate_path(title_path, templatename)
    validate_path(source_path, source_file_name)

    async with aiofiles.open(source_path, "wb") as f:
        content = await file.read()
        await f.write(content)

    gost_file = apply_gost(source_file_name, templatename)

    compose_files(title_path, gost_file, source_file_name)

    return FileResponse(
        path=str(source_path),
        filename=source_file_name,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


def main():
    uvicorn.run("backend:app", host="127.0.0.1", port=8000, reload=True)


if __name__ == "__main__":
    main()
