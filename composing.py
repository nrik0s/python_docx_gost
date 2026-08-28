from pathlib import Path

from docx import Document
from docxcompose.composer import Composer


def compose_files(title_file_path, source_file_path, source_filename):
    from backend import validate_path

    master_doc = Document(title_file_path)

    composer = Composer(master_doc)

    composer.append(source_file_path)

    output_name = source_filename

    output_path = Path("gost_files") / output_name
    output_path.parent.mkdir(parents=True, exist_ok=True)

    composer.save(output_path)
    print(f"Файлы успешно объединены в: gost_files/{output_name}")
