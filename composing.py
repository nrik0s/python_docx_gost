from pathlib import Path

from docx import Document
from docxcompose.composer import Composer

def compose_files(title_file_path, source_file_path, source_filename):
    from gost import BASE_DIR
    from gost import add_page_number_to_all_pages

    master_doc = Document(title_file_path)

    composer = Composer(master_doc)

    composer.append(source_file_path)

    output_name = source_filename.name

    output_path = BASE_DIR.parent / Path("gost_files") / output_name
    output_path.parent.mkdir(parents=True, exist_ok=True)

    composer.save(output_path)

    # docxcompose отбрасывает секции и колонтитулы исходника, поэтому
    # номера страниц добавляем уже после склейки в итоговый файл
    final_doc = Document(str(output_path))
    add_page_number_to_all_pages(final_doc)
    final_doc.save(str(output_path))

    print(f"Файлы успешно объединены в: {output_path}")
