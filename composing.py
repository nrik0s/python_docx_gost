from docx import Document
from docxcompose.composer import Composer


def compose_files(title_file_path, source_file_path, source_filename):
    # 1. Открываем титульник как Document (это можно, он мастер-файл)
    master_doc = Document(title_file_path)

    # 2. Инициализируем Composer
    composer = Composer(master_doc)

    # 3. Передаем в append СТРОКУ (путь к файлу), а не объект Document!
    # docxcompose сама откроет этот файл внутри себя
    composer.append(source_file_path)

    # 4. Формируем имя для сохранения (заменяем .docx на _py.docx)
    output_name = f"{source_filename.replace('.docx', '')}_py.docx"

    # 5. Сохраняем результат
    composer.save(output_name)
    print(f"Файлы успешно объединены в: {output_name}")
