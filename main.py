from docx import Document
from docx.shared import Pt, Cm, Length
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from vibecode import add_page_number_to_all_pages
from composing import compose_files


import docx.parts.numbering
from docx.opc.constants import CONTENT_TYPE as CT
from docx.oxml import parse_xml
# ГОСТ 7.32-2017, раздел 6.1.1:
# Поля: левое — 30 мм, правое — 15 мм, верхнее и нижнее — 20 мм
# Межстрочный интервал — 1.5
# Шрифт — Times New Roman, не менее 12 пт (используем 14)
# Абзацный отступ — 1.25 см


def _set_line_spacing_15(paragraph):
    """Устанавливает полуторный межстрочный интервал через paragraph.paragraph_format."""
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def _set_first_line_indent(paragraph, value_cm):
    """Устанавливает отступ красной строки через paragraph.paragraph_format."""
    paragraph.paragraph_format.first_line_indent = Cm(value_cm)


def _apply_run_font(run, bold=False):
    """Применяет базовое форматирование шрифта к run."""
    run.font.size = Pt(14)
    run.font.name = 'Times New Roman'
    run.font.bold = bold
    run.font.italic = False
    run.font.underline = False


def is_list_paragraph(paragraph) -> bool:
    """Проверяет, является ли параграф элементом списка."""
    if paragraph.style and 'list' in paragraph.style.name.lower():
        return True
    # Проверка по XML — наличие тега <w:numPr>
    return paragraph._p.find(qn('w:numPr')) is not None


def is_image_paragraph(paragraph) -> bool:
    """Проверяет, содержит ли параграф изображение (w:drawing или w:pict)."""
    p = paragraph._p
    return (
        p.find('.//' + qn('w:drawing')) is not None or
        p.find('.//' + qn('w:pict')) is not None
    )

def is_heading(paragraph) -> bool:
    """Проверяет, является ли параграф заголовком раздела/подраздела."""
    if paragraph.style:
        name = paragraph.style.name.lower()
        return name.startswith('heading') or 'заголовок' in name
    return False


def convert_list_to_em_dash(paragraph):
    """
    Превращает элемент маркированного списка в параграф
    с висячим отступом и коротким тире (–) вместо маркера.
    ГОСТ 7.32-2017, раздел 6.4.6: перед каждым элементом перечисления ставится тире.
    """
    # Убираем нумерацию/маркеры из XML
    pPr = paragraph._p.find(qn('w:pPr'))
    if pPr is not None:
        numPr = pPr.find(qn('w:numPr'))
        if numPr is not None:
            pPr.remove(numPr)

    # Сохраняем текст и очищаем runs
    full_text = paragraph.text
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)

    # Новый run: короткое тире (–, U+2013) + пробел + текст
    new_run = paragraph.add_run('\u2013 ' + full_text)
    _apply_run_font(new_run)

    # Висячий отступ через XML: left=1.25 см, hanging=1.25 см
    # Результат на линейке: верхний маркер на 1.25 см, нижний на 0
    pPr = paragraph._p.find(qn('w:pPr'))
    if pPr is None:
        pPr = OxmlElement('w:pPr')
        paragraph._p.insert(0, pPr)

    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)

    # Верхний маркер на 1.25 см (firstLine), нижний на 0 (left=0)
    ind.set(qn('w:left'), '0')
    ind.set(qn('w:firstLine'), '709')   # 1.25 см ≈ 709 твипов
    # Убираем w:hanging если он был — конфликтует с w:firstLine
    if ind.get(qn('w:hanging')):
        del ind.attrib[qn('w:hanging')]

    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    _set_line_spacing_15(paragraph)


def apply_gost(filename: str) -> Document:
    """
    Приводит документ к требованиям ГОСТ 7.32-2017.

    Что делает:
    - Times New Roman 14pt для всего текста
    - Полуторный межстрочный интервал (раздел 6.1.1)
    - Абзацный отступ 1.25 см (раздел 6.1.1)
    - Выравнивание по ширине (раздел 6.1.1)
    - Заголовки разделов — полужирный (раздел 6.2.3)
    - Маркированные списки — через тире (раздел 6.4.6)
    - Таблицы: выравнивание по левому краю (раздел 6.6.6)
    - Номера страниц в центре нижней части (раздел 6.3.1)

    Что нужно настроить вручную при печати (раздел 6.1.1):
    - Левое поле: 30 мм
    - Правое поле: 15 мм
    - Верхнее поле: 20 мм
    - Нижнее поле: 20 мм
    """
    doc_file = Document(filename)

    for paragraph in doc_file.paragraphs:
        # Изображения — по центру, без отступа
        if is_image_paragraph(paragraph):
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue

        # Списки — особая обработка
        if is_list_paragraph(paragraph):
            convert_list_to_em_dash(paragraph)
            continue

        # Заголовки разделов и подразделов — полужирный, с абзацного отступа (6.2.3)
        bold = is_heading(paragraph)

        for run in paragraph.runs:
            _apply_run_font(run, bold=bold)

        fmt = paragraph.paragraph_format
        fmt.first_line_indent = Cm(1.25)   # абзацный отступ (6.1.1)
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        _set_line_spacing_15(paragraph)
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    # Таблицы (раздел 6.6.6):
    # - таблица выравнивается по левому краю
    # - текст ячеек — по левому краю
    # - заголовки граф — по центру (первая строка)
    for table in doc_file.tables:
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    # Первая строка — заголовки граф, по центру (6.6.6)
                    if i == 0:
                        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    else:
                        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                    for run in paragraph.runs:
                        _apply_run_font(run)
                    paragraph.paragraph_format.first_line_indent = Cm(0)
                    _set_line_spacing_15(paragraph)

    add_page_number_to_all_pages(doc_file)

    doc_file.save(f'{filename}_py.docx')
    return doc_file

# 1. Пишем замену для сломавшегося метода
def fixed_numbering_new():
    """Исправляет NotImplementedError в python-docx на Python 3.14"""
    xml = (
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '</w:numbering>'
    )
    element = parse_xml(xml)
    # Создаем объект части вручную, минуя NotImplementedError
    part = docx.parts.numbering.NumberingPart(
        '/word/numbering.xml',
        CT.WML_NUMBERING,
        element,
        None
    )
    return part

# 2. Подменяем метод в оригинальной библиотеке (Monkey Patch)
docx.parts.numbering.NumberingPart.new = staticmethod(fixed_numbering_new)


def main():
    # source_file = Document("tro.docx")
    title_file = "templates/ЛАБОРАТОРНАЯ.docx"
    source_filename = "ИНЖА_Лаб1_09с34_Кривоногов-1-1-1.docx"

    gost_file = apply_gost(source_filename)
    compose_files(title_file, gost_file, source_filename)


if __name__ == '__main__':
    main()