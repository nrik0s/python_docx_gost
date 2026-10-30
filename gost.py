import re
import sys
from enum import StrEnum
from pathlib import Path

import docx.parts.numbering
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
# ГОСТ 7.32-2017, раздел 6.1.1:
# Поля: левое — 30 мм, правое — 15 мм, верхнее и нижнее — 20 мм
# Межстрочный интервал — 1.5
# Шрифт — Times New Roman, не менее 12 пт (используем 14)
# Абзацный отступ — 1.25 см
from docx.enum.text import WD_LINE_SPACING, WD_PARAGRAPH_ALIGNMENT
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, ns, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Length, Pt, RGBColor

from composing import compose_files


class Templates(StrEnum):
    LABORATORY = "ЛАБОРАТОРНАЯ.docx"
    EDUCATIONAL_AND_PRACTICAL = "УЧЕБНО-ПРАКТИЧЕСКАЯ.docx"
    INTERNSHIP_LOGBOOK = "ПРАКТИКА-ДНЕВНИК.docx"
    INTERNSHIP_ASSIGNMENT = "ПРАКТИКА-ЗАДАНИЕ.docx"
    INTERNSHIP_EVALUATION = "ПРАКТИКА-ОТЗЫВ.docx"
    INTERNSHIP_REPORT = "ПРАКТИКА-ОТЧЕТ.docx"
    INPLEMENTATION_INFORMATIONAL_SYSTEMS = "ВИС_ШАБЛОН.docx"
    


# Шаблоны, которым можно задавать поля страницы программно (left 30 мм,
# right 15 мм, top/bottom 20 мм). Для шаблонов вне этого списка поля
# берутся из самого шаблона и скриптом НЕ меняются.
SET_MARGINS_FOR_TEMPLATES = {
    "УЧЕБНО-ПРАКТИЧЕСКАЯ.docx",
    "ЛАБОРАТОРНАЯ.docx",
}


def _set_line_spacing_15(paragraph):
    """Устанавливает полуторный межстрочный интервал через paragraph.paragraph_format."""
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def _set_first_line_indent(paragraph, value_cm):
    """Устанавливает отступ красной строки через paragraph.paragraph_format."""
    paragraph.paragraph_format.first_line_indent = Cm(value_cm)


def _remove_ind_aliases(paragraph):
    """Удаляет синонимы w:start/w:end — они перекрывают w:left/w:right на уровне абзаца."""
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            for attr in ("w:start", "w:end"):
                if ind.get(qn(attr)) is not None:
                    del ind.attrib[qn(attr)]


def _set_zero_indent(paragraph):
    """Обнуляет все отступы параграфа: левый, правый и красную строку."""
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = Cm(0)
    _set_line_spacing_15(paragraph)
    _remove_ind_aliases(paragraph)


def _apply_run_font(run, bold=False):
    """Применяет базовое форматирование шрифта к run."""
    run.font.size = Pt(14)
    run.font.name = "Times New Roman"
    run.font.bold = bold
    run.font.italic = False
    run.font.underline = False


def is_image_paragraph(paragraph) -> bool:
    """Проверяет, содержит ли параграф изображение (w:drawing или w:pict)."""
    p = paragraph._p
    return (
        p.find(".//" + qn("w:drawing")) is not None
        or p.find(".//" + qn("w:pict")) is not None
    )


def is_heading(paragraph) -> bool:
    """Проверяет, является ли параграф заголовком раздела/подраздела."""
    if paragraph.style:
        name = paragraph.style.name.lower()
        return name.startswith("heading") or "заголовок" in name
    return False


# Подпись к рисунку по ГОСТ 7.32-2017 (п. 6.5.3): начинается со слова «Рисунок N»
FIGURE_CAPTION_RE = re.compile(r"^\s*рисун(?:ок|ка|ке|ку|ком|ке)\s*\d*", re.IGNORECASE)


def is_figure_caption(paragraph) -> bool:
    """Проверяет, является ли параграф подписью к рисунку («Рисунок N — ...»)."""
    return bool(FIGURE_CAPTION_RE.match(paragraph.text))


def _format_figure_caption(paragraph):
    """
    Оформляет подпись под рисунком по ГОСТ 7.32-2017 (п. 6.5.3):
    по центру, без абзацного отступа, тем же шрифтом без выделений.
    """
    for run in paragraph.runs:
        _apply_run_font(run)

    _set_zero_indent(paragraph)
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    _set_line_spacing_15(paragraph)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER


BULLET_STYLE_MARKERS = ("list bullet", "маркирован")
NUMBERED_STYLE_MARKERS = ("list number", "нумерован")


def _get_num_pr_info(paragraph):
    """Возвращает (numId, ilvl) параграфа либо None, если автонумерации нет."""
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    num_id_el = numPr.find(qn("w:numId"))
    if num_id_el is None:
        return None
    ilvl_el = numPr.find(qn("w:ilvl"))
    ilvl = int(ilvl_el.get(qn("w:val"))) if ilvl_el is not None else 0
    return num_id_el.get(qn("w:val")), ilvl


def _get_numbering_root(doc):
    """Корневой элемент numbering.xml или None, если части нет."""
    try:
        return doc.part.numbering_part.element
    except Exception:
        return None


def _resolve_num_fmt(numbering, num_id, ilvl):
    """Определяет numFmt (decimal/bullet/...) для (numId, ilvl) из numbering.xml."""
    if numbering is None:
        return None
    num = numbering.find(f'{qn("w:num")}[@{qn("w:numId")}="{num_id}"]')
    if num is None:
        return None
    abstract_ref = num.find(qn("w:abstractNumId"))
    if abstract_ref is None:
        return None
    abstract = numbering.find(
        f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{abstract_ref.get(qn("w:val"))}"]'
    )
    if abstract is None:
        return None
    lvl = abstract.find(f'{qn("w:lvl")}[@{qn("w:ilvl")}="{ilvl}"]')
    if lvl is None:
        lvl = abstract.find(qn("w:lvl"))
    if lvl is None:
        return None
    num_fmt = lvl.find(qn("w:numFmt"))
    return None if num_fmt is None else num_fmt.get(qn("w:val"))


def classify_list(doc, paragraph):
    """
    Определяет тип списка: "bullet", "numbered" или None.
    Приоритет: явный numFmt из numbering.xml, затем имя стиля;
    при numPr с неизвестным форматом считаем список маркированным.
    """
    style_name = paragraph.style.name.lower() if paragraph.style else ""
    num_info = _get_num_pr_info(paragraph)
    if num_info is None:
        if any(m in style_name for m in NUMBERED_STYLE_MARKERS):
            return "numbered"
        if any(m in style_name for m in BULLET_STYLE_MARKERS):
            return "bullet"
        return None

    num_id, ilvl = num_info
    num_fmt = _resolve_num_fmt(_get_numbering_root(doc), num_id, ilvl)
    if num_fmt == "bullet":
        return "bullet"
    if num_fmt is not None:
        return "numbered"
    if any(m in style_name for m in NUMBERED_STYLE_MARKERS):
        return "numbered"
    return "bullet"


def _remove_num_pr(paragraph):
    """Удаляет <w:numPr> из свойств параграфа."""
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        numPr = pPr.find(qn("w:numPr"))
        if numPr is not None:
            pPr.remove(numPr)


def _replace_paragraph_text(paragraph, text):
    """Заменяет содержимое параграфа одним run'ом с базовым шрифтом ГОСТ."""
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    new_run = paragraph.add_run(text)
    _apply_run_font(new_run)


def _apply_list_indent(paragraph, left_twips):
    """
    Отступы элемента списка: первая строка на 1.25 см (709 twips),
    левый отступ — left_twips (для вложенных уровней).
    """
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), str(left_twips))
    ind.set(qn("w:firstLine"), "709")
    if ind.get(qn("w:hanging")):
        del ind.attrib[qn("w:hanging")]


def _apply_code_run_font(run):
    """Применяет шрифт листинга кода к run: Courier New 10pt, чёрный."""
    run.font.name = "Courier New"
    run.font.size = Pt(10)
    run.font.bold = False
    run.font.italic = False
    run.font.underline = False
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.font.highlight_color = None

    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        shd = rPr.find(qn("w:shd"))
        if shd is not None:
            rPr.remove(shd)


def _format_code_paragraph(paragraph):
    """
    Оформляет абзац листинга программы по ГОСТ 7.32-2017 (п. 6.7.1?):
    Courier New 10pt, чёрный текст на белом фоне, однострочный интервал,
    без абзацного отступа, по левому краю.
    """
    for run in paragraph.runs:
        _apply_code_run_font(run)

    _set_zero_indent(paragraph)
    _remove_ind_aliases(paragraph)
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT


CODE_START_RE = re.compile(r"^\s*Код программы\s*:", re.IGNORECASE)
CODE_END_RE = re.compile(r"^\s*На рисунке\s+\d+", re.IGNORECASE)


def _collect_code_paragraphs(paragraphs) -> set:
    """
    Возвращает множество id абзацев, составляющих листинги программ:
    всё между строкой «Код программы:» и строкой «На рисунке N …».
    """
    code_ids = set()
    in_code = False
    for paragraph in paragraphs:
        text = paragraph.text.strip()
        if CODE_START_RE.match(text):
            in_code = True
            continue
        if in_code:
            if CODE_END_RE.match(text):
                in_code = False
                continue
            code_ids.add(id(paragraph._p))
    return code_ids
    """
    Отступы элемента списка: первая строка на 1.25 см (709 twips),
    левый отступ — left_twips (для вложенных уровней).
    """
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), str(left_twips))
    ind.set(qn("w:firstLine"), "709")
    if ind.get(qn("w:hanging")):
        del ind.attrib[qn("w:hanging")]


def convert_list_to_em_dash(paragraph):
    """
    Превращает элемент маркированного списка в параграф
    с коротким тире (–) вместо маркера.
    ГОСТ 7.32-2017, раздел 6.4.6: перед каждым элементом перечисления ставится тире.
    """
    _remove_num_pr(paragraph)
    _replace_paragraph_text(paragraph, "\u2013 " + paragraph.text)
    _apply_list_indent(paragraph, 0)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    _set_line_spacing_15(paragraph)


def convert_numbered_list(doc, paragraph, counters):
    """
    Заменяет автонумерацию литеральным префиксом «N. »,
    чтобы нумерация гарантированно имела вид 1., 2., 3.
    Счётчики ведутся по (numId, ilvl); вложенный уровень сбрасывает
    счётчики более глубоких уровней того же списка.
    """
    num_info = _get_num_pr_info(paragraph)
    num_id, ilvl = num_info if num_info is not None else (id(paragraph._p), 0)

    key = (num_id, ilvl)
    counters[key] = counters.get(key, 0) + 1
    number = counters[key]
    for deeper_key in [k for k in counters if k[0] == num_id and k[1] > ilvl]:
        del counters[deeper_key]

    text = paragraph.text
    _remove_num_pr(paragraph)
    _replace_paragraph_text(paragraph, f"{number}. {text}")
    _apply_list_indent(paragraph, 709 * ilvl)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    _set_line_spacing_15(paragraph)


def _insert_page_field(run):
    """Вставляет поле PAGE в run."""
    for tag, attr in [
        ("w:fldChar", {"w:fldCharType": "begin"}),
    ]:
        el = OxmlElement(tag)
        for k, v in attr.items():
            el.set(ns.qn(k), v)
        run._r.append(el)

    instr = OxmlElement("w:instrText")
    instr.set(ns.qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run._r.append(instr)

    for ftype in ("separate", "end"):
        el = OxmlElement("w:fldChar")
        el.set(ns.qn("w:fldCharType"), ftype)
        run._r.append(el)


def _clear_paragraph(paragraph):
    """Удаляет все runs из параграфа через XML."""
    p = paragraph._p
    for r in p.findall(ns.qn("w:r")):
        p.remove(r)


def _set_footer_margin_to_edge(section):
    """
    Прижимает колонтитул к самому низу страницы:
    footer_distance = 0, bottom_margin оставляет место под текст.
    """
    # Расстояние от края бумаги до колонтитула — минимальное
    section.footer_distance = Cm(0.5)
    # Нижнее поле страницы — стандартное 2 см, чтобы текст не налезал
    section.bottom_margin = Cm(2)


def add_page_number_to_all_pages(
    doc, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER, hide_on_first_page=True
):
    """
    Добавляет номер страницы в нижний колонтитул. Колонтитул прижат к низу листа.

    :param doc: объект Document
    :param alignment: выравнивание номера (по умолчанию CENTER)
    :param hide_on_first_page: если True, на первой странице (титульной)
        номер не печатается, но нумерация продолжается со второй страницы
    """
    for section in doc.sections:
        _set_footer_margin_to_edge(section)

        if hide_on_first_page:
            # Отдельный (пустой) колонтитул первой страницы, чтобы номер
            # не печатался на титульном листе
            section.different_first_page_header_footer = True
            first_footer = section.first_page_footer
            first_footer.is_linked_to_previous = False
            for p in first_footer.paragraphs:
                _clear_paragraph(p)
        else:
            section.different_first_page_header_footer = False

        footer = section.footer

        # Берём первый параграф или создаём новый
        if footer.paragraphs:
            paragraph = footer.paragraphs[0]
            _clear_paragraph(paragraph)
        else:
            paragraph = footer.add_paragraph()

        # Обнуляем отступы: иначе абзац колонтитула наследует w:start/w:ind
        # из стиля Normal шаблона (~1.3 см), и номер страницы «уезжает»
        fmt = paragraph.paragraph_format
        fmt.left_indent = Cm(0)
        fmt.right_indent = Cm(0)
        fmt.first_line_indent = Cm(0)
        _remove_ind_aliases(paragraph)
        paragraph.alignment = alignment

        run = paragraph.add_run()
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)

        _insert_page_field(run)


def apply_gost(filename: str, title_file: str | None = None) -> Document:
    """
    Приводит документ к требованиям ГОСТ 7.32-2017.

    Что делает:
    - Times New Roman 14pt для всего текста
    - Полуторный межстрочный интервал (раздел 6.1.1)
    - Абзацный отступ 1.25 см (раздел 6.1.1)
    - Выравнивание по ширине (раздел 6.1.1)
    - Заголовки разделов — полужирный (раздел 6.2.3)
    - Маркированные списки — через тире, нумерованные — в формате
      «1. », «2. » (раздел 6.4.6)
    - Рисунки — по центру, подпись «Рисунок N — …» под рисунком
      по центру без отступа (раздел 6.5.3)
    - Таблицы: выравнивание по левому краю (раздел 6.6.6)
    - Листинги программ: Courier New 10pt, чёрный текст, однострочный
      интервал, без отступа (раздел 6.7.1)
    - Номера страниц в центре нижней части (раздел 6.3.1)

    Поля страницы (раздел 6.1.1):
    - Левое поле: 30 мм
    - Правое поле: 15 мм
    - Верхнее поле: 20 мм
    - Нижнее поле: 20 мм

    Поля задаются программно только для шаблонов из SET_MARGINS_FOR_TEMPLATES.
    Для остальных шаблонов поля берутся из самого документа и не меняются.
    """
    doc_file = Document(filename)

    paragraphs = doc_file.paragraphs
    # Абзацы, стоящие непосредственно перед рисунком: их выравнивают
    # по левому краю без абзацного отступа (а не по ширине).
    before_image = {
        id(paragraphs[i - 1]._p)
        for i in range(1, len(paragraphs))
        if is_image_paragraph(paragraphs[i])
    }
    # Абзацы листингов программ (между «Код программы:» и «На рисунке N …»)
    code_paragraphs = _collect_code_paragraphs(paragraphs)

    number_counters = {}
    for paragraph in paragraphs:
        # Листинги программ: Courier New 10pt, однострочный интервал,
        # без отступа, по левому краю
        if id(paragraph._p) in code_paragraphs:
            _format_code_paragraph(paragraph)
            continue

        # Изображения — по центру, без отступа
        if is_image_paragraph(paragraph):
            # В этом же параграфе может лежать текст подписи к рисунку —
            # форматируем и его (шрифт/размер по ГОСТ)
            for run in paragraph.runs:
                _apply_run_font(run)
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            _set_zero_indent(paragraph)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue

        # Подпись к рисунку — по центру без отступа (6.5.3)
        if is_figure_caption(paragraph):
            _format_figure_caption(paragraph)
            continue

        # Списки: маркированные — через тире,
        # нумерованные — литеральный префикс «1. » (6.4.6)
        list_kind = classify_list(doc_file, paragraph)
        if list_kind == "bullet":
            convert_list_to_em_dash(paragraph)
            continue
        if list_kind == "numbered":
            convert_numbered_list(doc_file, paragraph, number_counters)
            continue

        # Заголовки разделов и подразделов — полужирный, с абзацного отступа (6.2.3)
        bold = is_heading(paragraph)

        for run in paragraph.runs:
            _apply_run_font(run, bold=bold)

        fmt = paragraph.paragraph_format
        # Явно обнуляем левый/правый отступ на уровне абзаца: иначе после склейки
        # с шаблоном абзацы наследуют w:start из стиля Normal шаблона (~1.3 см).
        fmt.left_indent = Cm(0)
        fmt.right_indent = Cm(0)
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        _set_line_spacing_15(paragraph)
        _remove_ind_aliases(paragraph)
        # Строка непосредственно перед рисунком — по левому краю, без отступа;
        # остальные абзацы — по ширине с абзацным отступом (6.1.1)
        if id(paragraph._p) in before_image:
            fmt.first_line_indent = Cm(0)
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        else:
            fmt.first_line_indent = Cm(1.25)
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

    # Поля страницы по ГОСТ 7.32-2017 (раздел 6.1.1):
    # левое — 30 мм, правое — 15 мм, верхнее и нижнее — 20 мм.
    # Только если шаблон есть в SET_MARGINS_FOR_TEMPLATES.
    if title_file is not None and Path(title_file).name in SET_MARGINS_FOR_TEMPLATES:
        for section in doc_file.sections:
            section.left_margin = Cm(3)
            section.right_margin = Cm(1.5)
            section.top_margin = Cm(2)
            section.bottom_margin = Cm(2)

    add_page_number_to_all_pages(doc_file)

    doc_file.save(filename)
    return doc_file


# 1. Пишем замену для сломавшегося метода
def fixed_numbering_new():
    """Исправляет NotImplementedError в python-docx на Python 3.14"""
    xml = (
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "</w:numbering>"
    )
    element = parse_xml(xml)
    # Создаем объект части вручную, минуя NotImplementedError.
    # partname обязан быть PackURI, иначе упадёт сохранение пакета
    part = docx.parts.numbering.NumberingPart(
        PackURI("/word/numbering.xml"), CT.WML_NUMBERING, element, None
    )
    return part


# 2. Подменяем метод в оригинальной библиотеке (Monkey Patch)
docx.parts.numbering.NumberingPart.new = staticmethod(fixed_numbering_new)

BASE_DIR = Path(__file__).resolve().parent / "templates"
def main(*args):
    if sys.argv[1] == "lab":
        title_file = BASE_DIR / Templates.LABORATORY 
    elif sys.argv[1] == "eap":
        title_file = BASE_DIR / Templates.EDUCATIONAL_AND_PRACTICAL 
    elif sys.argv[1] == "il":
        title_file = BASE_DIR / Templates.INTERNSHIP_LOGBOOK
    elif sys.argv[1] == "ia":
        title_file = BASE_DIR / Templates.INTERNSHIP_ASSIGNMENT
    elif sys.argv[1] == "ie":
        title_file = BASE_DIR / Templates.INTERNSHIP_EVALUATION
    elif sys.argv[1] == "ir":
        title_file = BASE_DIR / Templates.INTERNSHIP_REPORT
    elif sys.argv[1] == "iis":
        title_file = BASE_DIR / Templates.INPLEMENTATION_INFORMATIONAL_SYSTEMS
    

    source_filename = Path(sys.argv[2]).resolve()

    gost_file = apply_gost(source_filename, title_file)
    compose_files(title_file, gost_file, source_filename)


if __name__ == "__main__":
    main()
