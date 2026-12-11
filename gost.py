import argparse
import re
from enum import StrEnum
from pathlib import Path

from docx.document import Document
from docx.enum.table import WD_TABLE_ALIGNMENT

# ГОСТ 7.32-2017, раздел 6.1.1:
# Поля: левое — 30 мм, правое — 15 мм, верхнее и нижнее — 20 мм
# Межстрочный интервал — 1.5
# Шрифт — Times New Roman, не менее 12 пт (используем 14)
# Абзацный отступ — 1.25 см
from docx.enum.text import WD_LINE_SPACING, WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement, ns
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.run import Run

from document_io import InvalidDocumentError, atomic_save, read_document
from project_paths import OUTPUT_DIR, TEMPLATES_DIR


class Templates(StrEnum):
    LABORATORY = "ЛАБОРАТОРНАЯ.docx"
    EDUCATIONAL_AND_PRACTICAL = "УЧЕБНО-ПРАКТИЧЕСКАЯ.docx"
    INTERNSHIP_LOGBOOK = "ПРАКТИКА_ДНЕВНИК.docx"
    INTERNSHIP_ASSIGNMENT = "ПРАКТИКА_ЗАДАНИЕ.docx"
    INTERNSHIP_EVALUATION = "ПРАКТИКА_ОТЗЫВ.docx"
    INTERNSHIP_REPORT = "ПРАКТИКА_ОТЧЕТ.docx"
    IMPLEMENTATION_INFORMATION_SYSTEMS = "ВИС_ШАБЛОН.docx"
    EDUCATIONAL_PRACTICE_REPORT = "УЧЕБНАЯ_ПРАКТИКА_ОТЧЕТ.docx"
    EDUCATIONAL_PRACTICE_REVIEW = "УЧЕБНАЯ_ПРАКТИКА_ОТЗЫВ.docx"
    EDUCATIONAL_PRACTICE_ASSIGNMENT = "УЧЕБНАЯ_ПРАКТИКА_ЗАДАНИЕ.docx"
    EDUCATIONAL_PRACTICE_LOGBOOK = "УЧЕБНАЯ_ПРАКТИКА_ДНЕВНИК.docx"
    INDUSTRIAL_PRACTICE_REPORT = "ПРОИЗВОДСТВЕННАЯ_ПРАКТИКА_ОТЧЕТ.docx"
    INDUSTRIAL_PRACTICE_REVIEW = "ПРОИЗВОДСТВЕННАЯ_ПРАКТИКА_ОТЗЫВ.docx"
    INDUSTRIAL_PRACTICE_ASSIGNMENT = "ПРОИЗВОДСТВЕННАЯ_ПРАКТИКА_ЗАДАНИЕ.docx"
    INDUSTRIAL_PRACTICE_LOGBOOK = "ПРОИЗВОДСТВЕННАЯ_ПРАКТИКА_ДНЕВНИК.docx"


BASE_DIR = TEMPLATES_DIR
TEMPLATE_ALIASES = {
    "lab": Templates.LABORATORY,
    "eap": Templates.EDUCATIONAL_AND_PRACTICAL,
    "il": Templates.INTERNSHIP_LOGBOOK,
    "ia": Templates.INTERNSHIP_ASSIGNMENT,
    "ie": Templates.INTERNSHIP_EVALUATION,
    "ir": Templates.INTERNSHIP_REPORT,
    "iis": Templates.IMPLEMENTATION_INFORMATION_SYSTEMS,
    "up-report": Templates.EDUCATIONAL_PRACTICE_REPORT,
    "up-review": Templates.EDUCATIONAL_PRACTICE_REVIEW,
    "up-assignment": Templates.EDUCATIONAL_PRACTICE_ASSIGNMENT,
    "up-logbook": Templates.EDUCATIONAL_PRACTICE_LOGBOOK,
    "pp-report": Templates.INDUSTRIAL_PRACTICE_REPORT,
    "pp-review": Templates.INDUSTRIAL_PRACTICE_REVIEW,
    "pp-assignment": Templates.INDUSTRIAL_PRACTICE_ASSIGNMENT,
    "pp-logbook": Templates.INDUSTRIAL_PRACTICE_LOGBOOK,
}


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


def _paragraph_runs(paragraph):
    """Include runs inside hyperlinks when applying fonts."""
    return (Run(element, paragraph) for element in paragraph._p.xpath("./w:r | ./w:hyperlink/w:r"))


def _apply_run_font(run, bold=False):
    """Применяет базовое форматирование шрифта к run."""
    run.font.size = Pt(14)
    run.font.name = "Times New Roman"
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.font.highlight_color = None
    run.font.bold = bold
    run.font.italic = False
    run.font.underline = False


def is_image_paragraph(paragraph) -> bool:
    """Проверяет, содержит ли параграф изображение (w:drawing или w:pict)."""
    p = paragraph._p
    return p.find(".//" + qn("w:drawing")) is not None or p.find(".//" + qn("w:pict")) is not None


def is_heading(paragraph) -> bool:
    """Проверяет, является ли параграф заголовком раздела/подраздела."""
    if paragraph.style:
        name = paragraph.style.name.lower()
        return name.startswith("heading") or "заголовок" in name
    return False


# Подпись к рисунку по ГОСТ 7.32-2017 (п. 6.5.3): начинается со слова «Рисунок N»
FIGURE_CAPTION_RE = re.compile(r"^\s*Рисунок\s+\d+(?:[.]\d+)*(?=\s|[—–-]|$)", re.IGNORECASE)


def is_figure_caption(paragraph) -> bool:
    """Проверяет, является ли параграф подписью к рисунку («Рисунок N — ...»)."""
    return bool(FIGURE_CAPTION_RE.match(paragraph.text))


def _format_figure_caption(paragraph):
    """
    Оформляет подпись под рисунком по ГОСТ 7.32-2017 (п. 6.5.3):
    по центру, без абзацного отступа, тем же шрифтом без выделений.
    """
    for run in _paragraph_runs(paragraph):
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
    """Resolve numbering from direct formatting or the paragraph's style chain."""
    properties = [paragraph._p.pPr]
    style = paragraph.style
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        properties.append(style.element.pPr)
        style = style.base_style
    num_id = None
    level = None
    for ppr in properties:
        num_pr = ppr.find(qn("w:numPr")) if ppr is not None else None
        if num_pr is None:
            continue
        num = num_pr.find(qn("w:numId"))
        ilvl = num_pr.find(qn("w:ilvl"))
        if num_id is None and num is not None:
            num_id = num.get(qn("w:val"))
        if level is None and ilvl is not None:
            level = int(ilvl.get(qn("w:val")))
    return (num_id, level or 0) if num_id is not None else None


def _get_numbering_root(doc):
    """Корневой элемент numbering.xml или None, если части нет."""
    try:
        return doc.part.numbering_part.element
    except (KeyError, NotImplementedError):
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
    if num_id == "0":
        return None
    if num_fmt == "bullet":
        return "bullet"
    if num_fmt is not None:
        return "numbered"
    if any(m in style_name for m in NUMBERED_STYLE_MARKERS):
        return "numbered"
    return "bullet"


def _remove_num_pr(paragraph):
    """Disable both direct and inherited Word numbering after adding a prefix."""
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    num_pr.get_or_add_numId().val = 0


def _prepend_list_marker(paragraph, prefix):
    # Preserve hyperlinks, drawings, bookmarks and field codes in existing runs.
    for run in _paragraph_runs(paragraph):
        _apply_run_font(run)
    marker = paragraph.add_run(prefix)
    _apply_run_font(marker)
    paragraph._p.remove(marker._r)
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, marker._r)


def _numbering_start(doc, num_id, ilvl):
    numbering = _get_numbering_root(doc)
    if numbering is None:
        return 1
    num = numbering.find(f'{qn("w:num")}[@{qn("w:numId")}="{num_id}"]')
    if num is None:
        return 1
    override = num.find(f'{qn("w:lvlOverride")}[@{qn("w:ilvl")}="{ilvl}"]')
    if override is not None:
        start = override.find(qn("w:startOverride"))
        if start is None:
            start = override.find(f"{qn('w:lvl')}/{qn('w:start')}")
        if start is not None:
            return int(start.get(qn("w:val")))
    ref = num.find(qn("w:abstractNumId"))
    if ref is not None:
        abstract = numbering.find(
            f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{ref.get(qn("w:val"))}"]'
        )
        if abstract is not None:
            start = abstract.find(f'{qn("w:lvl")}[@{qn("w:ilvl")}="{ilvl}"]/{qn("w:start")}')
            if start is not None:
                return int(start.get(qn("w:val")))
    return 1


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
    _remove_ind_aliases(paragraph)
    paragraph.paragraph_format.right_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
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
    Оформляет абзац листинга программы по ГОСТ 7.32-2017 (настройки проекта):
    Courier New 10pt, чёрный текст на белом фоне, однострочный интервал,
    без абзацного отступа, по левому краю.
    """
    for run in _paragraph_runs(paragraph):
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
    Возвращает множество XML-элементов абзацев листингов программ:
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
            if (
                CODE_END_RE.match(text)
                or is_heading(paragraph)
                or is_image_paragraph(paragraph)
                or is_figure_caption(paragraph)
            ):
                in_code = False
                continue
            code_ids.add(paragraph._p)
    return code_ids


def convert_list_to_em_dash(paragraph):
    """
    Превращает элемент маркированного списка в параграф
    с коротким тире (–) вместо маркера.
    ГОСТ 7.32-2017, раздел 6.4.6: перед каждым элементом перечисления ставится тире.
    """
    info = _get_num_pr_info(paragraph)
    level = info[1] if info is not None else 0
    _remove_num_pr(paragraph)
    _prepend_list_marker(paragraph, "\u2013 ")
    _apply_list_indent(paragraph, 709 * level)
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
    num_id, ilvl = num_info if num_info is not None else ("style:" + paragraph.style.style_id, 0)

    key = (num_id, ilvl)
    counters[key] = counters.get(key, _numbering_start(doc, num_id, ilvl) - 1) + 1
    number = counters[key]
    for deeper_key in [k for k in counters if k[0] == num_id and k[1] > ilvl]:
        del counters[deeper_key]

    _remove_num_pr(paragraph)
    _prepend_list_marker(paragraph, f"{number}. ")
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


def _set_footer_margin_to_edge(section):
    """
    Устанавливает расстояние от края страницы до номера: 0.5 см.
    """
    # Расстояние от края бумаги до колонтитула — минимальное
    section.footer_distance = Cm(0.5)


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
    doc.settings.odd_and_even_pages_header_footer = False
    for index, section in enumerate(doc.sections):
        _set_footer_margin_to_edge(section)
        # Hide only the first page of the document, not every section's first page.
        section.different_first_page_header_footer = hide_on_first_page and index == 0
        if section.different_first_page_header_footer:
            first_footer = section.first_page_footer
            first_footer.is_linked_to_previous = False
            for child in list(first_footer._element):
                first_footer._element.remove(child)
            first_footer.add_paragraph()
        page_num = section._sectPr.find(qn("w:pgNumType"))
        if page_num is not None:
            page_num.attrib.pop(qn("w:start"), None)
        footer = section.footer
        footer.is_linked_to_previous = False
        # Remove existing fields, including those in tables or hyperlinks.
        for child in list(footer._element):
            footer._element.remove(child)
        paragraph = footer.add_paragraph()
        _set_zero_indent(paragraph)
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.alignment = alignment
        run = paragraph.add_run()
        _apply_run_font(run)
        _insert_page_field(run)


def apply_gost(
    filename: str | Path,
    title_file: str | Path | None = None,
    *,
    output_path: str | Path | None = None,
) -> Document:
    """
    Форматирует DOCX в памяти, сохраняя исходный файл.

    Для записи отдельного результата передайте output_path.
    Настройки оформления основаны на ГОСТ 7.32-2017.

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
    doc_file = read_document(filename)

    paragraphs = doc_file.paragraphs
    # Абзацы, стоящие непосредственно перед рисунком: их выравнивают
    # по левому краю без абзацного отступа (а не по ширине).
    before_image = {
        paragraphs[i - 1]._p for i in range(1, len(paragraphs)) if is_image_paragraph(paragraphs[i])
    }
    # Абзацы листингов программ (между «Код программы:» и «На рисунке N …»)
    code_paragraphs = _collect_code_paragraphs(paragraphs)

    number_counters = {}
    for paragraph in paragraphs:
        # Листинги программ: Courier New 10pt, однострочный интервал,
        # без отступа, по левому краю
        if paragraph._p in code_paragraphs:
            _format_code_paragraph(paragraph)
            continue

        # Изображения — по центру, без отступа
        if is_image_paragraph(paragraph):
            # В этом же параграфе может лежать текст подписи к рисунку —
            # форматируем и его (шрифт/размер по ГОСТ)
            for run in _paragraph_runs(paragraph):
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
        list_kind = None if is_heading(paragraph) else classify_list(doc_file, paragraph)
        if list_kind == "bullet":
            convert_list_to_em_dash(paragraph)
            continue
        if list_kind == "numbered":
            convert_numbered_list(doc_file, paragraph, number_counters)
            continue

        # Заголовки разделов и подразделов — полужирный, с абзацного отступа (6.2.3)
        bold = is_heading(paragraph)

        for run in _paragraph_runs(paragraph):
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
        if paragraph._p in before_image:
            fmt.first_line_indent = Cm(0)
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        else:
            fmt.first_line_indent = Cm(1.25)
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    # Таблицы (раздел 6.6.6):
    # - таблица выравнивается по левому краю
    # - текст ячеек — по левому краю
    # - заголовки граф — по центру (первая строка)
    def format_table(table):
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        seen_cells = set()
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                if cell._tc in seen_cells:
                    continue
                seen_cells.add(cell._tc)
                for paragraph in cell.paragraphs:
                    _set_zero_indent(paragraph)
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.alignment = (
                        WD_PARAGRAPH_ALIGNMENT.CENTER if i == 0 else WD_PARAGRAPH_ALIGNMENT.LEFT
                    )
                    for run in _paragraph_runs(paragraph):
                        _apply_run_font(run)
                for nested in cell.tables:
                    format_table(nested)

    for table in doc_file.tables:
        format_table(table)

    # Поля страницы по ГОСТ 7.32-2017 (раздел 6.1.1):
    # левое — 30 мм, правое — 15 мм, верхнее и нижнее — 20 мм.
    # Только если шаблон есть в SET_MARGINS_FOR_TEMPLATES.
    if title_file is not None and Path(title_file).name in SET_MARGINS_FOR_TEMPLATES:
        for section in doc_file.sections:
            section.left_margin = Cm(3)
            section.right_margin = Cm(1.5)
            section.top_margin = Cm(2)
            section.bottom_margin = Cm(2)

    add_page_number_to_all_pages(doc_file, hide_on_first_page=False)

    if output_path is not None:
        protected = {Path(filename).resolve()}
        if title_file is not None:
            protected.add(Path(title_file).resolve())
        if Path(output_path).resolve() in protected:
            raise ValueError("Выходной файл должен отличаться от исходного.")
        atomic_save(doc_file, output_path)
    return doc_file


def process_document(source, template, output_path=None) -> Path:
    """Format and compose without modifying the source or template."""
    from composing import compose_files

    source = Path(source).resolve()
    template = Path(template).resolve()
    output = Path(output_path).resolve() if output_path is not None else OUTPUT_DIR / source.name
    if output.suffix.lower() != ".docx":
        raise ValueError("Выходной файл должен иметь расширение .docx.")
    if output.resolve() in {source, template}:
        raise ValueError("Выходной файл должен отличаться от исходного файла и шаблона.")
    formatted = apply_gost(source, template)
    return compose_files(template, formatted, source, output_path=output)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Оформление DOCX и добавление титульного листа. Исходник сохраняется."
    )
    parser.add_argument(
        "template", choices=TEMPLATE_ALIASES, help="Код шаблона или бланка практики"
    )
    parser.add_argument("source", type=Path, help="Исходный файл .docx")
    parser.add_argument(
        "-o", "--output", type=Path, help="Путь результата (по умолчанию gost_files/<имя>)"
    )
    parser.add_argument("--templates-dir", type=Path, default=BASE_DIR, help="Каталог шаблонов")
    args = parser.parse_args(argv)
    try:
        result = process_document(
            args.source, args.templates_dir / TEMPLATE_ALIASES[args.template], args.output
        )
    except (OSError, InvalidDocumentError, ValueError) as exc:
        parser.exit(1, f"Ошибка: {exc}\n")
    print(f"Документ сохранён: {result}")
    return result


if __name__ == "__main__":
    main()
