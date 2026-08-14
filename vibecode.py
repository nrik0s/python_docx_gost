from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement, ns
from docx.shared import Pt, Cm


def _insert_page_field(run):
    """Вставляет поле PAGE в run."""
    for tag, attr in [
        ('w:fldChar', {'w:fldCharType': 'begin'}),
    ]:
        el = OxmlElement(tag)
        for k, v in attr.items():
            el.set(ns.qn(k), v)
        run._r.append(el)

    instr = OxmlElement('w:instrText')
    instr.set(ns.qn('xml:space'), 'preserve')
    instr.text = ' PAGE '
    run._r.append(instr)

    for ftype in ('separate', 'end'):
        el = OxmlElement('w:fldChar')
        el.set(ns.qn('w:fldCharType'), ftype)
        run._r.append(el)


def _clear_paragraph(paragraph):
    """Удаляет все runs из параграфа через XML."""
    p = paragraph._p
    for r in p.findall(ns.qn('w:r')):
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


def add_page_number_to_all_pages(doc, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER):
    """
    Добавляет номер страницы в нижний колонтитул на всех страницах,
    включая первую. Колонтитул прижат к самому низу листа.

    :param doc: объект Document
    :param alignment: выравнивание номера (по умолчанию CENTER)
    """
    for section in doc.sections:
        section.different_first_page_header_footer = False
        _set_footer_margin_to_edge(section)

        footer = section.footer

        # Берём первый параграф или создаём новый
        if footer.paragraphs:
            paragraph = footer.paragraphs[0]
            _clear_paragraph(paragraph)
        else:
            paragraph = footer.add_paragraph()

        paragraph.alignment = alignment

        run = paragraph.add_run()
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)

        _insert_page_field(run)
