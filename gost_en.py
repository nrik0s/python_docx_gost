import re

import docx.parts.numbering
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_LINE_SPACING, WD_PARAGRAPH_ALIGNMENT
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, ns, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Length, Pt


def _set_line_spacing_15(paragraph):
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def _set_first_line_indent(paragraph, value_cm):
    paragraph.paragraph_format.first_line_indent = Cm(value_cm)


def _set_zero_indent(paragraph):
    fmt = paragraph.paragraph_format
    fmt.left_indent = Cm(0)
    fmt.right_indent = Cm(0)
    fmt.first_line_indent = Cm(0)
    _set_line_spacing_15(paragraph)
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            for attr in ("w:start", "w:end"):
                if ind.get(qn(attr)) is not None:
                    del ind.attrib[qn(attr)]


def _apply_run_font(run, bold=False):
    run.font.size = Pt(14)
    run.font.name = "Times New Roman"
    run.font.bold = bold
    run.font.italic = False
    run.font.underline = False


def is_image_paragraph(paragraph) -> bool:
    p = paragraph._p
    return (
        p.find(".//" + qn("w:drawing")) is not None
        or p.find(".//" + qn("w:pict")) is not None
    )


def is_heading(paragraph) -> bool:
    if paragraph.style:
        name = paragraph.style.name.lower()
        return (
            name.startswith("heading")
            or "\u0437\u0430\u0433\u043e\u043b\u043e\u0432\u043e\u043a" in name
        )
    return False


FIGURE_CAPTION_RE = re.compile(
    r"^\u0420\u0438\u0441\u0443\u043d\u043e\u043a\s*\d*", re.IGNORECASE
)


def is_figure_caption(paragraph) -> bool:
    return bool(FIGURE_CAPTION_RE.match(paragraph.text))


def _format_figure_caption(paragraph):
    for run in paragraph.runs:
        _apply_run_font(run)

    _set_zero_indent(paragraph)
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    _set_line_spacing_15(paragraph)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER


BULLET_STYLE_MARKERS = (
    "list bullet",
    "\u043c\u0430\u0440\u043a\u0438\u0440\u043e\u0432\u0430\u043d",
)
NUMBERED_STYLE_MARKERS = (
    "list number",
    "\u043d\u0443\u043c\u0435\u0440\u043e\u0432\u0430\u043d",
)


def _get_num_pr_info(paragraph):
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
    try:
        return doc.part.numbering_part.element
    except Exception:
        return None


def _resolve_num_fmt(numbering, num_id, ilvl):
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
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        numPr = pPr.find(qn("w:numPr"))
        if numPr is not None:
            pPr.remove(numPr)


def _replace_paragraph_text(paragraph, text):
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    new_run = paragraph.add_run(text)
    _apply_run_font(new_run)


def _apply_list_indent(paragraph, left_twips):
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
    _remove_num_pr(paragraph)
    _replace_paragraph_text(paragraph, "\u2013 " + paragraph.text)
    _apply_list_indent(paragraph, 0)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    _set_line_spacing_15(paragraph)


def convert_numbered_list(doc, paragraph, counters):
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
    p = paragraph._p
    for r in p.findall(ns.qn("w:r")):
        p.remove(r)


def _set_footer_margin_to_edge(section):
    section.footer_distance = Cm(0.5)
    section.bottom_margin = Cm(2)


def add_page_number_to_all_pages(doc, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER):
    for section in doc.sections:
        section.different_first_page_header_footer = False
        _set_footer_margin_to_edge(section)

        footer = section.footer

        if footer.paragraphs:
            paragraph = footer.paragraphs[0]
            _clear_paragraph(paragraph)
        else:
            paragraph = footer.add_paragraph()

        paragraph.alignment = alignment

        run = paragraph.add_run()
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)

        _insert_page_field(run)


def apply_gost(filename: str) -> Document:
    doc_file = Document(filename)

    number_counters = {}
    for paragraph in doc_file.paragraphs:
        if is_image_paragraph(paragraph):
            for run in paragraph.runs:
                _apply_run_font(run)
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            _set_zero_indent(paragraph)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue

        if is_figure_caption(paragraph):
            _format_figure_caption(paragraph)
            continue

        list_kind = classify_list(doc_file, paragraph)
        if list_kind == "bullet":
            convert_list_to_em_dash(paragraph)
            continue
        if list_kind == "numbered":
            convert_numbered_list(doc_file, paragraph, number_counters)
            continue

        bold = is_heading(paragraph)

        for run in paragraph.runs:
            _apply_run_font(run, bold=bold)

        fmt = paragraph.paragraph_format
        fmt.first_line_indent = Cm(1.25)
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        _set_line_spacing_15(paragraph)
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    for table in doc_file.tables:
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if i == 0:
                        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    else:
                        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                    for run in paragraph.runs:
                        _apply_run_font(run)
                    paragraph.paragraph_format.first_line_indent = Cm(0)
                    _set_line_spacing_15(paragraph)

    add_page_number_to_all_pages(doc_file)

    doc_file.save(filename)
    return doc_file


def fixed_numbering_new():
    xml = (
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "</w:numbering>"
    )
    element = parse_xml(xml)
    part = docx.parts.numbering.NumberingPart(
        PackURI("/word/numbering.xml"), CT.WML_NUMBERING, element, None
    )
    return part


docx.parts.numbering.NumberingPart.new = staticmethod(fixed_numbering_new)


def main():
    from composing import compose_files

    title_file = "templates/\u041b\u0410\u0411\u041e\u0420\u0410\u0422\u041e\u0420\u041d\u0410\u042f.docx"
    source_filename = "sdfasdfas.docx"

    gost_file = apply_gost(source_filename)
    compose_files(title_file, gost_file, source_filename)


if __name__ == "__main__":
    main()
