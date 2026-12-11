from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT as ALIGN
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from document_io import InvalidDocumentError, atomic_save, read_document
from gost import add_page_number_to_all_pages, apply_gost, is_figure_caption


def save_source(tmp_path, doc):
    path = tmp_path / "source.docx"
    doc.save(path)
    return path


def numbered(paragraph, num_id, level=0):
    props = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    props.get_or_add_numId().val = num_id
    props.get_or_add_ilvl().val = level


def test_formatting_preserves_source_and_supports_separate_output(tmp_path):
    doc = Document()
    doc.add_heading("Заголовок", 1)
    doc.add_paragraph("Основной текст")
    source = save_source(tmp_path, doc)
    original = source.read_bytes()
    output = tmp_path / "nested" / "result.docx"
    result = apply_gost(source, output_path=output)
    assert source.read_bytes() == original
    assert result.paragraphs[0].runs[0].bold
    assert result.paragraphs[0].runs[0].font.color.rgb == RGBColor(0, 0, 0)
    paragraph = Document(output).paragraphs[1]
    assert paragraph.runs[0].font.name == "Times New Roman"
    assert paragraph.runs[0].font.size == Pt(14)
    assert paragraph.paragraph_format.first_line_indent.twips == Cm(1.25).twips
    assert paragraph.paragraph_format.line_spacing == 1.5
    assert paragraph.alignment == ALIGN.JUSTIFY
    with pytest.raises(ValueError):
        apply_gost(source, output_path=source)
    assert source.read_bytes() == original


def test_style_lists_are_sequential_and_conversion_is_idempotent(tmp_path):
    doc = Document()
    for text in ["Первый", "Второй", "Третий"]:
        doc.add_paragraph(text, "List Number")
    doc.add_paragraph("Маркер", "List Bullet")
    output = tmp_path / "formatted.docx"
    result = apply_gost(save_source(tmp_path, doc), output_path=output)
    expected = ["1. Первый", "2. Второй", "3. Третий", "– Маркер"]
    assert [p.text for p in result.paragraphs] == expected
    assert [p.text for p in apply_gost(output).paragraphs] == expected
    assert all(p._p.pPr.numPr.numId.val == 0 for p in result.paragraphs)


def test_numbering_start_nested_levels_and_independent_lists(tmp_path):
    doc = Document()
    numbering = doc.part.numbering_part.element
    num = numbering.add_num(7)  # default decimal abstract numbering
    override = num.add_lvlOverride(0)
    override.add_startOverride(5)
    other = numbering.add_num(7)
    for text, number_id, level in [
        ("A", num.numId, 0),
        ("B", num.numId, 1),
        ("C", num.numId, 1),
        ("D", num.numId, 0),
        ("E", num.numId, 1),
        ("F", other.numId, 0),
    ]:
        numbered(doc.add_paragraph(text), number_id, level)
    result = apply_gost(save_source(tmp_path, doc))
    assert [p.text for p in result.paragraphs] == ["5. A", "1. B", "2. C", "6. D", "1. E", "1. F"]
    assert result.paragraphs[1].paragraph_format.left_indent.twips == 709


def test_list_hyperlinks_survive_conversion(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Ссылка: ", "List Bullet")
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), paragraph.part.relate_to("https://example.com", RT.HYPERLINK, True))
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "Пример"
    run.append(text)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    result = apply_gost(save_source(tmp_path, doc))
    assert result.paragraphs[0].text == "– Ссылка: Пример"
    assert len(result.paragraphs[0].hyperlinks) == 1
    link_run = result.paragraphs[0].hyperlinks[0].runs[0]
    assert link_run.font.name == "Times New Roman"
    assert link_run.font.color.rgb == RGBColor(0, 0, 0)


@pytest.mark.parametrize(
    "text, expected",
    [
        ("Рисунок 1 — Пример", True),
        ("  рисунок 2.1 - Схема", True),
        ("Рисунок показывает схему", False),
        ("На рисунке 1 показан результат", False),
        ("Рисунками иллюстрируется пример", False),
        ("Рисунок 1abc", False),
    ],
)
def test_caption_detection(text, expected):
    assert is_figure_caption(Document().add_paragraph(text)) is expected


def test_code_stops_at_heading_and_formats_tables_recursively(tmp_path):
    doc = Document()
    doc.add_paragraph("Код программы:")
    doc.add_paragraph('print("hello")')
    doc.add_heading("Следующий раздел", 1)
    doc.add_paragraph("Обычный текст")
    table = doc.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "Заголовок"
    nested = table.cell(1, 0).add_table(rows=2, cols=1)
    nested.cell(1, 0).text = "Вложенная ячейка"
    result = apply_gost(save_source(tmp_path, doc))
    code = result.paragraphs[1]
    assert code.runs[0].font.name == "Courier New"
    assert code.runs[0].font.size == Pt(10)
    assert code.paragraph_format.line_spacing == 1
    assert result.paragraphs[2].runs[0].font.name == "Times New Roman"
    assert result.paragraphs[2].runs[0].bold
    assert result.tables[0].cell(0, 0).paragraphs[0].alignment == ALIGN.CENTER
    nested_text = result.tables[0].cell(1, 0).tables[0].cell(1, 0).paragraphs[0]
    assert nested_text.runs[0].font.size == Pt(14)
    assert nested_text.alignment == ALIGN.LEFT


def test_page_numbers_cover_sections_and_even_pages_without_changing_margins():
    doc = Document()
    doc.add_section(WD_SECTION_START.NEW_PAGE)
    doc.settings.odd_and_even_pages_header_footer = True
    for section in doc.sections:
        section.bottom_margin = Cm(3)
        section.footer.paragraphs[0].add_run("Старый колонтитул")
    add_page_number_to_all_pages(doc)
    add_page_number_to_all_pages(doc)
    assert not doc.settings.odd_and_even_pages_header_footer
    assert [s.different_first_page_header_footer for s in doc.sections] == [True, False]
    for section in doc.sections:
        assert section.bottom_margin.twips == Cm(3).twips
        assert len(section.footer._element.xpath(".//w:instrText")) == 1
        assert not section.footer._element.xpath(".//w:t")


def test_documents_without_numbering_part_are_supported(tmp_path):
    original = BytesIO()
    Document().save(original)
    archive = BytesIO()
    with ZipFile(original) as src, ZipFile(archive, "w", ZIP_DEFLATED) as dst:
        for entry in src.infolist():
            if entry.filename == "word/numbering.xml":
                continue
            data = src.read(entry.filename)
            if entry.filename == "word/_rels/document.xml.rels":
                from lxml import etree

                root = etree.fromstring(data)
                for child in list(root):
                    if child.get("Type") == RT.NUMBERING:
                        root.remove(child)
                data = etree.tostring(root)
            dst.writestr(entry, data)
    source = tmp_path / "no-numbering.docx"
    source.write_bytes(archive.getvalue())
    result = apply_gost(source, output_path=tmp_path / "result.docx")
    assert result.part.numbering_part.element is not None
    assert Document(tmp_path / "result.docx") is not None


def test_invalid_document_errors_are_clear(tmp_path):
    source = tmp_path / "bad.docx"
    source.write_text("not a DOCX")
    with pytest.raises(InvalidDocumentError):
        read_document(source)
    with pytest.raises(FileNotFoundError):
        read_document(tmp_path / "missing.docx")


def test_failed_save_preserves_existing_output_and_cleans_temp_files(tmp_path):
    target = tmp_path / "output.docx"
    target.write_bytes(b"original")

    class BrokenDocument:
        def save(self, stream):
            stream.write(b"partial")
            raise OSError("Disk error")

    with pytest.raises(OSError):
        atomic_save(BrokenDocument(), target)
    assert target.read_bytes() == b"original"
    assert list(tmp_path.iterdir()) == [target]


def test_images_survive_formatting_and_composition(tmp_path):
    import base64

    from gost import process_document

    image = BytesIO(
        base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII="
        )
    )
    doc = Document()
    doc.add_paragraph("Вводный текст")
    doc.add_picture(image)
    doc.add_paragraph("Рисунок 1 — Изображение")
    source = save_source(tmp_path, doc)
    template = tmp_path / "title.docx"
    title = Document()
    title.add_paragraph("Титульный лист")
    title.save(template)
    result = Document(process_document(source, template, tmp_path / "result.docx"))
    assert len(result.inline_shapes) == 1
    image_paragraph = next(p for p in result.paragraphs if p._p.xpath(".//w:drawing"))
    assert image_paragraph.alignment == ALIGN.CENTER
    assert result.paragraphs[-1].alignment == ALIGN.CENTER


def test_bullet_levels_are_preserved(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("Вложенный пункт")
    # Default abstract numbering 8 is a bullet list.
    num = doc.part.numbering_part.element.add_num(8)
    numbered(paragraph, num.numId, 2)
    result = apply_gost(save_source(tmp_path, doc))
    assert result.paragraphs[0].text == "– Вложенный пункт"
    assert result.paragraphs[0].paragraph_format.left_indent.twips == 1418
