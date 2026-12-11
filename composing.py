"""Compose a title template and an already formatted document."""

from pathlib import Path

from docx.document import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from docxcompose.composer import Composer

from document_io import atomic_save, read_document
from project_paths import OUTPUT_DIR


def compose_files(title_file_path, source_document, source_filename, *, output_path=None):
    """Return the output Path. Source files and title templates remain unchanged."""
    from gost import SET_MARGINS_FOR_TEMPLATES, add_page_number_to_all_pages

    master = read_document(title_file_path)
    source = (
        source_document if isinstance(source_document, Document) else read_document(source_document)
    )
    output = (
        Path(output_path) if output_path is not None else OUTPUT_DIR / Path(source_filename).name
    )
    if output.resolve() in {Path(title_file_path).resolve(), Path(source_filename).resolve()}:
        raise ValueError("Выходной файл должен отличаться от исходного файла и шаблона.")
    # The template controls page layout after docxcompose merges sections.
    if Path(title_file_path).name in SET_MARGINS_FOR_TEMPLATES:
        for section in master.sections:
            section.left_margin = Cm(3)
            section.right_margin = Cm(1.5)
            section.top_margin = Cm(2)
            section.bottom_margin = Cm(2)
    # A separate break paragraph can overflow a full title page, creating an
    # empty page. Attach the break to the first source block instead.
    first = next(
        (node for node in source.element.body if node.tag in {qn("w:p"), qn("w:tbl")}), None
    )
    if first is not None and first.tag == qn("w:p"):
        paragraph = Paragraph(first, source._body)
    else:
        paragraph = source.add_paragraph()
        source.element.body.remove(paragraph._p)
        source.element.body.insert(0, paragraph._p)
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = Pt(1)
        paragraph.paragraph_format.keep_with_next = True
        paragraph.add_run().font.size = Pt(1)
    paragraph.paragraph_format.page_break_before = True
    composer = Composer(master)
    composer.append(source)
    # docxcompose uses the master's headers/footers. Apply pagination last.
    add_page_number_to_all_pages(composer.doc)
    return atomic_save(composer.doc, output)
