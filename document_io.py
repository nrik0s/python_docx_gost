"""DOCX validation and atomic file writes shared by the CLI and API."""

import os
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile

from docx import Document
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.exceptions import OpcError, PackageNotFoundError
from docx.oxml import parse_xml
from docx.parts.numbering import NumberingPart
from lxml.etree import XMLSyntaxError


class InvalidDocumentError(ValueError):
    """The input is not a readable Word DOCX document."""


def read_document(source):
    """Open a path or binary stream and support documents without numbering.xml."""
    if isinstance(source, (str, Path)) and not Path(source).is_file():
        raise FileNotFoundError(f"Файл не найден: {source}")
    try:
        doc = Document(source)
        try:
            doc.part.part_related_by(RT.NUMBERING)
        except KeyError:
            # python-docx 1.2 does not implement NumberingPart.new(). Create
            # the missing part on this document only, without a global patch.
            package = doc.part.package
            part = NumberingPart(
                package.next_partname("/word/numbering%d.xml"),
                CT.WML_NUMBERING,
                parse_xml(
                    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/'
                    'wordprocessingml/2006/main"/>'
                ),
                package,
            )
            doc.part.relate_to(part, RT.NUMBERING)
        return doc
    except (
        BadZipFile,
        PackageNotFoundError,
        OpcError,
        KeyError,
        ValueError,
        XMLSyntaxError,
        EOFError,
    ) as exc:
        raise InvalidDocumentError("Не удалось прочитать DOCX. Проверьте формат файла.") from exc


def atomic_save(document, destination):
    """Replace a complete output only after serialization succeeds."""
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(dir=destination.parent, suffix=".docx", delete=False) as stream:
            temporary = Path(stream.name)
            document.save(stream)
        os.replace(temporary, destination)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return destination
