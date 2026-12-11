import asyncio
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import AsyncMock

from docx import Document

from tg_bot.handlers.start import format_document, get_templates


def message(filename="test.docx", caption=None):
    return SimpleNamespace(
        document=SimpleNamespace(file_name=filename, file_size=100),
        caption=caption,
        bot=SimpleNamespace(download=AsyncMock()),
        answer=AsyncMock(),
        answer_document=AsyncMock(),
    )


def test_templates_are_sent_to_the_user():
    item = message()
    asyncio.run(get_templates(item))
    assert "lab" in item.answer.await_args.args[0]
    assert "iis" in item.answer.await_args.args[0]


def test_bot_validates_extension_template_and_size_without_download():
    for item in [message("bad.pdf"), message(caption="unknown"), message("../bad.docx")]:
        asyncio.run(format_document(item))
        item.bot.download.assert_not_awaited()
        item.answer.assert_awaited_once()
    item = message()
    item.document.file_size = 30 * 1024 * 1024
    asyncio.run(format_document(item))
    item.bot.download.assert_not_awaited()


def test_bot_returns_formatted_docx_without_telegram_network(docx_bytes):
    item = message()

    async def download(attachment, destination):
        destination.write(docx_bytes("Документ из Telegram"))

    item.bot.download.side_effect = download
    asyncio.run(format_document(item))
    item.answer_document.assert_awaited_once()
    attachment = item.answer_document.await_args.args[0]
    result = Document(BytesIO(attachment.data))
    assert "Документ из Telegram" in [p.text for p in result.paragraphs]
    assert attachment.filename == "test.docx"


def test_bot_handles_invalid_docx():
    item = message()

    async def download(attachment, destination):
        destination.write(b"broken")

    item.bot.download.side_effect = download
    asyncio.run(format_document(item))
    item.answer_document.assert_not_awaited()
    assert "Не удалось прочитать" in item.answer.await_args.args[0]
