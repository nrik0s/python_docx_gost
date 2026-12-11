"""Telegram commands and DOCX conversion using the same pipeline as the CLI."""

import asyncio
import logging
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from aiogram import F, Router, types
from aiogram.filters import Command, CommandStart

from document_io import InvalidDocumentError
from gost import TEMPLATE_ALIASES, process_document
from project_paths import TEMPLATES_DIR

start_router = Router()
logger = logging.getLogger(__name__)
MAX_FILE_SIZE = 20 * 1024 * 1024


@start_router.message(CommandStart())
@start_router.message(Command("help"))
async def start_message(message: types.Message):
    await message.answer(
        "Пришлите файл .docx. В подписи укажите код шаблона из /templates. "
        "По умолчанию используется lab. Бот вернёт оформленный документ."
    )


@start_router.message(Command("templates"))
async def get_templates(message: types.Message):
    await message.answer("\n".join(f"{alias} — {name}" for alias, name in TEMPLATE_ALIASES.items()))


@start_router.message(F.document)
async def format_document(message: types.Message):
    attachment = message.document
    name = attachment.file_name or ""
    if Path(name).suffix.lower() != ".docx" or "/" in name or "\\" in name:
        await message.answer("Пришлите документ в формате .docx.")
        return
    if attachment.file_size and attachment.file_size > MAX_FILE_SIZE:
        await message.answer("Максимальный размер файла — 20 МиБ.")
        return
    alias = (message.caption or "lab").strip().lower()
    if alias not in TEMPLATE_ALIASES:
        await message.answer("Неизвестный шаблон. Список кодов: /templates.")
        return
    buffer = BytesIO()
    try:
        await message.bot.download(attachment, destination=buffer)
        if buffer.getbuffer().nbytes > MAX_FILE_SIZE:
            await message.answer("Максимальный размер файла — 20 МиБ.")
            return
        with TemporaryDirectory(prefix="docx-gost-bot-") as temporary:
            root = Path(temporary)
            source = root / "source.docx"
            source.write_bytes(buffer.getvalue())
            result = await asyncio.to_thread(
                process_document,
                source,
                TEMPLATES_DIR / TEMPLATE_ALIASES[alias],
                root / "result.docx",
            )
            content = result.read_bytes()
        await message.answer_document(types.BufferedInputFile(content, filename=name))
    except (InvalidDocumentError, ValueError):
        await message.answer("Не удалось прочитать DOCX. Проверьте файл и повторите отправку.")
    except OSError:
        logger.exception("Document conversion failed")
        await message.answer(
            "Не удалось обработать документ. Проверьте наличие шаблона на сервере."
        )
