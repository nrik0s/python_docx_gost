"""Run with `python -m tg_bot.aiogram_run` from the project directory."""

import asyncio
import logging
import os

from aiogram import Bot, Dispatcher
from dotenv import load_dotenv

from project_paths import PROJECT_DIR
from tg_bot.handlers.start import start_router


async def main():
    load_dotenv(PROJECT_DIR / ".env")
    token = os.getenv("TG_API_TOKEN")
    if not token:
        raise SystemExit("Задайте TG_API_TOKEN в .env или переменных окружения.")
    logging.basicConfig(level=logging.INFO)
    dispatcher = Dispatcher()
    dispatcher.include_router(start_router)
    async with Bot(token=token) as bot:
        await dispatcher.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
