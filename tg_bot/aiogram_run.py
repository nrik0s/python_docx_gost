import asyncio
import os
from pathlib import Path

from aiogram import Bot, Dispatcher, types
from aiogram.filters import Command, CommandStart
from dotenv import load_dotenv

# from handlers.start import Router TODO:

load_dotenv()
TG_API_TOKEN = os.getenv("TG_API_TOKEN")

bot = Bot(token=TG_API_TOKEN)
dp = Dispatcher()


"""
TODO:
1. декомпозировать хендлеры в отдельный файл
2. добавить логирование. изучить модуль logging
3. написать документацию к каждой функции
4. разместить инициализацию бота(main.py) получше
5. *посмотреть что такое планировщик задач
"""


async def main():
    await bot.delete_webhook(drop_pending_updates=True)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
