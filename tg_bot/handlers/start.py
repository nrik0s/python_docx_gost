from pathlib import Path

from aiogram import F, Router, types
from aiogram.filters import Command, CommandStart


start_router = Router()


@start_router.message(CommandStart())
async def start_message(message: types.Message):
    await message.answer("Привет. Это проверка")
    # TODO: сделать описание того, что будет делать этот бот.


@start_router.message(Command("templates"))
async def get_templates(message: types.Message):
    template_path = Path("templates")
    templates = [x.name for x in template_path.iterdir()]
    print(*templates, sep="\n")
    # TODO: вывод всех шаблонов через \n


@start_router.message(Command("add_template"))
async def add_template():
    pass


@start_router.message(Command("reset_templates"))
async def reset_templates():
    # await
    pass


@start_router.message(Command("apply_gost"))
async def apply_tg_gost():
    pass


@start_router.message(Command("refill_balance"))
async def refill_balance():
    pass


@start_router.message(Command("help"))
async def get_help_message(message: types.Message):
    pass


@start_router.message(Command("profile"))
async def get_user_profile(message: types.Message):
    pass
