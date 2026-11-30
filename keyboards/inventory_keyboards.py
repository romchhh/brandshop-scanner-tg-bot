from aiogram.types import ReplyKeyboardMarkup, KeyboardButton


def get_inventory_keyboard(is_admin: bool = False):
    keyboard = [
        [KeyboardButton(text="Перевірка всієї категорії")],
        [KeyboardButton(text="Перевірка вітрини")],
        [KeyboardButton(text="Перевірка по артах з файлу")],
        [KeyboardButton(text="Перевірка одного арту")],
    ]
    if is_admin:
        keyboard.append([KeyboardButton(text="Адмін панель")])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)
