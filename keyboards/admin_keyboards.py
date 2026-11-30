from aiogram.types import ReplyKeyboardMarkup, KeyboardButton


def get_admin_keyboard():
    keyboard = [
        [KeyboardButton(text="Додати доступ"), KeyboardButton(text="Видалити доступ")],
        [KeyboardButton(text="Список доступів")],
        [KeyboardButton(text="Головне меню")],
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True)
