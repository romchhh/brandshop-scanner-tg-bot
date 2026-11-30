from aiogram import Router, F
from aiogram.types import Message
from aiogram.filters import StateFilter
from aiogram.fsm.context import FSMContext

from utils.admin_utils import check_admin
from utils.database import add_access, remove_access, get_all_access_users
from keyboards.admin_keyboards import get_admin_keyboard
from keyboards.inventory_keyboards import get_inventory_keyboard
from states.admin_states import AdminStates

router = Router()


def _parse_user_input(text: str) -> tuple[int | None, str | None]:
    """Парсить введення: ID або username (@name / name)"""
    value = text.strip()
    if not value:
        return None, None
    if value.isdigit():
        return int(value), None
    return None, value.lstrip("@")


@router.message(F.text == "Адмін панель")
async def open_admin_panel(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        return

    await state.clear()
    await message.answer(
        "Адмін панель 💻\n\n"
        "Тут можна видавати та забирати доступ до функціоналу бота.",
        reply_markup=get_admin_keyboard(),
    )


@router.message(F.text == "Головне меню")
async def back_to_main_menu(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до цього бота.")
        return

    await state.clear()
    await message.answer(
        "Оберіть тип перевірки:",
        reply_markup=get_inventory_keyboard(is_admin=True),
    )


@router.message(F.text == "Список доступів")
async def list_access_users(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        return

    await state.clear()
    users = get_all_access_users()
    if not users:
        await message.answer(
            "Список доступів порожній.\n"
            "Натисніть «Додати доступ», щоб видати доступ користувачу.",
            reply_markup=get_admin_keyboard(),
        )
        return

    lines = ["👥 <b>Користувачі з доступом:</b>\n"]
    for i, user in enumerate(users, 1):
        user_id = user.get("user_id")
        user_name = user.get("user_name")
        parts = []
        if user_name:
            parts.append(f"@{user_name}")
        if user_id:
            parts.append(f"ID: <code>{user_id}</code>")
        lines.append(f"{i}. {' | '.join(parts) if parts else '—'}")

    await message.answer(
        "\n".join(lines),
        parse_mode="HTML",
        reply_markup=get_admin_keyboard(),
    )


@router.message(F.text == "Додати доступ")
async def add_access_start(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        return

    await state.set_state(AdminStates.waiting_add_user)
    await message.answer(
        "Введіть Telegram ID користувача або username (з @ або без).\n\n"
        "Приклад:\n"
        "<code>123456789</code>\n"
        "або\n"
        "<code>@username</code>",
        parse_mode="HTML",
        reply_markup=get_admin_keyboard(),
    )


@router.message(StateFilter(AdminStates.waiting_add_user))
async def add_access_process(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        await state.clear()
        return

    text = (message.text or "").strip()
    if text in {"Адмін панель", "Головне меню", "Список доступів", "Додати доступ", "Видалити доступ"}:
        await state.clear()
        return

    user_id, user_name = _parse_user_input(text)
    if user_id is None and not user_name:
        await message.answer("Невірний формат. Введіть ID або username.")
        return

    result = add_access(user_id=user_id, user_name=user_name)
    await state.clear()

    if result == "ok":
        label = f"ID <code>{user_id}</code>" if user_id else f"@{user_name}"
        await message.answer(
            f"✅ Доступ видано: {label}",
            parse_mode="HTML",
            reply_markup=get_admin_keyboard(),
        )
    elif result == "exists":
        await message.answer(
            "Користувач уже має доступ.",
            reply_markup=get_admin_keyboard(),
        )
    else:
        await message.answer(
            "Не вдалося додати доступ. Перевірте введені дані.",
            reply_markup=get_admin_keyboard(),
        )


@router.message(F.text == "Видалити доступ")
async def remove_access_start(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        return

    await state.set_state(AdminStates.waiting_remove_user)
    await message.answer(
        "Введіть Telegram ID або username користувача, якому потрібно забрати доступ.",
        reply_markup=get_admin_keyboard(),
    )


@router.message(StateFilter(AdminStates.waiting_remove_user))
async def remove_access_process(message: Message, state: FSMContext):
    if not check_admin(message.from_user.id):
        await message.answer("Ви не маєте доступу до адмін панелі.")
        await state.clear()
        return

    text = (message.text or "").strip()
    if text in {"Адмін панель", "Головне меню", "Список доступів", "Додати доступ", "Видалити доступ"}:
        await state.clear()
        return

    user_id, user_name = _parse_user_input(text)
    if user_id is None and not user_name:
        await message.answer("Невірний формат. Введіть ID або username.")
        return

    removed = remove_access(user_id=user_id, user_name=user_name)
    await state.clear()

    if removed:
        label = f"ID <code>{user_id}</code>" if user_id else f"@{user_name}"
        await message.answer(
            f"✅ Доступ забрано: {label}",
            parse_mode="HTML",
            reply_markup=get_admin_keyboard(),
        )
    else:
        await message.answer(
            "Користувача з таким ID/username у списку доступів не знайдено.",
            reply_markup=get_admin_keyboard(),
        )
