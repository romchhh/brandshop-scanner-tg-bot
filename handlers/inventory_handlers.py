import asyncio
import os
import tempfile
from aiogram import Router, F
from aiogram.types import Message, CallbackQuery, FSInputFile, BufferedInputFile, InlineKeyboardButton, InlineKeyboardMarkup
from aiogram.filters import Command, StateFilter
from aiogram.fsm.context import FSMContext
from gspread import service_account, service_account_from_dict
from config import google_credentials
from keyboards.inventory_keyboards import get_inventory_keyboard
from states.inventory_states import InventoryStates
from utils.admin_utils import check_admin, check_access
from utils.category_translations import get_category_ua
from utils.excel_generator import (
    generate_inventory_excel,
    generate_showcase_excel,
    calculate_statistics,
    build_art_map,
)
from utils.photo_utils import convert_to_google_drive_url, download_drive_photo_bytes
from utils.sheets_utils import (
    parse_csv_file,
    compare_inventory_with_sheets,
    check_showcase_min_sizes,
    get_category_by_prefix,
    get_art_sizes_from_sheets,
    get_not_scanned_sizes,
    filter_inventory_by_majority_category,
)

router = Router()

if google_credentials:
    client = service_account_from_dict(google_credentials)
else:
    credentials_path = os.getenv('CREDENTIALS_PATH', 'credentials.json')
    if os.path.exists(credentials_path):
        client = service_account(filename=credentials_path)
    else:
        raise ValueError(
            "Google credentials не знайдено! Перевірте GOOGLE_CREDENTIALS в .env або credentials.json."
        )


def _has_access(user) -> bool:
    return check_access(user.id, user.username)


def _main_keyboard(user_id: int):
    return get_inventory_keyboard(is_admin=check_admin(user_id))


def _results_keyboard(showcase: bool = False):
    excel_text = "📥 Отримати файл вітрини" if showcase else "📥 Отримати файл"
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=excel_text, callback_data="get_excel_file")],
        [InlineKeyboardButton(text="📤 Отримати все невідскановане", callback_data="get_not_scanned")],
    ])


def _format_not_scanned_message(art: str, entry: dict) -> str:
    sizes = get_not_scanned_sizes(entry)
    category = entry.get('category', '') if isinstance(entry, dict) else ''
    price = entry.get('price', '') if isinstance(entry, dict) else ''
    category_ua = get_category_ua(category) if category else '—'

    if sizes and '' in sizes and len(sizes) == 1:
        sizes_line = f"📦 Кількість: {sizes['']} шт"
    elif sizes:
        parts = [
            f"{size} ({qty})" if qty > 1 else str(size)
            for size, qty in sorted(
                ((str(s), q) for s, q in sizes.items() if s),
                key=lambda x: x[0],
            )
        ]
        sizes_line = f"📏 Розміри: {', '.join(parts) if parts else '—'}"
    else:
        sizes_line = "📏 Розміри: —"

    return (
        f"📋 Категорія: {category_ua}\n"
        f"🏷 Арт: <code>{art}</code>\n"
        f"💰 Ціна: {price or '—'}\n"
        f"{sizes_line}"
    )


async def _send_not_scanned_item(message: Message, art: str, entry: dict) -> bool:
    """Надсилає невідсканований товар: фото + підпис, або лише текст."""
    text = _format_not_scanned_message(art, entry)
    photo_raw = entry.get('photo', '') if isinstance(entry, dict) else ''
    photo_url = convert_to_google_drive_url(photo_raw)

    if photo_url:
        try:
            await message.answer_photo(photo=photo_url, caption=text, parse_mode="HTML")
            return True
        except Exception:
            # Telegram не зміг стягнути URL — качаємо самі і шлемо байтами
            loop = asyncio.get_running_loop()
            photo_bytes = await loop.run_in_executor(
                None, download_drive_photo_bytes, photo_raw or photo_url
            )
            if photo_bytes:
                try:
                    await message.answer_photo(
                        photo=BufferedInputFile(photo_bytes.getvalue(), filename="photo.jpg"),
                        caption=text,
                        parse_mode="HTML",
                    )
                    return True
                except Exception:
                    pass

    await message.answer(text, parse_mode="HTML")
    return True


async def _send_long_text(message: Message, text: str, reply_markup=None):
    max_length = 4000
    if len(text) <= max_length:
        await message.answer(text, reply_markup=reply_markup)
        return
    parts = [text[i:i + max_length] for i in range(0, len(text), max_length)]
    for i, part in enumerate(parts):
        await message.answer(part, reply_markup=reply_markup if i == len(parts) - 1 else None)


def _build_check_summary(results, inventory_data, categories_display, showcase_data=None):
    art_map = build_art_map(inventory_data)
    stats = calculate_statistics(results, inventory_data, art_map)
    parts = [
        f"📋 Категорії: {categories_display}\n",
        f"📊 Артикулів у перевірці: {len(inventory_data)}\n\n",
        "📈 СТАТИСТИКА:\n",
        f"У скані: {stats['total_sizes']}\n",
        f"Збіг: {stats['matched_sizes']}\n",
        f"Недостача: {stats['missing_sizes']}\n",
        f"Не відскановано: {stats['not_scanned_sizes']}\n",
    ]

    if showcase_data is not None:
        multiple = {a: i for a, i in showcase_data.items() if i.get('multiple_sizes')}
        missing_size = {
            a: i for a, i in showcase_data.items()
            if not i.get('is_min') and not i.get('multiple_sizes') and i.get('missing_from_sheet')
        }
        not_min = {
            a: i for a, i in showcase_data.items()
            if not i.get('is_min') and not i.get('multiple_sizes')
            and not i.get('missing_from_sheet') and i.get('non_min_sizes')
        }
        ok_min = sum(1 for i in showcase_data.values() if i.get('is_min'))
        parts.extend([
            "\n👗 ВІТРИНА:\n",
            f"OK (найменший): {ok_min}\n",
            f"Кілька розмірів: {len(multiple)}\n",
            f"Немає в таблиці: {len(missing_size)}\n",
            f"Не найменший: {len(not_min)}\n",
        ])
        if multiple:
            parts.append("\n🟥 КІЛЬКА РОЗМІРІВ:")
            for art, info in list(multiple.items())[:12]:
                scanned = ', '.join(info.get('scanned_sizes') or [])
                parts.append(f"\n{art}: {scanned}")
            if len(multiple) > 12:
                parts.append(f"\n... +{len(multiple) - 12}")
        if missing_size:
            parts.append("\n\n🟧 РОЗМІР НЕМАЄ В ТАБЛИЦІ:")
            for art, info in list(missing_size.items())[:12]:
                bad = ', '.join(info.get('missing_from_sheet') or [])
                sheet = ', '.join(info.get('sheet_sizes') or [])
                parts.append(f"\n{art}: скан {bad} → у таблиці: {sheet or '—'} (мін. {info.get('min_size')})")
            if len(missing_size) > 12:
                parts.append(f"\n... +{len(missing_size) - 12}")
        if not_min:
            parts.append("\n\n🟧 НЕ НАЙМЕНШИЙ РОЗМІР:")
            for art, info in list(not_min.items())[:12]:
                scanned = ', '.join(info.get('scanned_sizes') or [])
                parts.append(f"\n{art}: {scanned} → має бути {info.get('min_size')}")
            if len(not_min) > 12:
                parts.append(f"\n... +{len(not_min) - 12}")

    if results.get('missing_sizes'):
        parts.append("\n\n❌ НЕДОСТАЧА:")
        for art, sizes in list(results['missing_sizes'].items())[:12]:
            parts.append(f"\n{art}: {', '.join(sizes)}")
        if len(results['missing_sizes']) > 12:
            parts.append(f"\n... +{len(results['missing_sizes']) - 12}")

    if results.get('extra_sizes'):
        parts.append("\n\n✅ НАДЛИШОК:")
        for art, sizes in list(results['extra_sizes'].items())[:12]:
            parts.append(f"\n{art}: {', '.join(sizes)}")

    if results.get('not_found'):
        nf = results['not_found']
        parts.append(f"\n\n⚠️ НЕ ЗНАЙДЕНО ({len(nf)}): {', '.join(nf[:10])}")
        if len(nf) > 10:
            parts.append(f"\n... +{len(nf) - 10}")

    if results.get('matched'):
        parts.append(f"\n\n✓ СПІВПАДАЮТЬ: {len(results['matched'])}")

    return ''.join(parts), art_map, stats


async def _prepare_csv_inventory(message: Message, file_path: str):
    """Парсить CSV, фільтрує категорію-більшість. Повертає (data, categories) або (None, None)."""
    inventory_data = parse_csv_file(file_path)
    if not inventory_data:
        await message.answer("Помилка: не вдалося прочитати файл або файл порожній.")
        return None, None

    inventory_data, main_categories, ignored_arts, _ = filter_inventory_by_majority_category(
        inventory_data
    )
    if ignored_arts:
        preview = ', '.join(ignored_arts[:15])
        extra = f"\n... та ще {len(ignored_arts) - 15}" if len(ignored_arts) > 15 else ""
        await message.answer(
            f"⚠️ У файлі змішані категорії.\n"
            f"Враховано більшість, ігноровано {len(ignored_arts)} арт.:\n"
            f"{preview}{extra}"
        )

    if not inventory_data or not main_categories:
        await message.answer("Не вдалося визначити категорію або після фільтрації не лишилось товарів.")
        return None, None

    return inventory_data, main_categories


async def _run_csv_check(message: Message, state: FSMContext, *, check_mode: str, progress_text: str):
    """Спільний пайплайн: завантаження CSV → порівняння → summary → стан для Excel."""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return

    document = message.document
    if not document:
        await message.answer("Будь ласка, надішліть файл.")
        return

    file_info = await message.bot.get_file(document.file_id)
    file_path = tempfile.mktemp(suffix='.csv')

    try:
        await message.bot.download_file(file_info.file_path, file_path)
        await message.answer("Обробляю файл...")

        inventory_data, main_categories = await _prepare_csv_inventory(message, file_path)
        if not inventory_data:
            await state.clear()
            await message.answer(
                "Оберіть тип перевірки:",
                reply_markup=_main_keyboard(message.from_user.id),
            )
            return

        categories_ua = [get_category_ua(cat) for cat in main_categories]
        category = main_categories[0]
        category_ua = categories_ua[0]
        categories_display = ", ".join(categories_ua)

        await message.answer(f"{progress_text}\nКатегорії: {categories_display}")

        results = compare_inventory_with_sheets(client, inventory_data)
        showcase_data = (
            check_showcase_min_sizes(client, inventory_data)
            if check_mode == 'showcase'
            else {}
        )

        await state.update_data(
            results=results,
            inventory_data=inventory_data,
            category=category,
            category_ua=category_ua,
            categories_ua=categories_ua,
            check_mode=check_mode,
            showcase_data=showcase_data,
        )

        result_message, _, _ = _build_check_summary(
            results,
            inventory_data,
            categories_display,
            showcase_data=showcase_data if check_mode == 'showcase' else None,
        )
        if check_mode == 'showcase':
            result_message = f"👗 Перевірка вітрини\n{result_message}"

        await _send_long_text(
            message,
            result_message,
            reply_markup=_results_keyboard(showcase=(check_mode == 'showcase')),
        )
    except Exception as e:
        await message.answer(f"Помилка при обробці файлу: {str(e)}")
        await state.clear()
        await message.answer(
            "Оберіть тип перевірки:",
            reply_markup=_main_keyboard(message.from_user.id),
        )
    finally:
        if os.path.exists(file_path):
            os.remove(file_path)


@router.message(Command("start"))
async def cmd_start(message: Message):
    """Обробник команди /start"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return
    
    await message.answer(
        "Оберіть тип перевірки:",
        reply_markup=_main_keyboard(message.from_user.id)
    )


@router.message(F.text == "Перевірка по артах з файлу")
async def check_file_arts(message: Message, state: FSMContext):
    """Обробник кнопки 'Перевірка по артах з файлу'"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return
    
    await state.set_state(InventoryStates.waiting_file)
    await message.answer(
        "Будь ласка, надішліть CSV файл з переобліком.\n\n"
        "Файл повинен містити:\n"
        "- Артикул (2-й стовпець, B)\n"
        "- Розміри/інфо (4-й стовпець, D)\n"
        "- Кількість «Відскановано» (6-й стовпець F, або 5-й E)"
    )


@router.message(F.text == "Перевірка одного арту")
async def check_single_art(message: Message, state: FSMContext):
    """Обробник кнопки 'Перевірка одного арту'"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return
    
    await state.set_state(InventoryStates.waiting_single_art)
    await message.answer("Введіть артикул для перевірки:")


@router.message(F.text == "Перевірка всієї категорії")
async def check_category(message: Message, state: FSMContext):
    """Обробник кнопки 'Перевірка всієї категорії'"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return
    
    await state.set_state(InventoryStates.waiting_category)
    await message.answer(
        "Будь ласка, надішліть CSV файл з переобліком.\n\n"
        "Бот автоматично визначить категорію з артикулів у файлі та звірить всі товари з таблицями.\n\n"
        "Файл повинен містити:\n"
        "- Артикул (2-й стовпець, B)\n"
        "- Розміри/інфо (4-й стовпець, D)\n"
        "- Кількість «Відскановано» (6-й стовпець F, або 5-й E)"
    )


@router.message(F.text == "Перевірка вітрини")
async def check_showcase(message: Message, state: FSMContext):
    """Обробник кнопки 'Перевірка вітрини'"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return

    await state.set_state(InventoryStates.waiting_showcase)
    await message.answer(
        "Перевірка вітрини 👗\n\n"
        "Надішліть CSV зі скану вітрини.\n"
        "Алгоритм як у перевірці категорії, плюс перевірка:\n"
        "на вітрині має бути найменший розмір з таблиці.\n\n"
        "Якщо відсканований розмір не найменший — буде позначено в Excel.\n\n"
        "Файл повинен містити:\n"
        "- Артикул (2-й стовпець, B)\n"
        "- Розміри/інфо (4-й стовпець, D)\n"
        "- Кількість «Відскановано» (6-й стовпець F, або 5-й E)"
    )


@router.message(StateFilter(InventoryStates.waiting_file), F.document)
async def handle_document(message: Message, state: FSMContext):
    await _run_csv_check(
        message,
        state,
        check_mode='category',
        progress_text='Порівнюю з Google таблицями...',
    )


@router.message(StateFilter(InventoryStates.waiting_single_art), F.text)
async def handle_single_art(message: Message, state: FSMContext):
    """Обробник введення артикулу для перевірки"""
    if not _has_access(message.from_user):
        await message.answer("Ви не маєте доступу до цього бота.")
        return
    
    art = message.text.strip()
    
    # Визначаємо категорію
    categories = get_category_by_prefix(art)
    
    if not categories:
        await message.answer(f"Не вдалося визначити категорію для артикулу: {art}")
        await state.clear()
        await message.answer(
            "Оберіть тип перевірки:",
            reply_markup=_main_keyboard(message.from_user.id)
        )
        return
    
    await message.answer("Перевіряю артикул в таблицях...")
    
    # Отримуємо розміри з таблиць
    sheet_sizes = get_art_sizes_from_sheets(client, art, categories)
    
    # Перекладаємо категорії на українську
    category = categories[0]
    category_ua = get_category_ua(category)
    categories_ua = [get_category_ua(cat) for cat in categories]
    
    if not sheet_sizes:
        await message.answer(
            f"📋 Артикул: {art}\n"
            f"📂 Категорія: {category_ua}\n"
            f"❌ Артикул не знайдено в таблицях."
        )
    else:
        sizes_list = sorted(list(sheet_sizes))
        if sizes_list:
            sizes_str = ', '.join(sizes_list)
        else:
            sizes_str = "Без розмірів (товар без розмірів)"
        
        await message.answer(
            f"📋 Артикул: {art}\n"
            f"📂 Категорія: {category_ua}\n"
            f"📏 Розміри в таблицях: {sizes_str}"
        )
    
    await state.clear()
    
    # Повертаємо до головного меню
    await message.answer(
        "Оберіть тип перевірки:",
        reply_markup=_main_keyboard(message.from_user.id)
    )


@router.callback_query(F.data == "get_excel_file")
async def get_excel_file(callback: CallbackQuery, state: FSMContext):
    """Обробник кнопки 'Отримати файл'"""
    if not _has_access(callback.from_user):
        await callback.answer("Ви не маєте доступу до цього бота.", show_alert=True)
        return
    
    # Отримуємо дані зі стану
    state_data = await state.get_data()
    
    if not state_data or 'results' not in state_data:
        await callback.answer("Дані не знайдено. Будь ласка, виконайте перевірку спочатку.", show_alert=True)
        return
    
    results = state_data['results']
    inventory_data = state_data['inventory_data']
    check_mode = state_data.get('check_mode', 'category')
    showcase_data = state_data.get('showcase_data', {})
    # Підтримка кількох категорій: categories_ua — список, інакше fallback на одну категорію
    categories_ua = state_data.get('categories_ua')
    if not categories_ua:
        categories_ua = [state_data.get('category_ua', 'Невідома категорія')]
    if isinstance(categories_ua, str):
        categories_ua = [categories_ua]
    categories_display = ", ".join(categories_ua)
    filename_safe = "_".join(c.replace(" ", "_") for c in categories_ua)
    
    try:
        await callback.answer("Генерую файл...")
        
        if check_mode == 'showcase':
            excel_path = generate_showcase_excel(
                results, inventory_data, showcase_data, categories_display
            )
            filename = f"вітрина_{filename_safe}.xlsx"
            caption = f"👗 Результати перевірки вітрини: {categories_display}"
        else:
            excel_path = generate_inventory_excel(results, inventory_data, categories_display)
            filename = f"переоблік_{filename_safe}.xlsx"
            caption = f"📊 Результати переобліку: {categories_display}"
        
        file = FSInputFile(excel_path, filename=filename)
        await callback.message.answer_document(
            file,
            caption=caption,
            reply_markup=_results_keyboard(showcase=(check_mode == 'showcase')),
        )
        
        # Видаляємо тимчасовий файл; стан лишаємо — можна ще взяти невідскановані
        if os.path.exists(excel_path):
            os.remove(excel_path)
        
    except Exception as e:
        await callback.answer(f"Помилка при генерації файлу: {str(e)}", show_alert=True)


@router.callback_query(F.data == "get_not_scanned")
async def get_not_scanned(callback: CallbackQuery, state: FSMContext):
    """Скидає всі невідскановані товари окремими повідомленнями (з фото)."""
    if not _has_access(callback.from_user):
        await callback.answer("Ви не маєте доступу до цього бота.", show_alert=True)
        return

    state_data = await state.get_data()
    if not state_data or 'results' not in state_data:
        await callback.answer("Дані не знайдено. Спочатку виконайте перевірку.", show_alert=True)
        return

    not_scanned = state_data['results'].get('not_scanned') or {}
    if not not_scanned:
        await callback.answer("Невідсканованих товарів немає.", show_alert=True)
        return

    await callback.answer("Надсилаю невідскановані з фото...")
    await callback.message.answer(
        f"📤 Невідскановані товари: <b>{len(not_scanned)}</b>\n"
        f"Кожен товар — окремим повідомленням із фото.",
        parse_mode="HTML",
    )

    sent = 0
    for art, entry in not_scanned.items():
        if str(art).strip().lower() in {'артикул', 'арт', 'код'}:
            continue
        item = entry if isinstance(entry, dict) else {'sizes': entry}
        try:
            await _send_not_scanned_item(callback.message, art, item)
            sent += 1
            await asyncio.sleep(0.08)
        except Exception:
            await asyncio.sleep(1.2)
            try:
                await _send_not_scanned_item(callback.message, art, item)
                sent += 1
            except Exception as e:
                await callback.message.answer(f"Помилка для {art}: {e}")

    await callback.message.answer(
        f"✅ Надіслано невідсканованих: <b>{sent}</b>",
        parse_mode="HTML",
        reply_markup=_results_keyboard(
            showcase=state_data.get('check_mode') == 'showcase'
        ),
    )


@router.message(StateFilter(InventoryStates.waiting_category), F.document)
async def handle_category_file(message: Message, state: FSMContext):
    await _run_csv_check(
        message,
        state,
        check_mode='category',
        progress_text='Порівнюю з Google таблицями...',
    )


@router.message(StateFilter(InventoryStates.waiting_showcase), F.document)
async def handle_showcase_file(message: Message, state: FSMContext):
    await _run_csv_check(
        message,
        state,
        check_mode='showcase',
        progress_text='Порівнюю з таблицями + перевіряю найменший розмір на вітрині...',
    )
