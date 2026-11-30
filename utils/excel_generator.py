"""Генерація Excel-звітів переобліку та вітрини."""
import re
import tempfile
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from utils.sheets_utils import get_not_scanned_sizes

HEADER_ARTS = {'артикул', 'арт', 'код'}

# Палітра
COLORS = {
    'header': '1B4332',
    'matched': 'D8F3DC',       # м'який зелений
    'extra': 'B7E4C7',         # зелений надлишок
    'missing': 'F8D7DA',       # червоний недостача
    'not_found': 'F5C6CB',     # червоний не знайдено
    'not_scanned': 'FFF3CD',   # жовтий
    'not_min': '9B1B30',       # яскраве бордо (не найменший)
    'multiple_sizes': 'FF1744',  # яскраво-червоний
    'stats': 'EDF2F4',
    'white': 'FFFFFF',
}

FILLS = {k: PatternFill(start_color=v, end_color=v, fill_type='solid') for k, v in COLORS.items()}
THIN = Border(
    left=Side(style='thin', color='CED4DA'),
    right=Side(style='thin', color='CED4DA'),
    top=Side(style='thin', color='CED4DA'),
    bottom=Side(style='thin', color='CED4DA'),
)
ALIGN = Alignment(horizontal='left', vertical='center', wrap_text=True)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)


def build_art_map(inventory_data):
    art_map = {}
    for data_info in inventory_data.values():
        original_art = data_info['original_art']
        art_map[original_art] = {
            'original_art': original_art,
            'sizes': data_info.get('sizes') or {},
            'original_sizes': data_info.get('original_sizes') or {},
            'amount': data_info.get('amount', 0),
        }
    return art_map


def format_sizes_dict(sizes, original_sizes=None, amount=0):
    """Форматує {size: qty} або amount для відображення."""
    original_sizes = original_sizes or {}
    if sizes:
        parts = []
        for size, qty in sizes.items():
            if size == '':
                return f"{qty} шт"
            if not size:
                continue
            display = original_sizes.get(size, size)
            parts.append(f"{display} ({qty})" if qty and qty > 1 else str(display))
        if parts:
            return ', '.join(parts)
    if amount:
        return f"{amount} шт"
    return '—'


def calculate_statistics(results, inventory_data, art_map=None):
    if art_map is None:
        art_map = build_art_map(inventory_data)

    total_sizes = 0
    for data_info in inventory_data.values():
        sizes = data_info.get('sizes') or {}
        if sizes:
            total_sizes += sum(qty for size, qty in sizes.items() if size)
        else:
            total_sizes += data_info.get('amount', 0)

    matched_sizes = 0
    for original_art in results.get('matched', []):
        data = art_map.get(original_art)
        if not data:
            continue
        sizes = data.get('sizes') or {}
        if sizes:
            matched_sizes += sum(qty for size, qty in sizes.items() if size)
        else:
            matched_sizes += data.get('amount', 0)

    missing_sizes = 0
    for original_art, missing_list in results.get('missing_sizes', {}).items():
        for missing_item in missing_list:
            text = str(missing_item)
            match = re.search(r'Недостача (\d+)', text) or re.search(r'потрібно ще (\d+)', text)
            missing_sizes += int(match.group(1)) if match else 1

    not_scanned_sizes = 0
    for entry in results.get('not_scanned', {}).values():
        sizes = get_not_scanned_sizes(entry)
        if not sizes:
            continue
        if '' in sizes:
            not_scanned_sizes += sizes['']
        else:
            not_scanned_sizes += sum(qty for size, qty in sizes.items() if size)

    return {
        'total_sizes': total_sizes,
        'matched_sizes': matched_sizes,
        'missing_sizes': missing_sizes,
        'not_scanned_sizes': not_scanned_sizes,
        'extra_arts': len(results.get('extra_sizes') or {}),
        'not_found_arts': len(results.get('not_found') or []),
    }


def _is_header_art(art):
    return str(art or '').strip().lower() in HEADER_ARTS


def _style_header(ws, headers):
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.fill = FILLS['header']
        cell.font = Font(bold=True, color='FFFFFF', size=11)
        cell.alignment = ALIGN_CENTER
        cell.border = THIN


def _style_row(ws, row_num, cols, fill_key, white_font=False):
    fill = FILLS.get(fill_key, FILLS['white'])
    font = Font(bold=True, color='FFFFFF') if white_font else Font(color='212529')
    for col_num in range(1, cols + 1):
        cell = ws.cell(row=row_num, column=col_num)
        cell.fill = fill
        cell.font = font
        cell.alignment = ALIGN
        cell.border = THIN


def _set_widths(ws, widths):
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def _append_stats_block(ws, stats, legend_lines, cols=4):
    ws.append([])
    title_row = ws.max_row + 1
    cell = ws.cell(row=title_row, column=1, value='ПІДСУМОК')
    cell.font = Font(bold=True, size=12, color='1B4332')

    ws.append([
        f"У скані: {stats['total_sizes']}",
        f"Збіг: {stats['matched_sizes']}",
        f"Недостача: {stats['missing_sizes']}",
        f"Не відскановано: {stats['not_scanned_sizes']}",
    ])
    stats_row = ws.max_row
    for col in range(1, cols + 1):
        c = ws.cell(row=stats_row, column=col)
        c.fill = FILLS['stats']
        c.font = Font(bold=True)
        c.alignment = ALIGN
        c.border = THIN

    ws.append([])
    legend_title = ws.max_row + 1
    ws.cell(row=legend_title, column=1, value='ЛЕГЕНДА').font = Font(bold=True, size=11)
    for line in legend_lines:
        ws.append([line])


def generate_inventory_excel(results, inventory_data, category_ua):
    """
    Звіт переобліку.
    Колонки: Арт | Відскановано | Статус | Деталі
    """
    wb = Workbook()
    ws = wb.active
    ws.title = 'Переоблік'

    headers = ['Арт', 'Відскановано', 'Статус', 'Деталі']
    _style_header(ws, headers)
    ws.freeze_panes = 'A2'

    art_map = build_art_map(inventory_data)
    rows = []
    added = set()

    def add_row(art, scanned, status, details, row_type):
        if _is_header_art(art) or art in added:
            return
        rows.append({
            'art': art,
            'scanned': scanned,
            'status': status,
            'details': details,
            'type': row_type,
        })
        added.add(art)

    # Порядок: проблеми спочатку
    for art, missing_list in (results.get('missing_sizes') or {}).items():
        data = art_map.get(art, {})
        details = ', '.join(missing_list) if isinstance(missing_list, list) else str(missing_list)
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            'Недостача',
            details,
            'missing',
        )

    for art in results.get('not_found') or []:
        data = art_map.get(art, {})
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            'Не знайдено',
            'Немає в Google таблицях',
            'not_found',
        )

    for art, extra_list in (results.get('extra_sizes') or {}).items():
        data = art_map.get(art, {})
        details = ', '.join(extra_list) if isinstance(extra_list, list) else str(extra_list)
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            'Надлишок',
            details,
            'extra',
        )

    for art in results.get('matched') or []:
        data = art_map.get(art, {})
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            'OK',
            'Співпадає з таблицею',
            'matched',
        )

    for art, entry in (results.get('not_scanned') or {}).items():
        sizes = get_not_scanned_sizes(entry)
        price = entry.get('price', '') if isinstance(entry, dict) else ''
        details = f"Ціна: {price}" if price else 'Є в таблиці, немає в скані'
        add_row(
            art,
            '—',
            'Не відскановано',
            f"{format_sizes_dict(sizes)} | {details}",
            'not_scanned',
        )

    for art, data in art_map.items():
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            'OK',
            'Співпадає з таблицею',
            'matched',
        )

    for idx, row in enumerate(rows):
        ws.append([row['art'], row['scanned'], row['status'], row['details']])
        _style_row(ws, idx + 2, 4, row['type'])

    data_end = max(1, len(rows) + 1)
    ws.auto_filter.ref = f'A1:D{data_end}'
    _set_widths(ws, [18, 32, 18, 42])

    stats = calculate_statistics(results, inventory_data, art_map)
    _append_stats_block(ws, stats, [
        '🟩 OK — збіг зі сканом',
        '🟢 Надлишок — у скані більше, ніж у таблиці',
        '🟥 Недостача / не знайдено',
        '🟨 Не відскановано — є в таблиці, немає в CSV',
        f'Категорія: {category_ua}',
    ])

    path = tempfile.mktemp(suffix='.xlsx')
    wb.save(path)
    return path


def generate_showcase_excel(results, inventory_data, showcase_data, category_ua):
    """
    Звіт вітрини.
    Колонки: Арт | Відскановано | Найменший розмір | Статус
    """
    wb = Workbook()
    ws = wb.active
    ws.title = 'Вітрина'

    headers = ['Арт', 'Відскановано', 'Найменший розмір', 'Статус']
    _style_header(ws, headers)
    ws.freeze_panes = 'A2'

    art_map = build_art_map(inventory_data)
    rows = []
    added = set()

    def display_size(size, original_sizes=None):
        if not size:
            return '—'
        original_sizes = original_sizes or {}
        return original_sizes.get(size, size)

    def add_row(art, scanned, min_size, status, row_type):
        if _is_header_art(art) or art in added:
            return
        rows.append({
            'art': art,
            'scanned': scanned,
            'min_size': min_size,
            'status': status,
            'type': row_type,
        })
        added.add(art)

    # 1. Кілька розмірів — яскраво-червоний
    for art, info in (showcase_data or {}).items():
        if not info.get('multiple_sizes'):
            continue
        originals = info.get('original_sizes') or {}
        scanned = ', '.join(display_size(s, originals) for s in info.get('scanned_sizes') or []) or '—'
        min_size = display_size(info.get('min_size'), originals)
        add_row(
            art,
            scanned,
            min_size,
            f'Кілька розмірів одного товару (має бути один: {min_size})',
            'multiple_sizes',
        )

    # 2. Розмір зі скану відсутній у таблиці
    for art, info in (showcase_data or {}).items():
        if art in added or info.get('is_min') or info.get('multiple_sizes'):
            continue
        missing = info.get('missing_from_sheet') or []
        if not missing:
            continue
        originals = info.get('original_sizes') or {}
        scanned = ', '.join(display_size(s, originals) for s in info.get('scanned_sizes') or []) or '—'
        min_size = display_size(info.get('min_size'), originals)
        sheet_list = ', '.join(display_size(s, originals) for s in info.get('sheet_sizes') or []) or '—'
        bad = ', '.join(display_size(s, originals) for s in missing)
        add_row(
            art,
            scanned,
            min_size,
            f'Розмір {bad} немає в таблиці (є: {sheet_list}; найменший: {min_size})',
            'not_min',
        )

    # 3. Не найменший (розмір є в таблиці, але не мінімальний)
    for art, info in (showcase_data or {}).items():
        if art in added or info.get('is_min') or info.get('multiple_sizes'):
            continue
        originals = info.get('original_sizes') or {}
        scanned = ', '.join(display_size(s, originals) for s in info.get('scanned_sizes') or []) or '—'
        min_size = display_size(info.get('min_size'), originals)
        non_min = ', '.join(display_size(s, originals) for s in info.get('non_min_sizes') or [])
        if not non_min:
            continue
        add_row(
            art,
            scanned,
            min_size,
            f'Не найменший: {non_min} (має бути {min_size})',
            'not_min',
        )

    # 4. Недостача / не знайдено / надлишок
    for art, missing_list in (results.get('missing_sizes') or {}).items():
        data = art_map.get(art, {})
        info = (showcase_data or {}).get(art, {})
        details = ', '.join(missing_list) if isinstance(missing_list, list) else str(missing_list)
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            display_size(info.get('min_size'), info.get('original_sizes')),
            f'Недостача: {details}',
            'missing',
        )

    for art in results.get('not_found') or []:
        data = art_map.get(art, {})
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            '—',
            'Не знайдено в таблицях',
            'not_found',
        )

    for art, extra_list in (results.get('extra_sizes') or {}).items():
        data = art_map.get(art, {})
        info = (showcase_data or {}).get(art, {})
        details = ', '.join(extra_list) if isinstance(extra_list, list) else str(extra_list)
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            display_size(info.get('min_size'), info.get('original_sizes')),
            f'Надлишок: {details}',
            'extra',
        )

    # 5. Вітрина OK
    for art, info in (showcase_data or {}).items():
        if art in added or not info.get('is_min'):
            continue
        originals = info.get('original_sizes') or {}
        scanned = ', '.join(display_size(s, originals) for s in info.get('scanned_sizes') or []) or '—'
        min_size = display_size(info.get('min_size'), originals)
        add_row(art, scanned, min_size, 'OK — найменший розмір', 'matched')

    for art in results.get('matched') or []:
        data = art_map.get(art, {})
        add_row(
            art,
            format_sizes_dict(data.get('sizes'), data.get('original_sizes'), data.get('amount', 0)),
            '—',
            'OK — співпадає',
            'matched',
        )

    for art, entry in (results.get('not_scanned') or {}).items():
        sizes = get_not_scanned_sizes(entry)
        add_row(art, '—', format_sizes_dict(sizes), 'Не відскановано', 'not_scanned')

    for idx, row in enumerate(rows):
        ws.append([row['art'], row['scanned'], row['min_size'], row['status']])
        _style_row(
            ws,
            idx + 2,
            4,
            row['type'],
            white_font=(row['type'] in {'multiple_sizes', 'not_min'}),
        )

    data_end = max(1, len(rows) + 1)
    ws.auto_filter.ref = f'A1:D{data_end}'
    _set_widths(ws, [18, 28, 20, 48])

    stats = calculate_statistics(results, inventory_data, art_map)
    multiple_count = sum(1 for r in rows if r['type'] == 'multiple_sizes')
    not_min_count = sum(1 for r in rows if r['type'] == 'not_min')
    ok_count = sum(1 for r in rows if r['type'] == 'matched')

    _append_stats_block(ws, stats, [
        f'🟥 Кілька розмірів одного товару: {multiple_count}',
        f'🟥 Не найменший розмір (бордо): {not_min_count}',
        f'🟩 OK: {ok_count}',
        'На вітрині має бути один найменший розмір з таблиці.',
        'Колонка «Відскановано» — що в CSV; «Найменший розмір» — з Google таблиці.',
        f'Категорія: {category_ua}',
    ])

    path = tempfile.mktemp(suffix='.xlsx')
    wb.save(path)
    return path
