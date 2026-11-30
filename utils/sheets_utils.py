import re
import csv
from config import data


def get_category_by_prefix(art):
    prefixes = {
        "Дж": ["jeans"],
        "Фут": ["tshirts_polo"],
        "Пл": ["shorts_swim"],
        "П": ["tshirts_polo"],
        "Кос": ["costumes_fleece", "costumes"], 
        "Ко": ["sweaters"],
        "Дш": ["shorts_jeans"],
        "Шор": ["shorts_textile"],
        "Шо": ["shorts_swim"],
        "Ку": ["jackets"],
        "Ж": ["waistcoats"],
        "Бр": ["trousers"],
        "Шт": ["sport_trousers"],
        "Ру": ["shirts"],
        "Н": ["socks"],
        "Тр": ["underwear"],
        "Об": ["shoes", "wintershoes"],
        "Ке": ["caps"],
        "Шап": ["hats"],
        "Ре": ["belts"],
        "Сум": ["bags"],
        "Клч": ["purses"],
        "Кл": ["costumes_summer"],
        "Т": ["tapki"],
        "Оч": ["glasses"],
    }

    # Приводимо артикул до верхнього регістру для порівняння
    art_upper = art.upper() if art else ""
    
    for prefix, categories in prefixes.items():
        # Приводимо префікс до верхнього регістру для порівняння
        prefix_upper = prefix.upper()
        if art_upper.startswith(prefix_upper):
            return categories 
    return None


def has_sizes(category):
    """
    Перевіряє, чи категорія має розміри.
    Без розмірів: hats, belts, bags, purses, glasses, socks (у таблиці шкарпеток
    колонка size = артикул, облік іде по кількості).
    """
    categories_without_sizes = {'hats', 'belts', 'bags', 'purses', 'glasses', 'socks'}
    return category not in categories_without_sizes


def parse_amount_from_cell(cell_value):
    """
    Витягує кількість з комірки Google таблиці.
    "2" -> 2
    "2, (,1,-склад)" -> 2+1=3
    "2, (,2,-склад)" -> 2+2=4
    Сумує всі числа в рядку.
    """
    if not cell_value or not str(cell_value).strip():
        return 0
    numbers = re.findall(r'\d+', str(cell_value).strip())
    return sum(int(n) for n in numbers) if numbers else 0



def get_size_mapping():
    """Маппінг числових розмірів одягу на буквені.
    46 НЕ мапимо — це валідний розмір взуття (EU).
    """
    return {
        '48': 'M',
        '50': 'L',
        '52': 'XL',
        '54': '2XL',
        '56': '3XL',
        '58': '4XL',
        '60': '5XL',
    }


def map_numeric_to_letter_size(size):
    """Конвертує числовий розмір в буквений за маппінгом"""
    size_mapping = get_size_mapping()
    return size_mapping.get(size, size)  # Повертаємо оригінальний розмір, якщо маппінгу немає


_LATIN_SIZES = {'XS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL', '5XL', '6XL', '7XL', '8XL'}


def _latinize_size_chars(text):
    """Замінює кириличні літери розмірів на латинські (у т.ч. змішані 2ХL)."""
    table = str.maketrans({
        'Х': 'X', 'х': 'x',
        'Л': 'L', 'л': 'l',
        'С': 'S', 'с': 's',
        'М': 'M', 'м': 'm',
    })
    return text.translate(table)


def normalize_size(size):
    """Нормалізує розмір: кирилиця→латиниця, числові→буквені, xc→XS."""
    if not size:
        return ""

    size = str(size).strip()
    bracket_match = re.search(r'\(([^)]+)\)', size)
    if bracket_match:
        normalized_bracket = normalize_size(bracket_match.group(1).strip())
        if normalized_bracket:
            return normalized_bracket

    size_mapping = get_size_mapping()
    if size in size_mapping:
        return size_mapping[size]

    # Спочатку кирилиця/змішане → латиниця, далі уніфікуємо регістр
    size_upper = _latinize_size_chars(size).upper()
    size_lower = size_upper.lower()

    if size_lower == 'm':
        return 'M'
    if size_lower == 'l':
        return 'L'
    if size_lower == 's' or (size_lower == 'c' and len(size) == 1):
        return 'S'
    if size_lower in ('xs', 'xc'):
        return 'XS'

    for n in range(8, 1, -1):
        if size_lower == f'{n}xl' or size_lower.startswith(f'{n}xl'):
            return f'{n}XL'
    if size_lower == 'xl' or size_lower.startswith('xl'):
        return 'XL'

    if size_upper in _LATIN_SIZES:
        return size_upper

    return size_upper

def split_sizes(size_string):
    sizes = re.split(r'[,\s\-]+', size_string)
    return [normalize_size(size) for size in sizes if size.strip()]


def split_allsizes(size_string):
    sizes = re.split(r'\s*,\s*', size_string)
    return [normalize_size(size) for size in sizes if size.strip()]


LETTER_SIZE_ORDER = ["XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL"]
NUMERIC_SIZE_ORDER = [
    "28", "29", "30", "31", "32", "33", "34", "35", "36", "37",
    "38", "39", "40", "41", "42", "43", "44", "45", "46",
]


def size_sort_key(size):
    """Ключ сортування розмірів від меншого до більшого"""
    if size in LETTER_SIZE_ORDER:
        return (0, LETTER_SIZE_ORDER.index(size))
    if size in NUMERIC_SIZE_ORDER:
        return (1, NUMERIC_SIZE_ORDER.index(size))
    try:
        return (2, int(size))
    except (TypeError, ValueError):
        return (3, str(size))


def get_min_size(sizes):
    """Повертає найменший розмір зі списку/множини"""
    valid = [s for s in sizes if s]
    if not valid:
        return None
    return min(valid, key=size_sort_key)


def adjust_size(original_size, filter_value):
    # Handle the '/' symbol by converting it to a positive adjustment
    if filter_value.startswith('/'):
        filter_value = '+' + filter_value[1:]

    # Check if the filter_value is a plain number
    if filter_value.isdigit():
        filter_value = '+' + filter_value

    if filter_value.startswith('-') or filter_value.startswith('+'):
        try:
            adjustment = int(filter_value)
        except ValueError:
            print(f"Invalid filter_value: {filter_value}")
            return original_size

        print(f"Adjustment: {adjustment}")

        if original_size in set(NUMERIC_SIZE_ORDER):
            size_order = NUMERIC_SIZE_ORDER
            current_index = size_order.index(original_size)
            new_index = max(0, min(current_index + adjustment, len(size_order) - 1))
            print(f"Original size: {original_size}, Current index: {current_index}, New index: {new_index}, New size: {size_order[new_index]}")
            return size_order[new_index]
        elif original_size in set(LETTER_SIZE_ORDER):
            size_order = LETTER_SIZE_ORDER
            current_index = size_order.index(original_size)
            new_index = max(0, min(current_index + adjustment, len(size_order) - 1))
            print(f"Original size: {original_size}, Current index: {current_index}, New index: {new_index}, New size: {size_order[new_index]}")
            return size_order[new_index]
        
    return original_size


def check_showcase_min_sizes(client, inventory_data):
    """
    Перевірка вітрини: на вітрині має бути найменший розмір з таблиці.
    Повертає:
    {
      original_art: {
        'scanned_sizes': [...],
        'min_size': 'S',
        'is_min': False,
        'sheet_sizes': [...]
      }
    }
    """
    showcase = {}

    arts_by_category = {}
    for normalized_art, data_info in inventory_data.items():
        original_art = data_info['original_art']
        categories = get_category_by_prefix(original_art)
        if not categories:
            continue
        for category in categories:
            if not has_sizes(category):
                continue
            arts_by_category.setdefault(category, []).append((normalized_art, data_info))

    category_sheet_data = {
        category: load_all_arts_from_category(client, category)
        for category in arts_by_category
    }

    processed = set()
    for category, arts_list in arts_by_category.items():
        sheet_arts = category_sheet_data.get(category, {})
        for normalized_art, data_info in arts_list:
            if normalized_art in processed:
                continue
            processed.add(normalized_art)

            original_art = data_info['original_art']
            scanned_sizes = [
                size for size in (data_info.get('sizes') or {}).keys() if size
            ]
            if not scanned_sizes:
                continue

            sheet_art_data = sheet_arts.get(normalized_art)
            if sheet_art_data is None:
                # Шукаємо в інших категоріях цього артикулу
                categories = get_category_by_prefix(original_art) or []
                for other_category in categories:
                    if other_category == category:
                        continue
                    other_data = category_sheet_data.get(other_category, {})
                    if normalized_art in other_data:
                        sheet_art_data = other_data[normalized_art]
                        break

            if not sheet_art_data:
                continue

            # Для вітрини беремо all_sizes (зал+склад+брак), щоб мін. розмір
            # бачив усе з комірки; fallback на sizes (переоблік).
            if isinstance(sheet_art_data, dict):
                sheet_sizes_raw = sheet_art_data.get('all_sizes') or sheet_art_data.get('sizes') or {}
            else:
                sheet_sizes_raw = sheet_art_data or {}
            sheet_sizes = []
            for size_key, qty in sheet_sizes_raw.items():
                if not size_key or not qty:
                    continue
                normalized_key = normalize_size(str(size_key).strip())
                if normalized_key:
                    sheet_sizes.append(normalized_key)

            sheet_sizes = sorted(set(sheet_sizes), key=size_sort_key)
            min_size = get_min_size(sheet_sizes)
            if not min_size:
                continue

            scanned_sorted = sorted(scanned_sizes, key=size_sort_key)
            missing_from_sheet = sorted(
                [s for s in scanned_sizes if s not in sheet_sizes],
                key=size_sort_key,
            )
            non_min = sorted(
                [s for s in scanned_sizes if s in sheet_sizes and s != min_size],
                key=size_sort_key,
            )
            multiple_sizes = len(scanned_sizes) >= 2
            # OK лише коли один розмір і він = найменший з таблиці
            is_min = (
                not multiple_sizes
                and not missing_from_sheet
                and len(scanned_sizes) == 1
                and scanned_sizes[0] == min_size
            )
            showcase[original_art] = {
                'scanned_sizes': scanned_sorted,
                'min_size': min_size,
                'is_min': is_min,
                'multiple_sizes': multiple_sizes,
                'non_min_sizes': non_min,
                'missing_from_sheet': missing_from_sheet,
                'sheet_sizes': sheet_sizes,
                'original_sizes': data_info.get('original_sizes', {}),
            }

    return showcase




def find_item_by_size_in_category(client, size, categories):
    result = []
    normalized_size = normalize_size(size)

    allsize_values = {
        "28", "29", "30", "31", "32", "33", "34", "35", "36", "38", "40", "42", "44",
        "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL",
        "39", "40", "41", "42", "43", "44", "45", "46",
        # Числові розміри (також додаємо їх буквені еквіваленти)
        "48", "50", "52", "54", "56", "58", "60"
    }

    for category in categories:
        if category not in data:
            continue

        details = data[category]
        for link in details["link"]:
            sheet_numbers = details["sheet"]

            if isinstance(sheet_numbers, list):
                for sheet_number in sheet_numbers:
                    sheet = client.open_by_url(link).get_worksheet(sheet_number)
                    all_data = sheet.get_all_values()

                    art_column = [row[details["art"] - 1] for row in all_data]
                    price_column = [row[details["price"] - 1] for row in all_data]
                    size_column = [
                        row[details["size"] - 1] if row[details["size"] - 1].strip() else "-"
                        for row in all_data
                    ]
                    photo_column = [row[details["photo"] - 1] for row in all_data]
                    amount_column = [row[details["amount"] - 1] for row in all_data]

                    for i, row_size in enumerate(size_column):
                        row_sizes = split_sizes(row_size)
                        valid_sizes = {size for size in row_sizes if size in allsize_values}

                        if size == "allsize":
                            if len(valid_sizes) >= 3:
                                result.append({
                                    'category': category,
                                    'price': price_column[i],
                                    'art': art_column[i],
                                    'size': size_column[i],
                                    'photo': photo_column[i]
                                })
                        elif size == "nosize":
                            if amount_column[i].strip():
                                result.append({
                                    'category': category,
                                    'price': price_column[i],
                                    'art': art_column[i],
                                    'size': size_column[i],
                                    'photo': photo_column[i]
                                })
                        elif normalized_size in valid_sizes:
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
            else:
                sheet = client.open_by_url(link).get_worksheet(sheet_numbers)
                all_data = sheet.get_all_values()
                art_column = [row[details["art"] - 1] for row in all_data]
                price_column = [row[details["price"] - 1] for row in all_data]
                size_column = [
                        row[details["size"] - 1] if row[details["size"] - 1].strip() else "-"
                        for row in all_data
                    ]
                photo_column = [row[details["photo"] - 1] for row in all_data]
                amount_column = [row[details["amount"] - 1] for row in all_data]

                for i, row_size in enumerate(size_column):
                    row_sizes = split_sizes(row_size)
                    valid_sizes = {size for size in row_sizes if size in allsize_values}

                    if size == "allsize":
                        if len(valid_sizes) >= 3:
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
                    elif size == "nosize":
                        if amount_column[i].strip():
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
                    elif normalized_size in valid_sizes:
                        result.append({
                            'category': category,
                            'price': price_column[i],
                            'art': art_column[i],
                            'size': size_column[i],
                            'photo': photo_column[i]
                        })
    return result



def find_item_by_size_in_category_drop(client, size, categories):
    result = []
    normalized_size = normalize_size(size)

    allsize_values = {
        "28", "29", "30", "31", "32", "33", "34", "35", "36", "38", "40", "42", "44",
        "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL",
        "39", "40", "41", "42", "43", "44", "45", "46",
        # Числові розміри (також додаємо їх буквені еквіваленти)
        "48", "50", "52", "54", "56", "58", "60"
    }

    for category in categories:
        if category not in data:
            continue

        details = data[category]
        for link in details["link"]:
            sheet_numbers = details["sheet"]

            if isinstance(sheet_numbers, list):
                for sheet_number in sheet_numbers:
                    sheet = client.open_by_url(link).get_worksheet(sheet_number)
                    all_data = sheet.get_all_values()

                    art_column = [row[details["art"] - 1] for row in all_data]
                    price_column = [
                        row[details["dropprice"] - 1] if row[details["dropprice"] - 1].strip() else "-"
                        for row in all_data
                    ]
                    size_column = [
                        row[details["size"] - 1] if row[details["size"] - 1].strip() else "-"
                        for row in all_data
                    ]
                    photo_column = [row[details["photo"] - 1] for row in all_data]
                    amount_column = [row[details["amount"] - 1] for row in all_data]

                    for i, row_size in enumerate(size_column):
                        row_sizes = split_sizes(row_size)
                        valid_sizes = {size for size in row_sizes if size in allsize_values}

                        if size == "allsize":
                            if len(valid_sizes) >= 3:
                                result.append({
                                    'category': category,
                                    'price': price_column[i],
                                    'art': art_column[i],
                                    'size': size_column[i],
                                    'photo': photo_column[i]
                                })
                        elif size == "nosize":
                            if amount_column[i].strip():
                                result.append({
                                    'category': category,
                                    'price': price_column[i],
                                    'art': art_column[i],
                                    'size': size_column[i],
                                    'photo': photo_column[i]
                                })
                        elif normalized_size in valid_sizes:
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
            else:
                sheet = client.open_by_url(link).get_worksheet(sheet_numbers)
                all_data = sheet.get_all_values()
                art_column = [row[details["art"] - 1] for row in all_data]
                price_column = [
                        row[details["dropprice"] - 1] if row[details["dropprice"] - 1].strip() else "0"
                        for row in all_data
                    ]
                size_column = [
                        row[details["size"] - 1] if row[details["size"] - 1].strip() else "-"
                        for row in all_data
                    ]
                photo_column = [row[details["photo"] - 1] for row in all_data]
                amount_column = [row[details["amount"] - 1] for row in all_data]

                for i, row_size in enumerate(size_column):
                    row_sizes = split_sizes(row_size)
                    valid_sizes = {size for size in row_sizes if size in allsize_values}

                    if size == "allsize":
                        if len(valid_sizes) >= 3:
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
                    elif size == "nosize":
                        if amount_column[i].strip():
                            result.append({
                                'category': category,
                                'price': price_column[i],
                                'art': art_column[i],
                                'size': size_column[i],
                                'photo': photo_column[i]
                            })
                    elif normalized_size in valid_sizes:
                        result.append({
                            'category': category,
                            'price': price_column[i],
                            'art': art_column[i],
                            'size': size_column[i],
                            'photo': photo_column[i]
                        })
    return result


def normalize_art(art):
    """Нормалізує артикул, видаляючи пробіли, дефіси та інші символи для порівняння"""
    if not art:
        return ""
    # Видаляємо всі пробіли, дефіси та приводимо до верхнього регістру
    normalized = re.sub(r'[\s\-]+', '', art.upper())
    return normalized


# Значення заголовків — пропускаємо при читанні з таблиць
HEADER_ART_VALUES = {'артикул', 'арт', 'код', 'назва', 'розмір', 'кількість', 'цена', 'ціна', 'фото'}


def _is_header_row(art):
    """Перевіряє, чи артикул є заголовком таблиці (пропускаємо при читанні)"""
    if not art or not str(art).strip():
        return True
    return str(art).strip().lower() in HEADER_ART_VALUES


def extract_base_art(art):
    """Витягує базовий артикул, видаляючи розмір з кінця"""
    if not art:
        return art
    
    # Видаляємо пробіли та дефіси для нормалізації
    art = art.strip()
    
    # Видаляємо тільки .число в кінці (.130, .38). НЕ -200 — це частина артикулу Ре-200
    base_art = re.sub(r'\.\d+$', '', art)
    
    return base_art.strip()


def parse_csv_file(file_path):
    """
    Парсить CSV файл з переобліком
    Повертає словник: {артикул: {розміри: set, кількість: int}}
    """
    inventory_data = {}
    
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            # Визначаємо роздільник (може бути ; або ,)
            first_line = f.readline()
            f.seek(0)
            
            delimiter = ';' if ';' in first_line else ','
            
            reader = csv.reader(f, delimiter=delimiter)
            next(reader)  # Пропускаємо заголовок
            
            for row in reader:
                if len(row) < 2:
                    continue
                
                # Артикул з другого стовпця (індекс 1)
                art = row[1].strip() if len(row) > 1 else ""
                # Розмір з четвертого стовпця (індекс 3) - "Інформація"
                size_info = row[3].strip() if len(row) > 3 else ""
                # Кількість: F (індекс 5) "Відскановано", fallback на E (індекс 4) для 5-колонкового CSV
                if len(row) > 5 and row[5].strip():
                    amount = row[5].strip()
                elif len(row) > 4 and row[4].strip():
                    amount = row[4].strip()
                else:
                    amount = "1"
                
                if not art or _is_header_row(art):
                    continue
                
                # Визначаємо категорію для перевірки, чи має товар розміри
                categories = get_category_by_prefix(art)
                category_has_sizes = True
                if categories:
                    category_has_sizes = has_sizes(categories[0])
                
                # Завжди витягуємо базовий артикул для пошуку (Ре-210.130 -> Ре-210)
                # Частина після крапки (.130) — це варіант/розмір, не використовуємо при пошуку
                base_art = extract_base_art(art)
                
                # Нормалізуємо артикул для порівняння
                normalized_art = normalize_art(base_art)
                
                if normalized_art not in inventory_data:
                    inventory_data[normalized_art] = {
                        'sizes': {},  # {нормалізований_розмір: кількість} - для порівняння
                        'original_sizes': {},  # {нормалізований_розмір: оригінальний_розмір} - для виведення
                        'amount': 0,
                        'original_art': base_art  # Зберігаємо базовий або повний артикул
                    }
                
                # Додаємо розмір з колонки "Інформація" з кількістю
                if size_info and size_info.strip() and category_has_sizes:
                    # Товар з розмірами
                    original_size = size_info.strip()  # Зберігаємо оригінальний розмір з CSV
                    normalized_size = normalize_size(size_info)
                    # Отримуємо кількість для цього розміру
                    try:
                        size_amount = int(amount) if amount else 1
                    except ValueError:
                        size_amount = 1
                    
                    # Додаємо або оновлюємо кількість для розміру
                    if normalized_size in inventory_data[normalized_art]['sizes']:
                        inventory_data[normalized_art]['sizes'][normalized_size] += size_amount
                    else:
                        inventory_data[normalized_art]['sizes'][normalized_size] = size_amount
                    
                    # Зберігаємо оригінальний розмір (якщо для цього нормалізованого розміру ще немає)
                    if normalized_size not in inventory_data[normalized_art]['original_sizes']:
                        inventory_data[normalized_art]['original_sizes'][normalized_size] = original_size
                else:
                    # Для товарів без розмірів - зберігаємо тільки загальну кількість в amount
                    # sizes залишаємо порожнім для таких товарів
                    pass
                
                # Додаємо загальну кількість
                try:
                    inventory_data[normalized_art]['amount'] += int(amount) if amount else 1
                except ValueError:
                    inventory_data[normalized_art]['amount'] += 1
                    
    except Exception as e:
        print(f"Помилка при парсингу CSV: {e}")
        return {}
    
    return inventory_data


def get_art_sizes_from_sheets(client, art, categories):
    """
    Отримує розміри артикулу з Google таблиць
    Повертає set розмірів для даного артикулу
    """
    all_sizes = set()
    normalized_art = normalize_art(art)
    
    allsize_values = {
        "28", "29", "30", "31", "32", "33", "34", "35", "36", "38", "40", "42", "44",
        "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL",
        "39", "40", "41", "42", "43", "44", "45", "46",
        # Числові розміри (також додаємо їх буквені еквіваленти)
        "48", "50", "52", "54", "56", "58", "60"
    }
    
    for category in categories:
        if category not in data:
            continue
        
        details = data[category]
        for link in details["link"]:
            sheet_numbers = details["sheet"]
            
            if isinstance(sheet_numbers, list):
                for sheet_number in sheet_numbers:
                    try:
                        sheet = client.open_by_url(link).get_worksheet(sheet_number)
                        all_data = sheet.get_all_values()
                        
                        art_column = [row[details["art"] - 1] for row in all_data]
                        size_column = [
                            row[details["size"] - 1] if len(row) > details["size"] - 1 and row[details["size"] - 1].strip() else "-"
                            for row in all_data
                        ]
                        
                        for i, row_art in enumerate(art_column):
                            if normalize_art(row_art) == normalized_art:
                                row_size = size_column[i] if i < len(size_column) else "-"
                                
                                row_sizes = split_sizes(row_size)
                                valid_sizes = {size for size in row_sizes if size in allsize_values}
                                
                                all_sizes.update(valid_sizes)
                    except Exception as e:
                        print(f"Помилка при читанні таблиці {link}, sheet {sheet_number}: {e}")
                        continue
            else:
                try:
                    sheet = client.open_by_url(link).get_worksheet(sheet_numbers)
                    all_data = sheet.get_all_values()
                    
                    art_column = [row[details["art"] - 1] for row in all_data]
                    size_column = [
                        row[details["size"] - 1] if len(row) > details["size"] - 1 and row[details["size"] - 1].strip() else "-"
                        for row in all_data
                    ]
                    
                    for i, row_art in enumerate(art_column):
                        if normalize_art(row_art) == normalized_art:
                            row_size = size_column[i] if i < len(size_column) else "-"
                            
                            row_sizes = split_sizes(row_size)
                            valid_sizes = {size for size in row_sizes if size in allsize_values}
                            
                            all_sizes.update(valid_sizes)
                except Exception as e:
                    print(f"Помилка при читанні таблиці {link}, sheet {sheet_numbers}: {e}")
                    continue
    
    return all_sizes


_ALLSIZE_VALUES = {
    "28", "29", "30", "31", "32", "33", "34", "35", "36", "37", "38",
    "39", "40", "41", "42", "43", "44", "45", "46",
    "48", "50", "52", "54", "56", "58", "60",
    "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL",
}

# Розмір як окреме слово (не префікс «склад»/«брак»)
_SIZE_FIND_RE = re.compile(
    r'(?i)(?<![A-Za-zА-Яа-я0-9])'
    r'(\d{2,3}|[2-8]\s*XL|XL|XS|[SML]|[2-8]\s*ХЛ|ХЛ|ХС|[СМЛ])'
    r'(?![A-Za-zА-Яа-я])'
)
_QTY_AFTER_RE = re.compile(r'^[^\dA-Za-zА-Яа-я]{0,8}-\s*(\d+)\b')


def _add_size_qty(sizes_dict, size, qty=1):
    if not size:
        return
    sizes_dict[size] = sizes_dict.get(size, 0) + qty


def _normalize_found_size(raw: str) -> str | None:
    cleaned = re.sub(r'\s+', '', str(raw or ''))
    if not cleaned:
        return None
    normalized = normalize_size(cleaned)
    if normalized in _ALLSIZE_VALUES:
        return normalized
    if normalized.isdigit() and 20 <= int(normalized) <= 60:
        return normalized
    return None


def _extract_size_token(token: str) -> str | None:
    """Витягує один розмір з короткого токена (сумісність / тести)."""
    if not token:
        return None
    raw = str(token).strip().strip('()')
    if not raw or raw in {'(', ')', '-'}:
        return None
    lower = raw.lower().replace(' ', '')
    if lower in {'склад', '-склад', 'брак', 'скдад'} or (
        'склад' in lower and not re.search(r'\d|[smlxl]', lower)
    ):
        return None
    match = _SIZE_FIND_RE.search(raw)
    if not match:
        return None
    return _normalize_found_size(match.group(1))


def _parse_sizes_in_segment(segment: str) -> list[tuple[str, int, bool]]:
    """Повертає [(size, qty, is_brak), ...] з фрагмента комірки."""
    text = str(segment or '')
    matches = list(_SIZE_FIND_RE.finditer(text))
    items = []
    for i, match in enumerate(matches):
        size = _normalize_found_size(match.group(1))
        if not size:
            continue
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        between = text[match.end():end]
        qty = 1
        qty_match = _QTY_AFTER_RE.search(between)
        if qty_match:
            qty = int(qty_match.group(1))
        is_brak = bool(re.search(r'брак', between[:24], re.IGNORECASE))
        items.append((size, qty, is_brak))
    return items


def _split_floor_and_inner(row_size: str) -> list[tuple[str, str]]:
    """Ділить комірку на зони: floor (зал) і inner (дужки = склад/брак)."""
    text = str(row_size or '')
    parts: list[tuple[str, str]] = []
    pos = 0
    for match in re.finditer(r'\(([^)]*)\)', text):
        before = text[pos:match.start()]
        if before.strip():
            parts.append((before, 'floor'))
        parts.append((match.group(1), 'inner'))
        pos = match.end()
    tail = text[pos:]
    if tail.strip():
        parts.append((tail, 'floor'))
    if not parts and text.strip():
        parts.append((text, 'floor'))
    return parts


def _parse_size_cell(row_size: str) -> dict:
    """
    Парсить комірку розмірів з розділенням зал / склад / брак.

    Приклади:
      '45, (,42/брак/склад)'
        floor={45:1}, brak={42:1}
      '41, 43, (, 43, -склад)'
        floor={41:1,43:1}, warehouse={43:1}
      '(40,-склад)'
        warehouse={40:1}

    Повертає:
      sizes      — для переобліку (зал; якщо залу немає — склад без браку)
      all_sizes  — для вітрини (зал + склад + брак), щоб мін. розмір бачив усе з комірки
      floor / warehouse / brak — деталізація
    """
    floor: dict = {}
    warehouse: dict = {}
    brak: dict = {}

    for segment, zone in _split_floor_and_inner(row_size):
        for size, qty, is_brak in _parse_sizes_in_segment(segment):
            if is_brak:
                _add_size_qty(brak, size, qty)
            elif zone == 'floor':
                _add_size_qty(floor, size, qty)
            else:
                _add_size_qty(warehouse, size, qty)

    inventory_sizes = dict(floor) if floor else dict(warehouse)
    all_sizes = {}
    for src in (floor, warehouse, brak):
        for size, qty in src.items():
            _add_size_qty(all_sizes, size, qty)

    return {
        'sizes': inventory_sizes,
        'all_sizes': all_sizes,
        'floor': floor,
        'warehouse': warehouse,
        'brak': brak,
    }


def _parse_sizes_with_qty(row_size):
    """Сумісність: повертає sizes для переобліку (зал / склад без браку)."""
    return _parse_size_cell(row_size)['sizes']


def _ingest_sheet_rows(all_arts_data, all_data, details, category, category_has_sizes):
    art_idx = details["art"] - 1
    size_idx = details["size"] - 1
    amount_idx = details["amount"] - 1
    price_idx = details["price"] - 1
    photo_idx = details.get("photo", 0) - 1

    for row in all_data:
        row_art = row[art_idx].strip() if len(row) > art_idx and row[art_idx] else ""
        if not row_art or _is_header_row(row_art):
            continue

        base_art = extract_base_art(row_art)
        normalized_art = normalize_art(base_art)
        row_size = (
            row[size_idx].strip()
            if len(row) > size_idx and row[size_idx] and row[size_idx].strip()
            else "-"
        )
        row_amount = row[amount_idx] if len(row) > amount_idx else ""
        row_price = row[price_idx].strip() if len(row) > price_idx and row[price_idx] else ""
        row_photo = (
            row[photo_idx].strip()
            if photo_idx >= 0 and len(row) > photo_idx and row[photo_idx]
            else ""
        )

        if normalized_art not in all_arts_data:
            all_arts_data[normalized_art] = {
                'sizes': {},
                'all_sizes': {},
                'amount': 0,
                'original_art': base_art,
                'price': row_price,
                'photo': row_photo,
                'category': category,
            }
        else:
            if row_price and not all_arts_data[normalized_art].get('price'):
                all_arts_data[normalized_art]['price'] = row_price
            if row_photo and not all_arts_data[normalized_art].get('photo'):
                all_arts_data[normalized_art]['photo'] = row_photo
            all_arts_data[normalized_art].setdefault('all_sizes', {})

        if not category_has_sizes:
            all_arts_data[normalized_art]['amount'] += parse_amount_from_cell(row_amount)
        elif row_size and row_size != "-":
            parsed = _parse_size_cell(row_size)
            for size, qty in parsed['sizes'].items():
                _add_size_qty(all_arts_data[normalized_art]['sizes'], size, qty)
            for size, qty in parsed['all_sizes'].items():
                _add_size_qty(all_arts_data[normalized_art]['all_sizes'], size, qty)


def load_all_arts_from_category(client, category):
    """
    Зчитує всі артикули категорії з Google Sheets.
    Повертає {normalized_art: {sizes, amount, original_art, price, category}}.
    """
    all_arts_data = {}
    if category not in data:
        return all_arts_data

    category_has_sizes = has_sizes(category)
    details = data[category]
    sheet_numbers = details["sheet"]
    if not isinstance(sheet_numbers, list):
        sheet_numbers = [sheet_numbers]

    for link in details["link"]:
        for sheet_number in sheet_numbers:
            try:
                sheet = client.open_by_url(link).get_worksheet(sheet_number)
                _ingest_sheet_rows(
                    all_arts_data,
                    sheet.get_all_values(),
                    details,
                    category,
                    category_has_sizes,
                )
            except Exception as e:
                print(f"Помилка при читанні таблиці {link}, sheet {sheet_number}: {e}")
                continue

    return all_arts_data


def _normalize_size_qty_map(sizes_raw):
    """Нормалізує ключі {size: qty} → {normalized_size: qty}."""
    result = {}
    if not sizes_raw:
        return result
    for size_key, qty in sizes_raw.items():
        if size_key == '' or size_key is None:
            continue
        normalized_key = normalize_size(str(size_key).strip())
        if normalized_key:
            result[normalized_key] = result.get(normalized_key, 0) + (qty or 0)
    return result


def _format_qty_diff(size, diff, kind):
    if kind == 'missing':
        return size if diff == 1 else f"{size} (потрібно ще {diff})"
    if diff == 1:
        return size
    return f"{size} ({diff} шт)" if kind == 'extra_absent' else f"{size} (більше на {diff})"


def compare_inventory_with_sheets(client, inventory_data):
    """
    Порівнює CSV-скан з Google таблицями.
    Повертає missing_sizes / extra_sizes / not_found / not_scanned / matched.
    """
    results = {
        'missing_sizes': {},
        'extra_sizes': {},
        'not_found': [],
        'not_scanned': {},
        'matched': [],
    }

    arts_by_category = {}
    art_to_categories = {}
    for normalized_art, data_info in inventory_data.items():
        original_art = data_info['original_art']
        categories = get_category_by_prefix(original_art)
        if not categories:
            results['not_found'].append(original_art)
            continue
        art_to_categories[normalized_art] = categories
        for category in categories:
            arts_by_category.setdefault(category, []).append((normalized_art, data_info))

    category_sheet_data = {
        category: load_all_arts_from_category(client, category)
        for category in arts_by_category
    }
    category_has_sizes_map = {category: has_sizes(category) for category in arts_by_category}

    # Усі артикули зі скану (для not_scanned по всіх категоріях)
    all_file_arts = set(inventory_data.keys())
    processed_arts = set()
    not_scanned_seen = set()

    for category, arts_list in arts_by_category.items():
        all_sheet_arts = category_sheet_data[category]

        for normalized_art, data_info in arts_list:
            if normalized_art in processed_arts:
                continue

            original_art = data_info['original_art']
            file_amount = data_info.get('amount', 0)
            sheet_art_data = all_sheet_arts.get(normalized_art)
            art_has_sizes = category_has_sizes_map[category]

            if sheet_art_data is None:
                for other_category in art_to_categories.get(normalized_art, []):
                    if other_category == category:
                        continue
                    other_sheet = category_sheet_data.get(other_category, {})
                    if normalized_art in other_sheet:
                        sheet_art_data = other_sheet[normalized_art]
                        art_has_sizes = category_has_sizes_map[other_category]
                        break

            if sheet_art_data is None:
                results['not_found'].append(original_art)
                processed_arts.add(normalized_art)
                continue

            processed_arts.add(normalized_art)

            if not art_has_sizes:
                sheet_amount = sheet_art_data.get('amount', 0) if isinstance(sheet_art_data, dict) else 0
                if file_amount == sheet_amount:
                    results['matched'].append(original_art)
                elif file_amount < sheet_amount:
                    results['missing_sizes'][original_art] = [f"Недостача {sheet_amount - file_amount} шт"]
                else:
                    results['extra_sizes'][original_art] = [f"Надлишок {file_amount - sheet_amount} шт"]
                continue

            if isinstance(sheet_art_data, dict) and 'sizes' in sheet_art_data:
                sheet_sizes_raw = sheet_art_data['sizes']
            else:
                sheet_sizes_raw = sheet_art_data

            sheet_sizes = _normalize_size_qty_map(sheet_sizes_raw)
            file_sizes = _normalize_size_qty_map(data_info.get('sizes') or {})

            missing_list = []
            extra_list = []
            all_sizes = set(sheet_sizes) | set(file_sizes)
            for size in all_sizes:
                sheet_qty = sheet_sizes.get(size, 0)
                file_qty = file_sizes.get(size, 0)
                if file_qty < sheet_qty:
                    missing_list.append(_format_qty_diff(size, sheet_qty - file_qty, 'missing'))
                elif file_qty > sheet_qty:
                    kind = 'extra_absent' if sheet_qty == 0 else 'extra_more'
                    extra_list.append(_format_qty_diff(size, file_qty - sheet_qty, kind))

            if not missing_list and not extra_list:
                results['matched'].append(original_art)
            else:
                if missing_list:
                    results['missing_sizes'][original_art] = missing_list
                if extra_list:
                    results['extra_sizes'][original_art] = extra_list

        # Невідскановані: є в таблиці категорії, немає в CSV
        cat_has_sizes = category_has_sizes_map[category]
        for sheet_norm_art, sheet_art_data in all_sheet_arts.items():
            if sheet_norm_art in all_file_arts or sheet_norm_art in not_scanned_seen:
                continue
            not_scanned_seen.add(sheet_norm_art)

            if isinstance(sheet_art_data, dict):
                original_sheet_art = sheet_art_data.get('original_art', sheet_norm_art)
                sheet_sizes_data = sheet_art_data.get('sizes', {})
                sheet_amount = sheet_art_data.get('amount', 0)
                price = sheet_art_data.get('price', '') or ''
                photo = sheet_art_data.get('photo', '') or ''
            else:
                original_sheet_art = sheet_norm_art
                sheet_sizes_data = sheet_art_data or {}
                sheet_amount = 0
                price = ''
                photo = ''

            if not cat_has_sizes:
                if sheet_amount > 0:
                    results['not_scanned'][original_sheet_art] = {
                        'sizes': {'': sheet_amount},
                        'price': price,
                        'photo': photo,
                        'category': category,
                        'amount': sheet_amount,
                    }
                continue

            if not sheet_sizes_data or (len(sheet_sizes_data) == 1 and '' in sheet_sizes_data):
                continue

            results['not_scanned'][original_sheet_art] = {
                'sizes': sheet_sizes_data,
                'price': price,
                'photo': photo,
                'category': category,
                'amount': sheet_amount,
            }

    return results


def get_not_scanned_sizes(entry):
    """Повертає dict розмірів з запису not_scanned (новий або старий формат)"""
    if isinstance(entry, dict) and 'sizes' in entry:
        return entry['sizes']
    if isinstance(entry, dict):
        return entry
    return {}


def filter_inventory_by_majority_category(inventory_data):
    """
    Якщо у файлі змішані категорії — залишає лише товари з категорії-більшості.
    Меншість ігнорується (помилковий скан іншої категорії).

    Повертає:
      filtered_data, main_categories, ignored_arts, category_count
    main_categories — список категорій для основних артикулів
      (для префіксів типу Об це може бути [shoes, wintershoes])
    """
    if not inventory_data:
        return {}, [], [], {}

    # Рахуємо по першій (основній) категорії кожного артикулу
    category_count = {}
    art_primary = {}
    for normalized_art, data_info in inventory_data.items():
        categories = get_category_by_prefix(data_info.get('original_art'))
        if not categories:
            continue
        primary = categories[0]
        art_primary[normalized_art] = primary
        category_count[primary] = category_count.get(primary, 0) + 1

    if not category_count:
        return inventory_data, [], [], {}

    # Категорія з найбільшою кількістю товарів
    main_primary = max(category_count, key=category_count.get)

    filtered = {}
    ignored_arts = []
    for normalized_art, data_info in inventory_data.items():
        categories = get_category_by_prefix(data_info.get('original_art')) or []
        primary = art_primary.get(normalized_art)
        # Залишаємо, якщо основна категорія = більшість,
        # або артикул належить до тієї ж «групи» (напр. Ob -> shoes+wintershoes)
        if primary == main_primary or main_primary in categories:
            filtered[normalized_art] = data_info
        else:
            ignored_arts.append(data_info.get('original_art', normalized_art))

    # Усі категорії, які реально лишилися у відфільтрованих товарах
    main_categories = []
    seen = set()
    for data_info in filtered.values():
        for cat in (get_category_by_prefix(data_info.get('original_art')) or []):
            if cat not in seen:
                seen.add(cat)
                main_categories.append(cat)

    # Якщо з якоїсь причини все відфільтрувалось — повертаємо як було
    if not filtered:
        return inventory_data, main_categories or [main_primary], [], category_count

    return filtered, main_categories, ignored_arts, category_count
