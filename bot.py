import logging
import asyncio
import re
from aiogram import Bot, Dispatcher, Router, F
from aiogram.types import Message, ReplyKeyboardMarkup, KeyboardButton, Update
from aiogram.filters import Command
from typing import Callable, Dict, Any, Awaitable
import io
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

# ============================================
# НАСТРОЙКИ БОТА
# ============================================
# Вставьте сюда токен вашего бота от @BotFather
BOT_TOKEN = "8563525344:AAHNuoTXz_yAcQESTzIR6VvBAEoj9Xy31aE"

# Ячейка с подгруппой
SUBGROUP_CELL = "AO14"

# Список разрешенных user_id
ALLOWED_USER_IDS = [
    897579858,  # Ваш ID
    # Добавьте сюда другие разрешенные ID через запятую
]

# Настройка логирования
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Проверка токена
if not BOT_TOKEN or BOT_TOKEN == "ВАШ_ТОКЕН_ЗДЕСЬ":
    raise ValueError("Пожалуйста, установите BOT_TOKEN в начале файла!")

# Инициализация бота и диспетчера
bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
router = Router()

# Словарь для хранения расписания пользователей: {user_id: {day_name: formatted_schedule}}
user_schedules = {}


def is_user_allowed(user_id: int) -> bool:
    """Проверяет, разрешен ли доступ пользователю"""
    return user_id in ALLOWED_USER_IDS


def check_user_access():
    """Middleware для проверки доступа пользователей"""
    async def middleware(handler, event, data):
        # Получаем user_id из события
        # В aiogram 3.x для message middleware событие - это Message напрямую
        user_id = None
        
        try:
            # Пробуем получить user_id напрямую из события
            if hasattr(event, 'from_user') and event.from_user:
                user_id = event.from_user.id
            # Если это Update объект, пробуем получить из вложенных объектов
            elif hasattr(event, 'message') and event.message and hasattr(event.message, 'from_user'):
                user_id = event.message.from_user.id
            elif hasattr(event, 'callback_query') and event.callback_query and hasattr(event.callback_query, 'from_user'):
                user_id = event.callback_query.from_user.id
            elif hasattr(event, 'edited_message') and event.edited_message and hasattr(event.edited_message, 'from_user'):
                user_id = event.edited_message.from_user.id
        except Exception as e:
            logger.error(f"Ошибка при получении user_id: {e}")
        
        # Если user_id не найден или пользователь не в списке разрешенных - игнорируем
        if user_id is None:
            logger.warning(f"Не удалось получить user_id, тип события: {type(event).__name__}, атрибуты: {dir(event)[:10]}")
            return  # Игнорируем обновление
        
        if not is_user_allowed(user_id):
            logger.warning(f"Доступ запрещен для user_id: {user_id}")
            return  # Игнорируем обновление
        
        # Пользователь разрешен - продолжаем обработку
        return await handler(event, data)
    
    return middleware


def get_subgroup_from_cell(workbook):
    """
    Читает подгруппу из ячейки AO14
    Возвращает текст подгруппы или None
    """
    try:
        sheet = workbook.active
        cell_value = sheet[SUBGROUP_CELL].value
        if cell_value:
            return str(cell_value).strip()
        return None
    except Exception as e:
        logger.error(f"Ошибка при чтении ячейки {SUBGROUP_CELL}: {e}")
        return None


def find_subgroup_in_file(workbook, subgroup_text):
    """
    Ищет ячейку с текстом подгруппы в файле
    Возвращает координаты ячейки (row, column) или None
    """
    if not subgroup_text:
        return None, None
    
    sheet = workbook.active
    
    # Ищем по всему листу
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value and str(cell.value).strip() == subgroup_text:
                return cell.row, cell.column_letter
    
    return None, None


def get_days_info(workbook):
    """
    Читает дни недели из ячеек A16, A41, A66, A91, A116
    И даты из ячеек B16, B41, B66, B91, B116
    Возвращает список с информацией о днях
    """
    sheet = workbook.active
    day_cells = ['A16', 'A41', 'A66', 'A91', 'A116']
    day_ranges = [
        (16, 40),   # День 1: строки 16-40
        (41, 65),   # День 2: строки 41-65
        (66, 90),   # День 3: строки 66-90
        (91, 115),  # День 4: строки 91-115
        (116, 140)  # День 5: строки 116-140
    ]
    
    days_info = []
    for cell_name, (start_row, end_row) in zip(day_cells, day_ranges):
        try:
            day_value = sheet[cell_name].value
            if day_value:
                # Получаем дату из колонки B (если день в A16, то дата в B16)
                date_cell = cell_name.replace('A', 'B')
                date_value = sheet[date_cell].value
                date_str = str(date_value).strip() if date_value else None
                
                days_info.append({
                    'day': str(day_value).strip(),
                    'date': date_str,
                    'start_row': start_row,
                    'end_row': end_row
                })
        except Exception as e:
            logger.error(f"Ошибка при чтении ячейки {cell_name}: {e}")
    
    return days_info


def is_cell_in_merged_range(cell, merged_cells):
    """
    Проверяет, входит ли ячейка в объединенный диапазон
    Возвращает координаты верхней левой ячейки объединенного диапазона или None
    """
    cell_row = cell.row
    cell_col_num = cell.column
    
    for merged_range in merged_cells:
        min_col, min_row, max_col, max_row = merged_range.bounds
        
        # Проверяем, входит ли ячейка в этот диапазон
        if (min_row <= cell_row <= max_row and 
            min_col <= cell_col_num <= max_col):
            # Возвращаем координаты верхней левой ячейки
            top_left_col = get_column_letter(min_col)
            return f"{top_left_col}{min_row}"
    
    return None


def remove_double_parentheses(text):
    """
    Удаляет двойные скобки из текста
    Например: "((08:00-09:25))" -> "(08:00-09:25)"
    """
    if not text:
        return text
    text = str(text)
    # Заменяем двойные скобки на одинарные
    text = text.replace('((', '(').replace('))', ')')
    return text.strip()


def parse_pair_info(text):
    """
    Парсит текст из ячейки C, извлекая номер пары и время
    Может быть в формате: "1 пара ((08:00-09:25))" или отдельно номер и время
    Возвращает кортеж (номер_пары, время) или (None, None)
    """
    if not text:
        return None, None
    
    text = str(text).strip()
    
    # Удаляем двойные скобки
    text = remove_double_parentheses(text)
    
    # Пытаемся найти паттерн "N пара (время)"
    match = re.search(r'(\d+)\s*пара\s*\(([^)]+)\)', text, re.IGNORECASE)
    if match:
        pair_num = match.group(1)
        time = match.group(2)
        return (pair_num, time)
    
    # Если не нашли, возвращаем весь текст как номер пары
    return (text, None)


def get_lesson_info_from_column_c(sheet, row_num, day_start_row=None):
    """
    Получает информацию о паре из колонки C
    Пары находятся в C16, C17 (1 пара), C19, C20 (2 пара), C22, C23 (3 пара) и т.д.
    Последовательность: C16, C17, затем C19, C20, затем C22, C23 (C20+2, C20+2+1) и так далее
    Для каждого дня пары начинаются с его start_row
    Возвращает кортеж (номер_пары, время) или None
    """
    # Определяем начало дня, если не указано
    if day_start_row is None:
        # Определяем день по номеру строки
        if 16 <= row_num <= 40:
            day_start_row = 16
        elif 41 <= row_num <= 65:
            day_start_row = 41
        elif 66 <= row_num <= 90:
            day_start_row = 66
        elif 91 <= row_num <= 115:
            day_start_row = 91
        elif 116 <= row_num <= 140:
            day_start_row = 116
        else:
            return None
    
    # Вычисляем относительную позицию внутри дня
    relative_row = row_num - day_start_row
    
    # Пары находятся на позициях: 0, 3, 6, 9... (каждые 3 строки)
    # C16, C17 - 1 пара (строки 0-2 относительно дня)
    # C19, C20 - 2 пара (строки 3-5 относительно дня)
    # C22, C23 - 3 пара (строки 6-8 относительно дня)
    
    # Находим ближайшую пару выше или на той же строке
    pair_offset = (relative_row // 3) * 3
    
    # Если вышли за пределы дня, возвращаем None
    if pair_offset < 0:
        return None
    
    # Вычисляем абсолютные номера строк для пары
    pair_start = day_start_row + pair_offset
    pair_time_row = pair_start + 1
    
    # Проверяем, что пара находится в диапазоне строк (pair_start, pair_start+1, pair_start+2)
    if pair_start <= row_num <= pair_start + 2:
        try:
            pair_num_cell = sheet[f'C{pair_start}']
            time_cell = sheet[f'C{pair_time_row}']
            
            pair_num_text = str(pair_num_cell.value).strip() if pair_num_cell.value else None
            time_text = str(time_cell.value).strip() if time_cell.value else None
            
            # Пытаемся извлечь номер пары и время
            pair_num = None
            time = None
            
            # Сначала проверяем, есть ли в первой ячейке полная информация "N пара (время)"
            if pair_num_text:
                parsed_pair, parsed_time = parse_pair_info(pair_num_text)
                if parsed_pair and parsed_time:
                    # Если извлекли и номер, и время из одной ячейки
                    return (parsed_pair, parsed_time)
                elif parsed_pair:
                    pair_num = parsed_pair
            
            # Если номер пары не извлечен, пытаемся найти его в тексте первой ячейки
            if not pair_num and pair_num_text:
                match = re.search(r'(\d+)', pair_num_text)
                if match:
                    pair_num = match.group(1)
            
            # Время берем из второй ячейки, если есть
            if time_text:
                time = remove_double_parentheses(time_text)
            
            # Если есть и номер пары, и время, возвращаем их
            if pair_num and time:
                return (pair_num, time)
            elif pair_num:
                # Если есть только номер пары, возвращаем его
                return (pair_num, None)
                
        except Exception as e:
            logger.debug(f"Ошибка при чтении пары для строки {row_num}: {e}")
            pass
    
    return None


def get_data_from_column_ao(workbook, subgroup_row, ao_column='AO'):
    """
    Получает все данные из колонки AO строго под найденной подгруппой
    Также получает информацию о парах из колонки C
    Учитывает объединенные ячейки
    Возвращает словарь: {номер_строки: {'value': значение_ячейки, 'lesson': (пара, время)}}
    """
    sheet = workbook.active
    data = {}
    
    # Получаем все объединенные диапазоны
    merged_cells = sheet.merged_cells.ranges if hasattr(sheet.merged_cells, 'ranges') else []
    
    # Начинаем со следующей строки после найденной подгруппы
    start_row = subgroup_row + 1
    # Ищем до конца листа
    max_row = sheet.max_row
    
    # Отслеживаем, какие строки уже обработаны как часть объединенной ячейки
    processed_rows = set()
    
    for row_num in range(start_row, max_row + 1):
        if row_num in processed_rows:
            continue
            
        cell_coord = f'{ao_column}{row_num}'
        cell = sheet[cell_coord]
        
        # Получаем информацию о паре из колонки C
        lesson_info = get_lesson_info_from_column_c(sheet, row_num)
        
        # Проверяем, является ли ячейка частью объединенного диапазона
        merged_top_left = is_cell_in_merged_range(cell, merged_cells)
        
        if merged_top_left:
            # Если ячейка в объединенном диапазоне, берем значение из верхней левой ячейки
            top_left_cell = sheet[merged_top_left]
            if top_left_cell.value and str(top_left_cell.value).strip():
                # Получаем границы объединенного диапазона
                ao_col_num = column_index_from_string(ao_column)
                for merged_range in merged_cells:
                    min_col, min_row, max_col, max_row_merged = merged_range.bounds
                    # Проверяем, что объединенный диапазон включает колонку AO и текущую строку
                    if (min_row <= row_num <= max_row_merged and 
                        min_col <= ao_col_num <= max_col):
                        # Сохраняем значение только для первой строки объединенного диапазона
                        if min_row not in processed_rows:
                            # Получаем информацию о паре для верхней строки объединенного диапазона
                            top_lesson_info = get_lesson_info_from_column_c(sheet, min_row)
                            data[min_row] = {
                                'value': str(top_left_cell.value).strip(),
                                'lesson': top_lesson_info or lesson_info
                            }
                            # Помечаем все строки объединенного диапазона как обработанные
                            for r in range(min_row, max_row_merged + 1):
                                processed_rows.add(r)
                        break
        else:
            # Обычная ячейка
            if cell.value and str(cell.value).strip():
                data[row_num] = {
                    'value': str(cell.value).strip(),
                    'lesson': lesson_info
                }
    
    return data


def filter_data_by_day(all_data, days_info):
    """
    Разделяет данные по дням недели
    Группирует данные: предмет, преподаватель, аудитория в одну запись
    Возвращает словарь: {день: [список записей с информацией о паре]}
    """
    day_data = {}
    
    for day_info in days_info:
        day_name = day_info['day']
        start_row = day_info['start_row']
        end_row = day_info['end_row']
        
        day_data[day_name] = []
        
        # Собираем все данные из диапазона строк этого дня
        # Группируем по 3 строки: предмет, преподаватель, аудитория
        current_entry = []
        current_lesson = None
        for row_num in range(start_row, end_row + 1):
            if row_num in all_data:
                entry_data = all_data[row_num]
                value = entry_data['value']
                lesson_info = entry_data.get('lesson')
                
                # Сохраняем информацию о паре (приоритет у новой информации)
                if lesson_info:
                    current_lesson = lesson_info
                
                # Если значение содержит переносы строк, это уже полная запись
                if '\n' in value:
                    # Это полная запись (предмет\nпреподаватель\nаудитория)
                    day_data[day_name].append({
                        'content': value,
                        'lesson': lesson_info or current_lesson
                    })
                    current_entry = []
                    # Не сбрасываем current_lesson, так как следующая запись может быть в той же паре
                else:
                    # Это одна строка, добавляем к текущей записи
                    current_entry.append(value)
                    # Если собрали 3 строки, сохраняем запись
                    if len(current_entry) >= 3:
                        day_data[day_name].append({
                            'content': '\n'.join(current_entry),
                            'lesson': current_lesson
                        })
                        current_entry = []
                        # Не сбрасываем current_lesson, так как следующая запись может быть в той же паре
            else:
                # Пустая строка - завершаем текущую запись
                if current_entry:
                    day_data[day_name].append({
                        'content': '\n'.join(current_entry),
                        'lesson': current_lesson
                    })
                    current_entry = []
                    # Сбрасываем информацию о паре только при переходе к новой паре
                    current_lesson = None
        
        # Сохраняем оставшиеся данные
        if current_entry:
            day_data[day_name].append({
                'content': '\n'.join(current_entry),
                'lesson': current_lesson
            })
    
    return day_data


def format_day_schedule(day_data_list, day_name, date=None):
    """
    Форматирует расписание на один день
    Каждая запись содержит: информацию о паре и содержание (предмет, преподаватель, аудитория)
    """
    if not day_data_list:
        result = [day_name.upper()]
        if date:
            result.append(date)
        result.append("\nНет занятий")
        return "\n".join(result)
    
    result = [day_name.upper()]
    if date:
        result.append(date)
    
    # Разделитель после даты
    result.append("=" * 35)
    
    # Добавляем записи с разделителями
    for i, entry in enumerate(day_data_list):
        if isinstance(entry, dict):
            content = entry.get('content', '')
            lesson_info = entry.get('lesson')
        else:
            # Обратная совместимость со старым форматом
            content = str(entry) if entry else ''
            lesson_info = None
        
        if content and str(content).strip():
            # Выводим информацию о паре, если есть
            if lesson_info:
                pair_num, time = lesson_info
                if pair_num and time:
                    # Проверяем, содержит ли pair_num уже слово "пара"
                    if "пара" in str(pair_num).lower():
                        # Если уже есть "пара", просто добавляем время (оно уже в скобках)
                        pair_text = str(pair_num).strip()
                        # Убеждаемся, что время без двойных скобок
                        time_clean = remove_double_parentheses(str(time))
                        result.append(f"{pair_text} {time_clean}")
                    else:
                        # Если нет слова "пара", добавляем его
                        time_clean = remove_double_parentheses(str(time))
                        result.append(f"{pair_num} пара {time_clean}")
                elif pair_num:
                    # Если есть только номер пары
                    pair_text = str(pair_num).strip()
                    if "пара" not in pair_text.lower():
                        result.append(f"{pair_text} пара")
                    else:
                        result.append(pair_text)
            
            # Выводим запись (предмет, преподаватель, аудитория)
            result.append(content)
            
            # Ставим разделитель после каждой записи, кроме последней
            # Но также ставим после "Физическая культура (ПЗ)"
            is_last = (i == len(day_data_list) - 1)
            is_physical_culture = "Физическая культура" in content or "физическая культура" in content
            
            if not is_last or is_physical_culture:
                result.append("=" * 35)
    
    return "\n".join(result)


def create_schedule_keyboard():
    """Создает клавиатуру с кнопками дней недели"""
    keyboard = ReplyKeyboardMarkup(
        keyboard=[
            [
                KeyboardButton(text="Пн"),
                KeyboardButton(text="Вт"),
                KeyboardButton(text="Ср"),
                KeyboardButton(text="Чт"),
                KeyboardButton(text="Пт"),
            ],
            [
                KeyboardButton(text="Вся неделя")
            ]
        ],
        resize_keyboard=True,
        one_time_keyboard=False
    )
    return keyboard


@router.message(Command("start"))
async def start_handler(message: Message):
    """Обработчик команды /start"""
    # Проверка доступа
    if not is_user_allowed(message.from_user.id):
        return
    
    user_id = message.from_user.id
    keyboard = create_schedule_keyboard()
    
    # Проверяем, есть ли сохраненное расписание для пользователя
    if user_id in user_schedules and user_schedules[user_id]:
        await message.answer(
            "👋 Привет! Я бот для работы с расписанием.\n\n"
            f"✅ У вас есть сохраненное расписание. Выберите день:",
            reply_markup=keyboard
        )
    else:
        await message.answer(
            "👋 Привет! Я бот для работы с расписанием.\n\n"
            f"📤 Отправь мне Excel файл (.xlsx или .xls), и я найду расписание для подгруппы из ячейки {SUBGROUP_CELL}.\n"
            f"После обработки файла появятся кнопки для выбора дня недели.",
            reply_markup=keyboard
        )


@router.message(Command("help"))
async def help_handler(message: Message):
    """Обработчик команды /help"""
    # Проверка доступа
    if not is_user_allowed(message.from_user.id):
        return
    
    await message.answer(
        "📖 Помощь:\n\n"
        f"1. Отправьте Excel файл (.xlsx или .xls) с расписанием\n"
        f"2. Бот прочитает подгруппу из ячейки {SUBGROUP_CELL}\n"
        f"3. Найдет эту подгруппу в файле и соберет все данные под ней\n"
        f"4. Разделит по дням недели из ячеек A16, A41, A66, A91, A116\n"
        f"5. После обработки появятся кнопки для выбора дня недели\n"
        f"6. Нажмите на кнопку нужного дня или 'Вся неделя' для просмотра расписания"
    )


@router.message(F.document)
async def handle_document(message: Message):
    """Обработчик получения файла"""
    # Проверка доступа
    if not is_user_allowed(message.from_user.id):
        return
    
    document = message.document
    
    # Проверяем, что это Excel файл
    if not (document.file_name.endswith('.xlsx') or document.file_name.endswith('.xls')):
        await message.answer(
            "❌ Пожалуйста, отправьте Excel файл (.xlsx или .xls)"
        )
        return
    
    try:
        # Отправляем сообщение о начале обработки
        processing_msg = await message.answer("⏳ Обрабатываю файл...")
        
        # Скачиваем файл
        file = await bot.get_file(document.file_id)
        file_bytes = await bot.download_file(file.file_path)
        file_content = file_bytes.read()
        
        # Открываем Excel файл
        workbook = load_workbook(io.BytesIO(file_content), data_only=True)
        
        # Читаем подгруппу из ячейки AO14
        subgroup_text = get_subgroup_from_cell(workbook)
        if not subgroup_text:
            await processing_msg.edit_text(
                f"❌ Не удалось прочитать подгруппу из ячейки {SUBGROUP_CELL}"
            )
            return
        
        # Ищем подгруппу в файле
        subgroup_row, subgroup_col = find_subgroup_in_file(workbook, subgroup_text)
        if not subgroup_row:
            await processing_msg.edit_text(
                f"❌ Не удалось найти подгруппу '{subgroup_text}' в файле"
            )
            return
        
        logger.info(f"Найдена подгруппа '{subgroup_text}' в ячейке {subgroup_col}{subgroup_row}")
        
        # Получаем все данные из колонки AO строго под подгруппой
        all_data = get_data_from_column_ao(workbook, subgroup_row, 'AO')
        
        if not all_data:
            await processing_msg.edit_text(
                f"❌ Не найдено данных в колонке AO под подгруппой '{subgroup_text}'"
            )
            return
        
        # Получаем информацию о днях недели
        days_info = get_days_info(workbook)
        
        if not days_info:
            await processing_msg.edit_text(
                "❌ Не удалось найти дни недели в ячейках A16, A41, A66, A91, A116"
            )
            return
        
        # Разделяем данные по дням
        day_data = filter_data_by_day(all_data, days_info)
        
        # Сохраняем расписание для пользователя
        user_id = message.from_user.id
        user_schedules[user_id] = {}
        
        for day_info in days_info:
            day_name = day_info['day']
            day_date = day_info.get('date')
            day_schedule_data = day_data.get(day_name, [])
            day_schedule = format_day_schedule(day_schedule_data, day_name, day_date)
            # Сохраняем с нормализованным ключом (верхний регистр)
            day_key = day_name.upper()
            user_schedules[user_id][day_key] = day_schedule
        
        # Удаляем сообщение о обработке
        await processing_msg.delete()
        
        # Показываем кнопки для выбора дня
        keyboard = create_schedule_keyboard()
        await message.answer("✅ Файл обработан! Выберите день:", reply_markup=keyboard)
        
    except Exception as e:
        logger.error(f"Ошибка при обработке файла: {e}", exc_info=True)
        await message.answer(
            f"❌ Произошла ошибка при обработке файла:\n{str(e)}\n\n"
            "Убедитесь, что файл является корректным Excel файлом."
        )


# Маппинг текста кнопок на названия дней
BUTTON_TO_DAY = {
    "Пн": "ПОНЕДЕЛЬНИК",
    "Вт": "ВТОРНИК",
    "Ср": "СРЕДА",
    "Чт": "ЧЕТВЕРГ",
    "Пт": "ПЯТНИЦА",
}


@router.message(F.text)
async def handle_day_button(message: Message):
    """Обработчик нажатий на кнопки дней недели"""
    # Проверка доступа
    if not is_user_allowed(message.from_user.id):
        return
    
    button_text = message.text
    
    # Проверяем, что это одна из наших кнопок
    if button_text not in ["Пн", "Вт", "Ср", "Чт", "Пт", "Вся неделя"]:
        return  # Игнорируем другие сообщения
    
    user_id = message.from_user.id
    
    # Проверяем, есть ли расписание для пользователя
    if user_id not in user_schedules:
        await message.answer("❌ Расписание не найдено. Отправьте файл с расписанием.")
        return
    
    schedule_data = user_schedules[user_id]
    
    if button_text == "Вся неделя":
        # Отправляем всю неделю
        if not schedule_data:
            await message.answer("❌ Расписание пустое.")
            return
        
        # Отправляем все дни отдельными сообщениями
        for day_name, schedule in schedule_data.items():
            await message.answer(schedule)
    else:
        # Отправляем конкретный день
        day_name_upper = BUTTON_TO_DAY.get(button_text)
        
        if day_name_upper and day_name_upper in schedule_data:
            await message.answer(schedule_data[day_name_upper])
        else:
            await message.answer(f"❌ Расписание на {button_text.lower()} не найдено.")


async def main():
    """Запуск бота"""
    # Регистрируем middleware для проверки доступа
    router.message.middleware(check_user_access())
    router.callback_query.middleware(check_user_access())
    router.edited_message.middleware(check_user_access())
    
    # Подключаем роутер к диспетчеру
    dp.include_router(router)
    
    # Запускаем бота
    logger.info("Бот запущен...")
    logger.info(f"Разрешенные пользователи: {ALLOWED_USER_IDS}")
    await dp.start_polling(bot)


if __name__ == '__main__':
    asyncio.run(main())
