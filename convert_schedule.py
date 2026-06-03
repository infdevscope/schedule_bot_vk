import os
import re
import json
import openpyxl
from datetime import datetime, timedelta

PAIR_TIMES = {
    1: "08:20-09:55",
    2: "10:05-11:40",
    3: "12:20-13:55",
    4: "14:05-15:40",
    5: "15:50-17:25",
    6: "17:35-19:10"
}

SUBJECT_TEACHER_MAP = {
    "Обработка данных в прикладных программах": "Югова Н.В.,доцент",
    "ДПВ. Системы управления технолог-им процессом": "Кощеев Г.В.,ст.преп",
    "ДПВ. Основы разработки мобильных приложений": "Касаткин К.А.,ст.преп",
    "Основы разработки мобильных приложений": "Касаткин К.А.,ст.преп",
    "Администр-ние операционных систем": "Юферев И.Ю.,преп",
    "Администрирование операционных систем": "Юферев И.Ю.,преп",
    "Метрология, стандартизация, сертификация технической документации": "Дюкина Н.Г.,доцент",
    "Программирование в 1С": "Жабко А.С., преп",
    "Компьютерное моделирование": "Казаринов А.С.,проф",
    "Системы управления технологическим процессом": "Кощеев Г.В.,ст.преп"
}

def load_weeks_schedule(weeks_file="weeks.json"):
    if not os.path.exists(weeks_file):
        default = [{"start": "2025-09-01", "end": "2025-09-06", "type": "числитель"}]
        with open(weeks_file, "w", encoding="utf-8") as f:
            json.dump(default, f, indent=2, ensure_ascii=False)
        return default
    with open(weeks_file, "r", encoding="utf-8") as f:
        return json.load(f)

def get_week_type_for_date(date_obj, weeks_schedule):
    for period in weeks_schedule:
        start = datetime.strptime(period['start'], "%Y-%m-%d").date()
        end = datetime.strptime(period['end'], "%Y-%m-%d").date()
        if start <= date_obj.date() <= end:
            return period['type']
    return "числитель"

def get_weekday_ru(dt: datetime) -> str:
    weekdays = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота', 'Воскресенье']
    return weekdays[dt.weekday()]

def discover_groups(schedule_folder: str) -> dict:
    groups = {}
    if not os.path.exists(schedule_folder):
        return groups
    for filename in os.listdir(schedule_folder):
        if not filename.endswith('.xlsx') or filename.startswith('~$'):
            continue
        if '-' in filename:
            parts = filename.replace('.xlsx', '').split('-')
            if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
                left = int(parts[0])
                right = int(parts[1])
                filepath = os.path.join(schedule_folder, filename)
                groups[left] = (filepath, f"Расписание_{left}")
                groups[right] = (filepath, f"Расписание_{right}")
    return groups

def get_lessons_for_day(ws, target_day):
    """
    Собирает расписание для указанного дня из плоского листа Расписание_XXX.
    Логика: идём по строкам, игнорируя пустые дни. Если встречаем строку,
    которая не начинается с '|' и не содержит явного разделителя в начале,
    считаем её названием предмета и запоминаем её номер пары (корректный).
    Затем прибавляем последующие строки, которые начинаются с '|' (преподаватель/аудитория),
    пока не встретим новую строку-предмет или новый день.
    Возвращает словарь {номер_пары: объединённая_информация}.
    """
    rows = []
    for row in ws.iter_rows(min_row=1, values_only=True):
        day = row[0]
        if not day or day != target_day:
            continue
        pair_raw = row[1]
        info_raw = row[2] if len(row) > 2 else ""
        if not info_raw:
            continue
        # Пытаемся извлечь номер пары, но только для информационных целей (он может быть некорректным)
        try:
            pair_num = int(pair_raw) if pair_raw is not None and str(pair_raw).isdigit() else None
        except:
            pair_num = None
        rows.append((pair_num, str(info_raw).strip()))

    lessons = {}
    i = 0
    while i < len(rows):
        pair_num, info = rows[i]
        # Если строка не начинается с '|' — это предмет
        if not info.startswith('|'):
            # Это начало новой пары. Используем номер пары из этой строки, если он есть и корректен.
            if pair_num is None or pair_num not in range(1, 7):
                i += 1
                continue
            subject = info
            j = i + 1
            while j < len(rows):
                next_pair, next_info = rows[j]
                if next_info.startswith('|'):
                    subject += next_info   # добавляем как есть (уже включает '|' в начале)
                    j += 1
                else:
                    break
            lessons[pair_num] = subject
            i = j
        else:
            # Строка с '|' без предшествующего предмета? Пропускаем.
            i += 1
    return lessons

def merge_info(info_self, info_other):
    """Если у своей группы нет аудитории, взять её из соседней группы"""
    if not info_self:
        return ""
    parts_self = [p.strip() for p in str(info_self).split("|") if p.strip()]
    parts_other = [p.strip() for p in str(info_other).split("|") if p.strip()] if info_other else []
    self_has_aud = any(is_audience(p) for p in parts_self)
    if not self_has_aud and parts_other:
        other_aud = next((p for p in parts_other if is_audience(p)), None)
        if other_aud:
            return info_self + " | " + other_aud
    return info_self

def is_audience(value: str) -> bool:
    return bool(re.fullmatch(r'\d{3,4}', value) or re.fullmatch(r'\d{1,2}[а-я]\d{2,3}', value))

def is_teacher(value: str) -> bool:
    if not value:
        return False
    if re.search(r'[А-ЯЁ]\.[А-ЯЁ]\.', value):
        return True
    if re.search(r'доцент|профессор|ст\.преп|преп|ассистент', value, re.IGNORECASE):
        return True
    return False

def format_lesson(info: str) -> str:
    """Преобразует строку вида 'предмет | преподаватель | ауд' в читаемый вид"""
    if not info or not isinstance(info, str):
        return "—"
    # Удаляем мусор: номера пар, даты, лишние пробелы
    info = re.sub(r'\d+\s+пара\s*', '', info)
    info = re.sub(r'\b\d{2}\.\d{2}\b', '', info)      # даты 16.03
    info = re.sub(r'\s+', ' ', info).strip()
    # Удаляем запятые в конце
    info = re.sub(r',\s*$', '', info)
    # Разделяем по '|', если есть
    if '|' in info:
        parts = [p.strip() for p in info.split('|') if p.strip()]
    else:
        parts = [info]

    subject = None
    teacher = None
    room = None
    for p in parts:
        if is_audience(p):
            if room is None:
                room = p
        elif is_teacher(p):
            if teacher is None:
                teacher = p
        else:
            if subject is None:
                subject = p
            else:
                subject += " " + p

    if subject is None and teacher is not None and not is_teacher(teacher):
        subject = teacher
        teacher = None

    if subject is None:
        return "—"

    # Подстановка преподавателя по словарю
    if subject in SUBJECT_TEACHER_MAP:
        teacher = SUBJECT_TEACHER_MAP[subject]
    elif subject and not teacher:
        for key, val in SUBJECT_TEACHER_MAP.items():
            if key in subject:
                teacher = val
                break

    if teacher and room:
        return f"{subject} — {teacher}, ауд. {room}"
    elif teacher:
        return f"{subject} — {teacher}"
    elif room:
        return f"{subject} (ауд. {room})"
    else:
        return subject

def get_schedule_text(group_name: str, target_date: datetime, schedule_folder: str) -> str:
    try:
        group_num = int(group_name)
    except ValueError:
        return f"❌ Некорректный номер группы: {group_name}"

    groups = discover_groups(schedule_folder)
    if group_num not in groups:
        return f"❌ Группа {group_name} не найдена в расписании."

    filepath, own_sheet_name = groups[group_num]

    # Находим соседнюю группу в том же файле
    paired_group_num = None
    for g, (fp, sheet) in groups.items():
        if fp == filepath and g != group_num:
            paired_group_num = g
            break

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        if own_sheet_name not in wb.sheetnames:
            return f"❌ Лист '{own_sheet_name}' не найден. Запустите макрос VBA."
        own_ws = wb[own_sheet_name]
        paired_ws = None
        if paired_group_num:
            paired_sheet_name = f"Расписание_{paired_group_num}"
            if paired_sheet_name in wb.sheetnames:
                paired_ws = wb[paired_sheet_name]
    except Exception as e:
        return f"❌ Ошибка чтения файла: {e}"

    day_ru = get_weekday_ru(target_date)
    day_short = {
        'Понедельник': 'ПН', 'Вторник': 'ВТ', 'Среда': 'СР',
        'Четверг': 'ЧТ', 'Пятница': 'ПТ', 'Суббота': 'СБ', 'Воскресенье': 'ВС'
    }.get(day_ru, day_ru)

    if day_ru == "Воскресенье":
        return ""

    own_lessons = get_lessons_for_day(own_ws, day_ru)
    other_lessons = get_lessons_for_day(paired_ws, day_ru) if paired_ws else {}

    final_lessons = {}
    for pair in range(1, 7):
        own = own_lessons.get(pair, "")
        other = other_lessons.get(pair, "")
        merged = merge_info(own, other)
        if merged:
            final_lessons[pair] = merged

    wb.close()

    # Убрано определение типа недели
    lines = [f"📅 Расписание группы {group_name} на {target_date.strftime('%d.%m.%Y')} {day_short}:"]
    for pair in range(1, 7):
        time_range = PAIR_TIMES.get(pair, "")
        if pair in final_lessons:
            formatted = format_lesson(final_lessons[pair])
            lines.append(f"{pair} пара: {time_range} | {formatted}")
        else:
            lines.append(f"{pair} пара: {time_range} | —")
    return "\n".join(lines)
