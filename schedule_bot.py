import os
import json
import logging
import sqlite3
from datetime import datetime, date, timedelta

import vk_api
from vk_api.longpoll import VkLongPoll, VkEventType
from vk_api.keyboard import VkKeyboard, VkKeyboardColor
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.jobstores.sqlalchemy import SQLAlchemyJobStore
from apscheduler.jobstores.base import JobLookupError
from apscheduler.triggers.cron import CronTrigger
from dotenv import load_dotenv

from convert_schedule import discover_groups, get_cached_schedule_text as get_schedule_text
from convert_schedule import clear_cache_for_group

load_dotenv()

TOKEN = os.getenv("VK_BOT_TOKEN") or os.getenv("USER_VK_TOKEN")
GROUP_ID = int(os.getenv("VK_GROUP_ID", "0"))
ADMIN_ID = int(os.getenv("VK_ADMIN_ID", "0"))

if not TOKEN or not GROUP_ID or not ADMIN_ID:
    raise ValueError("TOKEN, VK_GROUP_ID, VK_ADMIN_ID должны быть заданы")

DB_PATH = "subscriptions.db"
SCHEDULE_FOLDER = "schedules"
STATE_FILE = "file_state.json"
MAX_ALL_REQUESTS_PER_DAY = 10

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

jobstores = {
    'default': SQLAlchemyJobStore(url='sqlite:///jobs.sqlite')
}
scheduler = BackgroundScheduler(jobstores=jobstores)

_vk = None

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("CREATE TABLE IF NOT EXISTS users (user_id INTEGER PRIMARY KEY, notify_time TEXT DEFAULT '07:30')")
    c.execute("CREATE TABLE IF NOT EXISTS user_groups (user_id INTEGER, group_name TEXT, PRIMARY KEY (user_id, group_name))")
    c.execute("CREATE TABLE IF NOT EXISTS request_counts (user_id INTEGER, request_date TEXT, count INTEGER DEFAULT 0, PRIMARY KEY (user_id, request_date))")
    conn.commit()
    conn.close()

def add_subscription(user_id, group_name):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("DELETE FROM user_groups WHERE user_id = ?", (user_id,))
    c.execute("INSERT INTO user_groups (user_id, group_name) VALUES (?, ?)", (user_id, group_name))
    conn.commit()
    conn.close()

def get_user_group(user_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT group_name FROM user_groups WHERE user_id = ?", (user_id,))
    row = c.fetchone()
    conn.close()
    return row[0] if row else None

def remove_subscription(user_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("DELETE FROM user_groups WHERE user_id = ?", (user_id,))
    conn.commit()
    conn.close()

def get_user_notify_time(user_id):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT notify_time FROM users WHERE user_id = ?", (user_id,))
    row = c.fetchone()
    conn.close()
    return row[0] if row else "07:30"

def set_user_notify_time(user_id, notify_time):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO users (user_id, notify_time) VALUES (?, ?)", (user_id, notify_time))
    conn.commit()
    conn.close()

def get_all_subscribed_users():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_id, group_name FROM user_groups")
    rows = c.fetchall()
    conn.close()
    return rows

def get_subscribers_by_group(group_name):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT user_id FROM user_groups WHERE group_name = ?", (group_name,))
    rows = c.fetchall()
    conn.close()
    return [r[0] for r in rows]

def can_request_all(user_id):
    today = date.today().isoformat()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT count FROM request_counts WHERE user_id = ? AND request_date = ?", (user_id, today))
    row = c.fetchone()
    conn.close()
    return (row[0] if row else 0) < MAX_ALL_REQUESTS_PER_DAY

def log_request_all(user_id):
    today = date.today().isoformat()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT INTO request_counts (user_id, request_date, count) VALUES (?, ?, 1) ON CONFLICT(user_id, request_date) DO UPDATE SET count = count + 1", (user_id, today))
    conn.commit()
    conn.close()

def send_text(vk, user_id, text, keyboard=None):
    try:
        params = {"user_id": user_id, "message": text, "random_id": 0, "from_group": 1, "group_id": GROUP_ID}
        if keyboard:
            params["keyboard"] = keyboard.get_keyboard()
        vk.messages.send(**params)
    except Exception as e:
        logger.error(f"Ошибка отправки текста: {e}")

def send_to_subscribers(vk, group_name, message):
    subscribers = get_subscribers_by_group(group_name)
    if not subscribers:
        return False, f"Нет подписчиков у группы {group_name}"
    success_count = 0
    for uid in subscribers:
        try:
            send_text(vk, uid, message)
            success_count += 1
        except Exception as e:
            logger.error(f"Не удалось отправить сообщение пользователю {uid}: {e}")
    return True, f"Сообщение отправлено {success_count} из {len(subscribers)} подписчикам группы {group_name}"

def send_schedule_update(vk, group_name):
    subscribers = get_subscribers_by_group(group_name)
    if not subscribers:
        return False, f"Нет подписчиков у группы {group_name}"
    text = get_schedule_text(group_name, datetime.now(), SCHEDULE_FOLDER)
    success_count = 0
    for uid in subscribers:
        try:
            send_text(vk, uid, text)
            success_count += 1
        except Exception as e:
            logger.error(f"Не удалось отправить расписание пользователю {uid}: {e}")
    return True, f"Расписание отправлено {success_count} из {len(subscribers)} подписчикам группы {group_name}"

def daily_job_for_user(user_id):
    global _vk
    group_str = get_user_group(user_id)
    if not group_str:
        remove_user_job(user_id)
        return
    try:
        group_num = int(group_str)
    except ValueError:
        send_text(_vk, user_id, f"❌ Ошибка: некорректный номер группы {group_str}")
        return

    groups = discover_groups(SCHEDULE_FOLDER)
    if group_num not in groups:
        send_text(_vk, user_id, f"❌ Группа {group_str} больше не существует. Отпишитесь и подпишитесь заново.")
        return

    filepath, _ = groups[group_num]

    def md5(fpath):
        import hashlib
        hash_md5 = hashlib.md5()
        with open(fpath, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()

    state = {}
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r") as f:
            state = json.load(f)

    last_hash = state.get(group_str, "")
    current_hash = md5(filepath)

    if current_hash != last_hash:
        text = get_schedule_text(group_str, datetime.now(), SCHEDULE_FOLDER)
        send_text(_vk, user_id, text)
        state[group_str] = current_hash
        with open(STATE_FILE, "w") as f:
            json.dump(state, f)
        clear_cache_for_group(group_str)
    else:
        send_text(_vk, user_id, f"📌 Ваша группа {group_str}: на данный момент изменений в расписании нет.")

def schedule_user_job(user_id):
    notify_time = get_user_notify_time(user_id)
    job_id = f"user_{user_id}"
    try:
        scheduler.remove_job(job_id)
    except JobLookupError:
        pass
    h, m = map(int, notify_time.split(":"))
    scheduler.add_job(daily_job_for_user, 'cron', hour=h, minute=m, args=[user_id], id=job_id, replace_existing=True)
    logger.info(f"Задача для {user_id} на {notify_time} (группа {get_user_group(user_id)})")

def remove_user_job(user_id):
    job_id = f"user_{user_id}"
    try:
        scheduler.remove_job(job_id)
    except JobLookupError:
        pass

def restore_jobs_from_db():
    for user_id, group_name in get_all_subscribed_users():
        notify_time = get_user_notify_time(user_id)
        job_id = f"user_{user_id}"
        try:
            scheduler.remove_job(job_id)
        except JobLookupError:
            pass
        h, m = map(int, notify_time.split(":"))
        scheduler.add_job(daily_job_for_user, 'cron', hour=h, minute=m, args=[user_id], id=job_id, replace_existing=True)
        logger.info(f"Восстановлена задача для {user_id} на {notify_time} (группа {group_name})")

def get_all_groups_list():
    groups = discover_groups(SCHEDULE_FOLDER)
    return sorted(groups.keys())

def get_main_keyboard(admin=False):
    kb = VkKeyboard(one_time=False)
    kb.add_button("📁 Все расписания на сегодня", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("👨‍🎓 Моя группа", color=VkKeyboardColor.POSITIVE)
    kb.add_line()
    kb.add_button("⚙ Настройки", color=VkKeyboardColor.SECONDARY)
    kb.add_line()
    kb.add_button("❓ Как работает бот", color=VkKeyboardColor.SECONDARY)
    kb.add_line()
    kb.add_button("📅 Тип недели", color=VkKeyboardColor.SECONDARY)
    if admin:
        kb.add_line()
        kb.add_button("🔧 Инструкция для администратора", color=VkKeyboardColor.NEGATIVE)
    return kb

def get_my_group_keyboard():
    kb = VkKeyboard(one_time=True)
    kb.add_button("📅 На сегодня", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("📆 На завтра", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("🗓 На неделю", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("🔙 Главное меню", color=VkKeyboardColor.SECONDARY)
    return kb

def get_settings_keyboard():
    kb = VkKeyboard(one_time=False)
    kb.add_button("⏰ Время рассылки", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("✏️ Изменить группу", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("🚫 Отписаться от моей группы", color=VkKeyboardColor.NEGATIVE)
    kb.add_line()
    kb.add_button("🔙 Главное меню", color=VkKeyboardColor.SECONDARY)
    return kb

def get_time_keyboard():
    kb = VkKeyboard(one_time=True)
    times = [
        "06:00", "06:30", "07:00", "07:30",
        "08:00", "08:30", "09:00", "09:30",
        "10:00", "10:30", "11:00", "11:30",
        "12:00", "12:30", "13:00", "13:30",
        "14:00", "14:30", "15:00", "15:30",
        "16:00", "16:30", "17:00", "17:30",
        "18:00", "18:30", "19:00", "19:30",
        "20:00", "20:30", "21:00", "21:30"
    ]
    for i, t in enumerate(times):
        if i % 4 == 0 and i != 0:
            kb.add_line()
        kb.add_button(f"Время {t}", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("🔙 Назад", color=VkKeyboardColor.SECONDARY)
    return kb

def get_groups_keyboard(prefix, groups):
    kb = VkKeyboard(one_time=True)
    for i, g in enumerate(groups):
        if i % 2 == 0 and i != 0:
            kb.add_line()
        kb.add_button(f"{prefix} на {g}", color=VkKeyboardColor.PRIMARY)
    kb.add_line()
    kb.add_button("🔙 Назад", color=VkKeyboardColor.SECONDARY)
    return kb

def get_confirmation_keyboard(group_name):
    kb = VkKeyboard(one_time=True)
    kb.add_button(f"✅ Да, сменить на {group_name}", color=VkKeyboardColor.POSITIVE)
    kb.add_button("❌ Нет", color=VkKeyboardColor.NEGATIVE)
    return kb

def get_instruction_text():
    return (
        "📌 Как работает бот\n\n"
        " • Все расписания на сегодня – отправить расписание на текущий день для всех групп (не чаще 10 раз в сутки).\n"
        " • Моя группа – после подписки можно получить расписание своей группы на сегодня, завтра или неделю.\n"
        " • Настройки – изменить время ежедневной рассылки, сменить группу или отписаться.\n"
        " • Тип недели – посмотреть все недели числителя и знаменателя на 2025-2026 учебный год.\n\n"
        " - Каждый день в ваше личное время приходит уведомление с расписанием (если файлы Excel не менялись – придёт сообщение «изменений нет»).\n\n"
        "📂 Для корректной работы бота:\n"
        " - Excel-файлы должны лежать в папке schedules с именами вида 125-126.xlsx.\n"
        " - В каждом файле должен быть запущен макрос, создающий листы Расписание_125, Расписание_126 и т.д.\n"
        " - После обновления расписания достаточно перезапустить макрос – бот сам заметит изменения."
    )

def get_admin_instruction_text():
    return (
        "🔧 Инструкция для администратора\n\n"
        "• !отправить группе <группа> <текст> – отправить сообщение всем подписчикам указанной группы.\n"
        "  Пример: !отправить группе 125 Занятия отменяются\n\n"
        "• !изменения <группа> – вручную отправить расписание на сегодня всем подписчикам группы.\n"
        "  Пример: !изменения 125\n\n"
        "• Все настройки бота производятся через переменные окружения (.env):\n"
        "  VK_BOT_TOKEN – токен сообщества\n"
        "  VK_GROUP_ID – ID группы\n"
        "  VK_ADMIN_ID – ваш VK ID\n\n"
        "• Файл weeks.json содержит периоды числителя и знаменателя.\n"
        "• Ежедневная рассылка проверяет изменения в Excel-файлах по хешу MD5.\n"
        "• База данных subscriptions.db хранит подписки и настройки пользователей.\n"
        "• Задачи планировщика сохраняются в jobs.sqlite – после перезапуска бота рассылка не сбивается."
    )

change_group_temp = {}

def handle_user_command(vk, event):
    global change_group_temp
    msg = event.text.strip()
    user_id = event.user_id
    is_admin = (user_id == ADMIN_ID)

    if is_admin and msg.lower().startswith("!отправить группе "):
        parts = msg.split(maxsplit=2)
        if len(parts) < 3:
            send_text(vk, user_id, "❌ Формат: !отправить группе <номер группы> <текст сообщения>", keyboard=get_main_keyboard(True))
            return
        group = parts[1].strip()
        message = parts[2].strip()
        groups = get_all_groups_list()
        try:
            group_num = int(group)
            if group_num not in groups:
                send_text(vk, user_id, f"❌ Группа {group} не найдена в расписании.", keyboard=get_main_keyboard(True))
                return
        except ValueError:
            send_text(vk, user_id, f"❌ Неверный номер группы: {group}", keyboard=get_main_keyboard(True))
            return
        success, result_msg = send_to_subscribers(vk, group, message)
        send_text(vk, user_id, result_msg, keyboard=get_main_keyboard(True))
        return

    if is_admin and msg.lower().startswith("!изменения "):
        parts = msg.split(maxsplit=1)
        if len(parts) < 2:
            send_text(vk, user_id, "❌ Формат: !изменения <номер группы>", keyboard=get_main_keyboard(True))
            return
        group = parts[1].strip()
        groups = get_all_groups_list()
        try:
            group_num = int(group)
            if group_num not in groups:
                send_text(vk, user_id, f"❌ Группа {group} не найдена в расписании.", keyboard=get_main_keyboard(True))
                return
        except ValueError:
            send_text(vk, user_id, f"❌ Неверный номер группы: {group}", keyboard=get_main_keyboard(True))
            return
        success, result_msg = send_schedule_update(vk, group)
        send_text(vk, user_id, result_msg, keyboard=get_main_keyboard(True))
        return

    if msg.lower() in ["начать", "start", "привет"]:
        send_text(vk, user_id, get_instruction_text(), keyboard=get_main_keyboard(is_admin))
        group = get_user_group(user_id)
        if group:
            send_text(vk, user_id, f"📌 Ваша группа: {group}\n⏰ Время рассылки: {get_user_notify_time(user_id)}")
        else:
            send_text(vk, user_id, "У вас нет подписки. Нажмите «Моя группа».")
        return

    if msg == "📁 Все расписания на сегодня":
        if not can_request_all(user_id):
            send_text(vk, user_id, f"⏰ Вы уже запрашивали все расписания {MAX_ALL_REQUESTS_PER_DAY} раз сегодня. Попробуйте завтра.", keyboard=get_main_keyboard(is_admin))
            return
        groups = get_all_groups_list()
        if not groups:
            send_text(vk, user_id, "Нет доступных групп.", keyboard=get_main_keyboard(is_admin))
            return
        send_text(vk, user_id, f"Отправляю расписание на сегодня для {len(groups)} групп...")
        for g in groups:
            text = get_schedule_text(str(g), datetime.now(), SCHEDULE_FOLDER)
            send_text(vk, user_id, text)
        send_text(vk, user_id, "✅ Готово. Нажмите кнопку, чтобы вернуться в главное меню:", keyboard=get_main_keyboard(is_admin))
        return

    if msg == "👨‍🎓 Моя группа":
        group = get_user_group(user_id)
        if group:
            send_text(vk, user_id, f"Ваша группа: {group}", keyboard=get_my_group_keyboard())
        else:
            groups = get_all_groups_list()
            if not groups:
                send_text(vk, user_id, "Нет доступных групп для подписки.", keyboard=get_main_keyboard(is_admin))
                return
            send_text(vk, user_id, "Выберите группу для подписки:", keyboard=get_groups_keyboard("Подписка", groups))
        return

    if msg == "📅 На сегодня":
        group = get_user_group(user_id)
        if group:
            text = get_schedule_text(group, datetime.now(), SCHEDULE_FOLDER)
            send_text(vk, user_id, text, keyboard=get_main_keyboard(is_admin))
        else:
            send_text(vk, user_id, "Вы не подписаны.", keyboard=get_main_keyboard(is_admin))
        return
    if msg == "📆 На завтра":
        group = get_user_group(user_id)
        if group:
            text = get_schedule_text(group, datetime.now() + timedelta(days=1), SCHEDULE_FOLDER)
            send_text(vk, user_id, text, keyboard=get_main_keyboard(is_admin))
        else:
            send_text(vk, user_id, "Вы не подписаны.", keyboard=get_main_keyboard(is_admin))
        return
    if msg == "🗓 На неделю":
        group = get_user_group(user_id)
        if group:
            today = datetime.now()
            lines = []
            for i in range(7):
                d = today + timedelta(days=i)
                text = get_schedule_text(group, d, SCHEDULE_FOLDER)
                if text:
                    lines.append(text)
            send_text(vk, user_id, "\n\n".join(lines), keyboard=get_main_keyboard(is_admin))
        else:
            send_text(vk, user_id, "Вы не подписаны.", keyboard=get_main_keyboard(is_admin))
        return

    if msg == "📅 Тип недели":
        try:
            with open("weeks.json", "r", encoding="utf-8") as f:
                weeks = json.load(f)
        except Exception as e:
            send_text(vk, user_id, "❌ Не удалось загрузить данные о неделях.")
            return
        lines = ["📅 Типы недель на 2025-2026 учебный год:"]
        for w in weeks:
            start = w["start"]
            end = w["end"]
            typ = w["type"]
            start_dt = datetime.strptime(start, "%Y-%m-%d")
            end_dt = datetime.strptime(end, "%Y-%m-%d")
            start_str = start_dt.strftime("%d.%m.%Y")
            end_str = end_dt.strftime("%d.%m.%Y")
            typ_display = "Числитель" if typ == "числитель" else "Знаменатель"
            lines.append(f"{typ_display:<12} {start_str} – {end_str}")
        final_msg = "\n".join(lines)
        send_text(vk, user_id, final_msg, keyboard=get_main_keyboard(is_admin))
        return

    if msg == "⚙ Настройки":
        change_group_temp.pop(user_id, None)
        send_text(vk, user_id, "Настройки:", keyboard=get_settings_keyboard())
        return

    if msg == "❓ Как работает бот":
        send_text(vk, user_id, get_instruction_text(), keyboard=get_main_keyboard(is_admin))
        return

    if is_admin and msg == "🔧 Инструкция для администратора":
        send_text(vk, user_id, get_admin_instruction_text(), keyboard=get_main_keyboard(is_admin))
        return

    if msg == "⏰ Время рассылки":
        current = get_user_notify_time(user_id)
        send_text(vk, user_id, f"Текущее время: {current}\nВыберите новое:", keyboard=get_time_keyboard())
        return

    if msg == "✏️ Изменить группу":
        groups = get_all_groups_list()
        if not groups:
            send_text(vk, user_id, "Нет доступных групп.", keyboard=get_settings_keyboard())
            return
        cur = get_user_group(user_id)
        send_text(vk, user_id, f"Ваша текущая группа: {cur or 'нет'}\nВыберите новую:", keyboard=get_groups_keyboard("Сменить", groups))
        return

    if msg == "🚫 Отписаться от моей группы":
        if get_user_group(user_id):
            remove_subscription(user_id)
            remove_user_job(user_id)
            send_text(vk, user_id, "✅ Вы отписались от рассылки.", keyboard=get_main_keyboard(is_admin))
        else:
            send_text(vk, user_id, "Вы и так не подписаны.", keyboard=get_main_keyboard(is_admin))
        return

    if msg == "🔙 Главное меню":
        send_text(vk, user_id, "Главное меню:", keyboard=get_main_keyboard(is_admin))
        return

    if msg.startswith("Время "):
        new_time = msg[6:].strip()
        if new_time == "🔙 Назад":
            send_text(vk, user_id, "Настройки:", keyboard=get_settings_keyboard())
            return
        try:
            h, m = map(int, new_time.split(":"))
            if not (0 <= h <= 23 and 0 <= m <= 59):
                raise ValueError
        except:
            send_text(vk, user_id, "❌ Неверный формат. Используйте ЧЧ:ММ", keyboard=get_time_keyboard())
            return
        set_user_notify_time(user_id, new_time)
        if get_user_group(user_id):
            schedule_user_job(user_id)
        send_text(vk, user_id, f"✅ Время изменено на {new_time}.", keyboard=get_settings_keyboard())
        return

    if msg.startswith("Сменить на "):
        new_group_str = msg[10:].strip()
        if not new_group_str.isdigit():
            send_text(vk, user_id, f"⚠️ Неверный номер группы: {new_group_str}.", keyboard=get_settings_keyboard())
            return
        new_group_num = int(new_group_str)
        groups = get_all_groups_list()
        if new_group_num not in groups:
            send_text(vk, user_id, f"⚠️ Группа {new_group_str} не найдена.", keyboard=get_settings_keyboard())
            return
        old_group = get_user_group(user_id)
        change_group_temp[user_id] = new_group_str
        if old_group:
            confirm_text = f"Вы действительно хотите сменить группу с {old_group} на {new_group_str}?"
        else:
            confirm_text = f"Вы действительно хотите подписаться на группу {new_group_str}?"
        send_text(vk, user_id, confirm_text, keyboard=get_confirmation_keyboard(new_group_str))
        return

    if msg.startswith("✅ Да, сменить на "):
        new_group_str = msg[18:].strip()
        if not new_group_str.isdigit():
            send_text(vk, user_id, "❌ Ошибка: неверный номер группы.", keyboard=get_settings_keyboard())
            change_group_temp.pop(user_id, None)
            return
        if change_group_temp.get(user_id) != new_group_str:
            send_text(vk, user_id, "❌ Ошибка. Попробуйте снова.", keyboard=get_settings_keyboard())
            change_group_temp.pop(user_id, None)
            return
        groups = get_all_groups_list()
        if int(new_group_str) not in groups:
            send_text(vk, user_id, f"⚠️ Группа {new_group_str} не найдена.", keyboard=get_settings_keyboard())
            change_group_temp.pop(user_id, None)
            return
        add_subscription(user_id, new_group_str)
        schedule_user_job(user_id)
        send_text(vk, user_id, f"✅ Вы подписаны на {new_group_str}.", keyboard=get_main_keyboard(is_admin))
        text = get_schedule_text(new_group_str, datetime.now(), SCHEDULE_FOLDER)
        send_text(vk, user_id, text)
        change_group_temp.pop(user_id, None)
        return

    if msg == "❌ Нет":
        send_text(vk, user_id, "Действие отменено.", keyboard=get_settings_keyboard())
        change_group_temp.pop(user_id, None)
        return

    if msg.startswith("Подписка "):
        group = msg[9:].strip()
        if not group.isdigit():
            send_text(vk, user_id, f"⚠️ Неверный номер группы: {group}.", keyboard=get_main_keyboard(is_admin))
            return
        group_num = int(group)
        groups = get_all_groups_list()
        if group_num not in groups:
            send_text(vk, user_id, f"⚠️ Группа {group} не найдена.", keyboard=get_main_keyboard(is_admin))
            return
        add_subscription(user_id, group)
        schedule_user_job(user_id)
        send_text(vk, user_id, f"✅ Вы подписаны на {group}.", keyboard=get_main_keyboard(is_admin))
        text = get_schedule_text(group, datetime.now(), SCHEDULE_FOLDER)
        send_text(vk, user_id, text)
        return

    if msg == "🔙 Назад":
        send_text(vk, user_id, "Главное меню:", keyboard=get_main_keyboard(is_admin))
        return

    send_text(vk, user_id, "Пожалуйста, используйте кнопки меню.", keyboard=get_main_keyboard(is_admin))

def main():
    global _vk
    init_db()
    os.makedirs(SCHEDULE_FOLDER, exist_ok=True)

    vk_session = vk_api.VkApi(token=TOKEN)
    vk = vk_session.get_api()
    _vk = vk

    longpoll = VkLongPoll(vk_session, group_id=GROUP_ID)

    scheduler.start()
    restore_jobs_from_db()
    logger.info("Бот запущен. Используйте кнопки меню. Задачи планировщика восстановлены.")

    try:
        for event in longpoll.listen():
            if event.type == VkEventType.MESSAGE_NEW and event.to_me:
                logger.info(f"Сообщение от {event.user_id}: {event.text}")
                handle_user_command(vk, event)
    except KeyboardInterrupt:
        logger.info("Остановка")
    finally:
        scheduler.shutdown()

if __name__ == "__main__":
    main()
