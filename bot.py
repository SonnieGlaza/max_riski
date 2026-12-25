import os

import re
import json
import asyncio
import logging
import io
import csv
import psycopg2
from psycopg2.extras import RealDictCursor
import aiohttp
import ssl
import certifi
import time
import difflib
import tempfile
from datetime import datetime, date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

logging.basicConfig(level=logging.DEBUG, format="%(asctime)s [MAX] %(levelname)s %(message)s")
log = logging.getLogger("max_bot")

try:
    import work_import
except ImportError:
    work_import = None
    log.warning("work_import.py не найден: /работа отключена")


# ================= НАСТРОЙКИ =================
MAX_TOKEN = os.getenv("MAX_TOKEN", "")
ADMIN_IDS = set(map(int, os.getenv("ADMIN_IDS", "").split(","))) if os.getenv("ADMIN_IDS") else set()
DATABASE_URL = os.getenv("DATABASE_URL", "")
BASE_URL = "https://platform-api2.max.ru"

if not MAX_TOKEN or not DATABASE_URL:
    raise ValueError("Не заданы MAX_TOKEN или DATABASE_URL")

PHONE_PATTERN = re.compile(r'^(\+7|7|8)?[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}$')
EMAIL_PATTERN = re.compile(r'^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$')
NAME_PATTERN = re.compile(r"^[а-яёА-ЯЁa-zA-Z]+(?:['\-][а-яёА-ЯЁa-zA-Z]+)*$")

def format_numbered_list(items, start_from=1, truncate=True):
    lines = []
    for i, item in enumerate(items, start=start_from):
        if truncate and len(item) > 80:
            item = item[:77] + "…"
        lines.append(f"{i} — {item}")
    return "\n".join(lines)

def to_db_id(chat_id):
    return -abs(int(chat_id))

# ----------------- БАЗА ДАННЫХ -----------------
def get_db():
    return psycopg2.connect(DATABASE_URL)

def init_db():
    conn = get_db()
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS answers (
            user_id BIGINT PRIMARY KEY,
            fio TEXT, institution TEXT, specialty TEXT, study_group TEXT,
            course TEXT, form_of_study TEXT, contacts TEXT,
            employment_status TEXT, target_contract TEXT, experience TEXT,
            practice_eval TEXT, events TEXT, resume_status TEXT,
            interview_training TEXT, special_status TEXT, military TEXT,
            maternity TEXT, graduate TEXT, post_plans TEXT, help_needed TEXT
        )
    """)
    c.execute("ALTER TABLE answers ADD COLUMN IF NOT EXISTS consent_status BOOLEAN DEFAULT FALSE")
    c.execute("ALTER TABLE answers ADD COLUMN IF NOT EXISTS created_at TIMESTAMP")
    c.execute("ALTER TABLE progress ADD COLUMN IF NOT EXISTS started_at TIMESTAMP")
    c.execute("""
        CREATE TABLE IF NOT EXISTS progress (
            user_id BIGINT PRIMARY KEY,
            step_index INTEGER DEFAULT 0,
            uni_page INTEGER DEFAULT 0,
            started INTEGER DEFAULT 0
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS outreach_actions (
            id SERIAL PRIMARY KEY,
            user_id BIGINT,
            city TEXT,
            channel TEXT,
            action TEXT,
            created_at TIMESTAMP DEFAULT now()
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS work_services (
            user_id BIGINT PRIMARY KEY,
            pkr_plan TEXT, pkr_any TEXT, pkr_full TEXT,
            internship TEXT, practice TEXT, target_education TEXT,
            updated_at TIMESTAMP DEFAULT now()
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS work_import_drafts (
            admin_id BIGINT PRIMARY KEY,
            source TEXT,
            payload TEXT,
            created_at TIMESTAMP DEFAULT now()
        )
    """)
    conn.commit()
    conn.close()

def get_progress(db_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT step_index, uni_page, started FROM progress WHERE user_id=%s", (db_id,))
    row = c.fetchone()
    conn.close()
    return (row[0], row[1], row[2]) if row else (0, 0, 0)

def set_progress(db_id, step_index, uni_page=0, started=1):
    conn = get_db()
    c = conn.cursor()
    if started == 1:
        c.execute(
            "INSERT INTO progress (user_id, step_index, uni_page, started, started_at) "
            "VALUES (%s,%s,%s,%s,%s) "
            "ON CONFLICT (user_id) DO UPDATE SET step_index=%s, uni_page=%s, started=%s, "
            "started_at=COALESCE(progress.started_at, EXCLUDED.started_at)",
            (db_id, step_index, uni_page, started, datetime.now(),
             step_index, uni_page, started)
        )
    else:
        c.execute(
            "INSERT INTO progress (user_id, step_index, uni_page, started) "
            "VALUES (%s,%s,%s,%s) "
            "ON CONFLICT (user_id) DO UPDATE SET step_index=%s, uni_page=%s, started=%s",
            (db_id, step_index, uni_page, started, step_index, uni_page, started)
        )
    conn.commit()
    conn.close()

def save_answer(db_id, field, value):
    cols = ["fio","institution","specialty","study_group","course","form_of_study",
            "contacts","employment_status","target_contract","experience",
            "practice_eval","events","resume_status","interview_training",
            "special_status","military","maternity","graduate","post_plans","help_needed"]
    if field not in cols:
        return
    conn = get_db()
    c = conn.cursor()
    c.execute("INSERT INTO answers (user_id) VALUES (%s) ON CONFLICT (user_id) DO NOTHING", (db_id,))
    c.execute(f"UPDATE answers SET {field}=%s WHERE user_id=%s", (value, db_id))
    conn.commit()
    conn.close()

def check_answered(db_id, step_key):
    conn = get_db()
    c = conn.cursor()
    if step_key == "consent":
        c.execute("SELECT consent_status FROM answers WHERE user_id=%s", (db_id,))
        row = c.fetchone()
        conn.close()
        return row is not None and row[0] is True
    elif step_key == "fio":
        c.execute("SELECT fio FROM answers WHERE user_id=%s", (db_id,))
        row = c.fetchone()
        conn.close()
        return row is not None and row[0]
    else:
        field = STEP_TO_DB.get(step_key, step_key)
        c.execute(f"SELECT {field} FROM answers WHERE user_id=%s", (db_id,))
        row = c.fetchone()
        conn.close()
        return row is not None and row[0]

# ----------------- ВУЗы -----------------
UNIVERSITIES = [
    "БПОУ УР «Воткинский промышленный техникум»",
    "БПОУ УР «Воткинский музыкально-педагогический колледж имени П.И. Чайковского»",
    "БПОУ УР «Воткинский машиностроительный техникум имени В.Г.Садовникова»",
    "АПОУ УР «Глазовский аграрно-промышленный техникум»",
    "БПОУ УР «Глазовский технический колледж»",
    "БПОУ «Дебесский политехникум»",
    "Филиал БПОУ УР «Дебесский политехникум» п. Кез",
    "БПОУР «Игринский политехнический техникум»",
    "БПОУ УР «Ижевский торгово-экономический техникум»",
    "БПОУ УР «Ижевский монтажный техникум»",
    "БПОУ «Ижевский агростроительный техникум»",
    "ЧПОО «Нефтяной техникум»",
    "БПОУ УР «Ижевский политехнический колледж»",
    "БПОУ УР «Ижевский промышленно-экономический колледж»",
    "Филиал АПОУ УР Ижевский промышленно-экономический колледж в г.Можга",
    "БПОУ УР «Ижевский машиностроительный техникум им. С.Н. Борина»",
    "Камбарский Машиностроительный Колледж (филиал)",
    "БПОУ УР «Радиомеханический техникум имени В.А. Шутова»",
    "АПОУ УР «Экономико-технологический колледж»",
    "БПОУ УР «Асановский аграрно-технический техникум»",
    "АПОУ УР «Топливно-энергетический колледж»",
    "БПОУ УР «Ижевский техникум индустрии питания»",
    "КПОУ УР «Удмуртский республиканский колледж культуры»",
    "АНПОО «Международный Восточно-Европейский колледж»",
    "АПОУ УР «Техникум радиоэлектроники и информационных технологий им. А.В. Воскресенского»",
    "АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
    "Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной, Глазовский филиал",
    "Сарапульский филиал АПОУ УР Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной",
    "Можгинский филиал АПОУ УР Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной",
    "Воткинский филиал АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
    "ПОЧУ «Ижевский техникум экономики, управления и права Удмуртпотребсоюза»",
    "АНПОО СПО «Ижевский финансово-юридический колледж»",
    "БПОУ УР «Удмуртский республиканский социально-педагогический колледж»",
    "АПОУ УР «Строительный техникум»",
    "ФГБОУ ВО «Ижевская государственная медицинская академия»",
    "КПОУ УР «Республиканский музыкальный колледж»",
    "БПОУ УР «Ижевский промышленно-экономический колледж» в г. Можга",
    "БПОУ УР «Можгинский педагогический колледж имени Т.К. Борисова»",
    "БПОУ УР «Можгинский агропромышленный колледж»",
    "БПОУ УР «Сарапульский политехнический техникум»",
    "БПОУ УР «Сарапульский многопрофильный колледж»",
    "БПОУ УР «Сарапульский колледж социально-педагогических технологий и сервиса»",
    "БПОУ УР «Сюмсинский техникум лесного и сельского хозяйства»",
    "БПОУ УР «Увинский профессиональный колледж»",
    "БПОУ УР «Ярский политехникум»",
    "ФГБОУ ВО «Приволжский государственный университет путей сообщения»",
    "БПОУ УР «Ижевский индустриальный техникум имени Евгения Фёдоровича Драгунова»",
    "БПОУ УР «Глазовский политехнический колледж»",
    "Ижевский институт (филиал) ВГУЮ (РПА Минюста России)",
    "ФГБОУ ВО «Удмуртский государственный университет»",
    "ФГБОУ ВО «Удмуртский государственный университет» филиал в г.Воткинске",
    "ФГБОУ ВО «Удмуртский государственный аграрный университет»",
    "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова»",
    "Камбарский филиал ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова»",
    "Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
    "БПОУ УР «Ижевский автотранспортный техникум»",
    "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет имени В. Г. Короленко»",
    "Сарапульский техникум машиностроения и информационных технологий",
]
ITEMS_PER_PAGE = 10

# ----------------- РАЙОНЫ УДМУРТИИ -----------------
DISTRICTS_UNIVERSITIES = {
    "Ижевск": [
        "БПОУ УР «Ижевский торгово-экономический техникум»",
        "БПОУ УР «Ижевский монтажный техникум»",
        "БПОУ «Ижевский агростроительный техникум»",
        "ЧПОО «Нефтяной техникум»",
        "БПОУ УР «Ижевский политехнический колледж»",
        "БПОУ УР «Ижевский промышленно-экономический колледж»",
        "БПОУ УР «Ижевский машиностроительный техникум им. С.Н. Борина»",
        "БПОУ УР «Радиомеханический техникум имени В.А. Шутова»",
        "АПОУ УР «Экономико-технологический колледж»",
        "АПОУ УР «Топливно-энергетический колледж»",
        "БПОУ УР «Ижевский техникум индустрии питания»",
        "КПОУ УР «Удмуртский республиканский колледж культуры»",
        "АНПОО «Международный Восточно-Европейский колледж»",
        "АПОУ УР «Техникум радиоэлектроники и информационных технологий им. А.В. Воскресенского»",
        "АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
        "ПОЧУ «Ижевский техникум экономики, управления и права Удмуртпотребсоюза»",
        "АНПОО СПО «Ижевский финансово-юридический колледж»",
        "БПОУ УР «Удмуртский республиканский социально-педагогический колледж»",
        "АПОУ УР «Строительный техникум»",
        "ФГБОУ ВО «Ижевская государственная медицинская академия»",
        "КПОУ УР «Республиканский музыкальный колледж»",
        "ФГБОУ ВО «Приволжский государственный университет путей сообщения»",
        "БПОУ УР «Ижевский индустриальный техникум имени Евгения Фёдоровича Драгунова»",
        "Министерство юстиции Российской Федерации",
        "ФГБОУ ВО «Удмуртский государственный университет»",
        "ФГБОУ ВО «Удмуртский государственный аграрный университет»",
        "Министерство юстиции Российской Федерации",
        "Ижевский институт (филиал) ВГУЮ (РПА Минюста России)",
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова»",
        "БПОУ УР «Ижевский автотранспортный техникум»",
    ],
    "Воткинск": [
        "БПОУ УР «Воткинский промышленный техникум»",
        "БПОУ УР «Воткинский музыкально-педагогический колледж имени П.И. Чайковского»",
        "ФГБОУ ВО «Удмуртский государственный университет» филиал в г.Воткинске",
        "Воткинский филиал АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
        "БПОУ УР «Воткинский машиностроительный техникум имени В.Г.Садовникова»",
    ],
    "Глазов": [
        "АПОУ УР «Глазовский аграрно-промышленный техникум»",
        "БПОУ УР «Глазовский технический колледж»",
        "БПОУ УР «Глазовский политехнический колледж»",
        "Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной, Глазовский филиал",
        "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет имени В. Г. Корененко»",
        "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет имени В. Г. Короленко»",
        "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет имени В. Г. Корененко»",
    ],
    "Можга": [
        "БПОУ УР «Ижевский промышленно-экономический колледж» в г. Можга",
        "БПОУ УР «Можгинский педагогический колледж имени Т.К. Борисова»",
        "Филиал АПОУ УР Ижевский промышленно-экономический колледж в г.Можга",
        "Можгинский филиал АПОУ УР Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной",
        "БПОУ УР «Можгинский агропромышленный колледж»",
    ],
    "Сарапул": [
        "БПОУ УР «Сарапульский политехнический техникум»",
        "БПОУ УР «Сарапульский многопрофильный колледж»",
        "Сарапульский филиал АПОУ УР Республиканский медицинский колледж имени Героя Советского Союза Ф.А. Пушиной",
        "БПОУ УР «Сарапульский колледж социально-педагогических технологий и сервиса»",
        "Сарапульский техникум машиностроения и информационных технологий",
    ],
    "Алнаши": [
        "БПОУ УР «Асановский аграрно-технический техникум»",
    ],
    "Дебесы": [
        "БПОУ «Дебесский политехникум»",
    ],
    "Игра": [
        "БПОУР «Игринский политехнический техникум»",
    ],
    "Сюмси": [
        "БПОУ УР «Сюмсинский техникум лесного и сельского хозяйства»",
    ],
    "Кез": [
        "Филиал БПОУ УР «Дебесский политехникум» п. Кез",
    ],
    "Камбарка": [
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» Камбарский филиал",
        "Камбарский Машиностроительный Колледж (филиал)",
        "Камбарский филиал ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова»Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» Камбарский филиалГлазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» Камбарский филиалГлазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        "Камбарский филиал ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова»",
    ],
    "Ува": [
        "БПОУ УР «Увинский профессиональный колледж»",
    ],
    "Яр": [
        "БПОУ УР «Ярский политехникум»",
    ],
}

INSTITUTION_TO_DISTRICT = {}
for _district, _unis in DISTRICTS_UNIVERSITIES.items():
    for _uni in _unis:
        INSTITUTION_TO_DISTRICT[_uni] = _district

# ----------------- ШАГИ АНКЕТЫ -----------------
STEPS = [
    "fio", "consent", "institution", "specialty", "study_group",
    "course", "form_of_study", "contacts",
    "employment_status", "target_contract", "experience",
    "practice_eval", "events", "resume_status",
    "interview_training", "special_status", "military",
    "maternity", "graduate", "post_plans", "help_needed"
]
STEP_TO_DB = {s: s for s in STEPS}

QUESTIONS = {
    "fio": "Пожалуйста, укажите ваши фамилию, имя и отчество полностью:",
    "consent": (
        "Я, {fio}, на основании статей 9, 11 Федерального закона от 27 июля 2006 г. N 152-ФЗ "
        "\"О персональных данных\" в целях моей профессиональной ориентации даю свое согласие "
        "казенному учреждению Удмуртской Республики «Республиканский центр занятости населения» "
        "на автоматизированную, а также без использования средств автоматизации обработку своих "
        "персональных данных, включая сбор, систематизацию, накопление, хранение, уточнение "
        "(обновление, изменение), использование, обезличивание, блокирование, уничтожение "
        "персональных данных о моих фамилии, имени, отчестве, номере телефона, адресе электронной почты.\n\n"
        "Настоящее согласие действует в течение 1 года с даты анкетирования.\n\n"
        "Пожалуйста, подтвердите согласие, нажав кнопку ниже:"
    ),
    "institution": "Выберите ваше учебное заведение из списка (используйте «далее» / «назад» для пролистывания):",
    "specialty": "Укажите вашу специальность обучения:",
    "study_group": "Укажите номер вашей учебной группы:",
    "course": "Выберите ваш курс обучения:",
    "form_of_study": "Выберите форму обучения:",
    "contacts": "Укажите контактные данные — телефон или e-mail (например: +79991234567 или student@mail.ru):",
    "employment_status": "Ваш статус занятости прямо сейчас. Выберите один вариант, указав его номер:",
    "target_contract": "Есть ли у вас заключённый договор о целевом обучении с работодателем?",
    "experience": "Есть ли у вас опыт работы или оплачиваемой стажировки по основной или близкой к ней специальности?",
    "practice_eval": "Как вы в целом оцениваете результаты своих производственных практик у работодателей по специальности обучения?",
    "events": (
        "Участвовали ли вы в течение обучения в мероприятиях, которые помогают познакомиться с работодателями "
        "(ярмарки вакансий, дни карьеры, профтуры на предприятия, встречи с работодателями и т.д.)?"
    ),
    "resume_status": "Наличие резюме для поиска работы:",
    "interview_training": "Проходили ли вы занятия или тренинги по навыкам прохождения собеседования?",
    "special_status": "Есть ли у вас особый статус или жизненные обстоятельства?",
    "military": (
        "Планируется ли в отношении вас призыв на военную службу в ближайшее время "
        "(после окончания текущего года обучения)?"
    ),
    "maternity": (
        "Планируете ли вы уходить в отпуск по уходу за ребёнком "
        "в период обучения или сразу после окончания обучения (или продолжать уже начатый отпуск)?"
    ),
    "graduate": "Являетесь ли вы студентом выпускного курса (оканчиваете программу в текущем учебном году)?",
    "post_plans": "Ваши планы после выпуска. Выберите один или несколько вариантов, указав их номера через запятую (например: 1, 3):",
    "help_needed": "Какую помощь от Кадрового центра «Работа России» вы бы считали наиболее полезной? Выберите все подходящие варианты, указав их номера через запятую (например: 1, 2, 4):"
}

OPTIONS = {
    "consent": ["Да, я согласен(на)", "Нет, я не согласен(на)"],
    "course": ["1 курс", "2 курс", "3 курс", "4 курс", "5 курс"],
    "form_of_study": ["очная", "очно-заочная", "заочная"],
    "employment_status": [
        "Работаю по трудовому договору (в том числе по совместительству)",
        "Работаю по гражданско-правовому договору (договор подряда, услуг и т.п.)",
        "Являюсь самозанятым / ИП / учредителем юрлица",
        "Прохожу оплачиваемую стажировку / практику у работодателя",
        "Работаю временно (разовые подработки), не по специальности обучения",
        "Ничего из вышеперечисленного"
    ],
    "target_contract": ["да, договор о целевом обучении заключён", "нет, договора о целевом обучении нет"],
    "experience": [
        "да, есть опыт работы / оплачиваемой стажировки по основной или близкой специальности",
        "есть опыт работы только вне специальности обучения",
        "нет, опыта работы и оплачиваемых стажировок пока не было"
    ],
    "practice_eval": [
        "скорее доволен(льна) или полностью доволен(льна)",
        "скорее не доволен(льна) / совсем не доволен(льна) результатами практик",
        "нет, опыта работы и оплачиваемых стажировок пока не было"
    ],
    "events": [
        "да, за последний год участвовал(а) хотя бы в одном таком мероприятии",
        "участвовал(а), но более года назад",
        "нет, ещё ни разу не участвовал(а)"
    ],
    "resume_status": [
        "есть актуальное резюме, которым я пользуюсь или готов(а) пользоваться",
        "резюме есть, но оно устарело / резюме нет, я его не составлял(а)"
    ],
    "interview_training": ["да, проходил(а) одно или несколько таких мероприятий", "пока не проходил(а)"],
    "special_status": [
        "да, имею группу инвалидности",
        "отношусь к категории детей-сирот и детей, оставшихся без попечения родителей",
        "планирую переезд в другой регион / страну после окончания обучения",
        "ничего из вышеперечисленного"
    ],
    "military": ["да, планируется призыв", "нет / не подлежу призыву / вопрос уже решён (служба пройдена и др.)"],
    "maternity": ["да, планирую", "пока не планирую"],
    "graduate": ["да, я учусь на выпускном курсе", "нет, я не на выпускном курсе"],
    "post_plans": [
        "У меня есть подписанный трудовой договор (или договор на целевое обучение)",
        "Есть устная договорённость с работодателем, но без подписанных документов",
        "Прохожу стажировку",
        "Планирую организовать своё дело (самозанятость / ИП / учредитель юрлица)",
        "Планирую продолжить обучение (магистратура / аспирантура и пр.)",
        "Сейчас ищу работу",
        "Пока нет планов"
    ],
    "help_needed": [
        "Подбор актуальных вакансий с учётом специальности",
        "Тренинги по составлению резюме, подготовке к собеседованиям, сопроводительных писем",
        "Профтур-экскурсии на предприятия",
        "Подбор оплачиваемой стажировки",
        "Подбор работодателя для практики",
        "Заключение договора с работодателем на целевое обучение",
        "Помощь с ЕЦП «Работа России»",
        "Другое (укажите)"
    ]
}
MULTI_STEPS = ["post_plans", "help_needed"]

MESSAGES = {
    "welcome": (
        "👋 Здравствуйте!\n\n"
        "Я задам несколько коротких вопросов о вашем обучении и занятости. "
        "Это займёт примерно 5–7 минут. По итогу анкетирования кадровый центр "
        "«Работа России» поможет Вам в прохождении тестирования на определение "
        "склонностей к профессиям, в составлении грамотного резюме, "
        "а также в подборе подходящих вакансий.\n\n"
        "Нажмите кнопку «Начать анкету», чтобы приступить."
    ),
    "invalid_contact": (
        "Не удалось распознать контакт. Пожалуйста, введите:\n\n"
        "• Номер телефона в формате +79991234567 или 89991234567\n"
        "или\n"
        "• Адрес электронной почты в формате example@mail.ru"
    ),
    "invalid_number": "Пожалуйста, введите номер от 1 до {}.",
    "invalid_multi": "Пожалуйста, укажите номера вариантов через запятую (например: 1, 3, 5). Проверьте, что номера от 1 до {}.",
    "no_data": "Пока нет собранных анкет для выгрузки.",
    "no_data_today": "Сегодня пока нет новых анкет для выгрузки.",
    "no_data_report": "Пока нет собранных анкет для отчёта.",
    "no_data_report_today": "Сегодня пока нет новых анкет для отчёта.",
    "admin_only": "Эта команда доступна только администраторам.",
    "finished": (
        "✅ Спасибо! Анкета заполнена.\n\n"
        "Предоставленная вами информация позволит нам детально проанализировать ситуацию "
        "и предложить оптимальное решение.\n\n"
        "Если хотите пройти анкету заново — нажмите кнопку ниже."
    ),
    "already_finished": (
        "✅ Вы уже заполнили анкету ранее. Если хотите пройти заново — нажмите кнопку ниже."
    )
}

EXPORT_HEADERS = {
    "user_id": "ID пользователя", "fio": "ФИО", "institution": "Учебное заведение",
    "specialty": "Специальность", "study_group": "Учебная группа", "course": "Курс",
    "form_of_study": "Форма обучения", "contacts": "Контакты",
    "employment_status": "Статус занятости", "target_contract": "Целевой договор",
    "experience": "Опыт работы", "practice_eval": "Оценка практик",
    "events": "Участие в мероприятиях", "resume_status": "Наличие резюме",
    "interview_training": "Тренинги по собеседованию", "special_status": "Особый статус",
    "military": "Призыв на военную службу", "maternity": "Отпуск по уходу за ребёнком",
    "graduate": "Выпускной курс", "post_plans": "Планы после выпуска",
    "help_needed": "Нужная помощь",
    "consent_status": "Согласие на обработку ПД",
    "created_at": "Дата заполнения",
}

# ----------------- КЛАВИАТУРЫ -----------------
def make_keyboard(kb_type):
    if kb_type == "start":
        return [{"type": "inline_keyboard", "payload": {"buttons": [[{"type": "message", "text": "Начать анкету"}]]}}]
    if kb_type == "restart":
        return [{"type": "inline_keyboard", "payload": {"buttons": [[{"type": "message", "text": "🔄 Пройти заново"}]]}}]
    return None

# ----------------- HTTP КЛИЕНТ MAX API -----------------
async def api_send_message(session, chat_id, text, attachments=None, user_id=None):
    url = f"{BASE_URL}/messages"
    params = {}
    if user_id:
        params["user_id"] = user_id
    else:
        params["chat_id"] = chat_id
    headers = {"Authorization": MAX_TOKEN, "Content-Type": "application/json"}

    MAX_TEXT = 4000
    chunks = [text]
    if len(text) > MAX_TEXT:
        chunks = []
        remaining = text
        while remaining:
            if len(remaining) <= MAX_TEXT:
                chunks.append(remaining)
                break
            split_pos = remaining.rfind("\n", 0, MAX_TEXT)
            if split_pos == -1:
                split_pos = MAX_TEXT
            chunks.append(remaining[:split_pos])
            remaining = remaining[split_pos:].lstrip("\n")

    async def _post_once(body, prms):
        """Одна попытка POST /messages. Возвращает (status, resp_text)."""
        async with session.post(url, params=prms, headers=headers, json=body) as resp:
            return resp.status, await resp.text()

    for i, chunk in enumerate(chunks):
        body = {"text": chunk}
        has_att = bool(attachments) and i == len(chunks) - 1
        if has_att:
            body["attachments"] = attachments
        try:
            status, resp_text = await _post_once(body, params)
            # MAX обрабатывает вложение асинхронно — ждём готовности
            if has_att and status != 200 and "attachment" in resp_text and "not" in resp_text:
                for attempt in range(1, 6):
                    delay = 2.0 * attempt
                    log.info("Вложение ещё не готово, ждём %.1f c (попытка %d)", delay, attempt)
                    await asyncio.sleep(delay)
                    status, resp_text = await _post_once(body, params)
                    if status == 200 or not ("attachment" in resp_text and "not" in resp_text):
                        break
            if status != 200:
                log.error("POST /messages -> %s: %s", status, resp_text)
                if not user_id and "chat_id" in params and not has_att:
                    log.info("Пробую отправить через user_id=%s", chat_id)
                    status, resp_text = await _post_once(body, {"user_id": chat_id})
                    if status != 200:
                        log.error("POST /messages (user_id) -> %s: %s", status, resp_text)
                    else:
                        log.debug("Отправлено через user_id")
            else:
                log.debug("Сообщение отправлено, status=%s", status)
        except Exception as e:
            log.error("Ошибка отправки: %s", e)
        if len(chunks) > 1:
            await asyncio.sleep(0.5)


async def api_get_updates(session, marker=None):
    params = {"limit": 100, "timeout": 30}
    if marker is not None:
        params["marker"] = marker
    headers = {"Authorization": MAX_TOKEN}
    async with session.get(f"{BASE_URL}/updates", params=params, headers=headers, timeout=aiohttp.ClientTimeout(total=95)) as resp:
        resp_text = await resp.text()
        if resp.status != 200:
            log.error("GET /updates -> %s: %s", resp.status, resp_text)
            return {"updates": [], "marker": marker}
        return json.loads(resp_text)

async def api_get_bot_info(session):
    """Получает информацию о боте — нужен user_id чтобы отличать свои сообщения от пользовательских."""
    headers = {"Authorization": MAX_TOKEN}
    try:
        async with session.get(f"{BASE_URL}/me", headers=headers) as resp:
            if resp.status == 200:
                data = await resp.json()
                bot_user_id = data.get("user_id")
                log.info("Bot user_id: %s, name: %s", bot_user_id, data.get("name"))
                return bot_user_id
            else:
                log.error("GET /me -> %s: %s", resp.status, await resp.text())
    except Exception as e:
        log.error("Ошибка GET /me: %s", e)
    return None

async def api_get_chat_messages(session, chat_id, count=5):
    """Получает последние сообщения из чата. Возвращает массив (новые первыми)."""
    headers = {"Authorization": MAX_TOKEN}
    params = {"chat_id": chat_id, "count": count}
    try:
        async with session.get(f"{BASE_URL}/messages", params=params, headers=headers) as resp:
            if resp.status == 200:
                data = await resp.json()
                return data.get("messages", [])
            else:
                log.debug("GET /messages chat_id=%s -> %s", chat_id, resp.status)
                return []
    except Exception as e:
        log.debug("Ошибка GET /messages: %s", e)
        return []

async def api_delete_webhook(session):
    headers = {"Authorization": MAX_TOKEN}
    try:
        async with session.delete(f"{BASE_URL}/subscriptions", headers=headers) as resp:
            log.info("DELETE /subscriptions -> %s", resp.status)
    except Exception as e:
        log.warning("delete_webhook: %s", e)

async def api_upload_file(session, file_path, filename):
    """Двухшаговая загрузка файла в MAX API.
    Шаг 1: POST /uploads?type=file (без тела) -> {"url": ..., "token": ...}
    Шаг 2: POST <url> с multipart-полем "data" -> подтверждение загрузки.
    Возвращает dict с токеном вложения в поле "token"."""
    headers = {"Authorization": MAX_TOKEN}

    # Шаг 1: получаем upload URL
    async with session.post(f"{BASE_URL}/uploads?type=file", headers=headers) as resp:
        meta = await resp.json()
        log.info("Upload meta: %s", meta)
    upload_url = meta.get("url") if isinstance(meta, dict) else None
    if not upload_url:
        raise Exception(f"Нет url в ответе /uploads: {meta}")

    # Шаг 2: загружаем файл на выданный URL в поле "data"
    with open(file_path, "rb") as f:
        form = aiohttp.FormData()
        form.add_field("data", f, filename=filename)
        async with session.post(upload_url, data=form) as resp:
            body_text = await resp.text()
            log.info("Upload result (%s): %s", resp.status, body_text[:1000])
            try:
                result = await resp.json(content_type=None)
            except Exception:
                result = {}

    token = None
    if isinstance(result, dict):
        token = result.get("token")
        if not token and isinstance(result.get("file"), dict):
            token = result["file"].get("token")
    if not token and isinstance(meta, dict):
        token = meta.get("token")
    if not token:
        raise Exception(f"Нет token в ответе загрузки: {result or body_text[:500]}")

    out = dict(result) if isinstance(result, dict) else {}
    out["token"] = token
    return out

# ----------------- ОТПРАВКА СООБЩЕНИЙ -----------------
async def send_message(session, chat_id, message, keyboard_type=None, user_id=None):
    attachments = make_keyboard(keyboard_type)
    await api_send_message(session, chat_id, message, attachments, user_id)

# ----------------- ВОПРОСЫ -----------------
async def ask_university_page(session, chat_id, db_id, page, user_id=None):
    start = page * ITEMS_PER_PAGE
    end = min(start + ITEMS_PER_PAGE, len(UNIVERSITIES))
    items = UNIVERSITIES[start:end]
    list_text = format_numbered_list(items, start_from=start + 1, truncate=True)
    nav = []
    if page > 0:
        nav.append("«назад» — предыдущая страница")
    if end < len(UNIVERSITIES):
        nav.append("«далее» — следующая страница")
    nav_text = "\n".join(nav) if nav else ""
    message = f"{QUESTIONS['institution']}\n\n{list_text}"
    if nav_text:
        message += f"\n\n{nav_text}"
    message += "\n\nВведите номер вашего учебного заведения."
    await send_message(session, chat_id, message, user_id=user_id)

async def ask_step(session, chat_id, db_id, step_key, uni_page=0, user_id=None):
    if step_key == "institution":
        await ask_university_page(session, chat_id, db_id, uni_page, user_id)
    elif step_key == "consent":
        conn = get_db()
        c = conn.cursor()
        c.execute("SELECT fio FROM answers WHERE user_id=%s", (db_id,))
        row = c.fetchone()
        conn.close()
        fio_text = row[0] if row and row[0] else "[ФИО не указано]"
        message = QUESTIONS["consent"].format(fio=fio_text)
        opts = OPTIONS["consent"]
        list_text = format_numbered_list(opts, truncate=False)
        hint = "Напишите номер выбранного варианта (1 или 2)."
        await send_message(session, chat_id, f"{message}\n\n{list_text}\n\n{hint}", user_id=user_id)
    elif step_key in OPTIONS:
        opts = OPTIONS[step_key]
        list_text = format_numbered_list(opts, truncate=False)
        if step_key in MULTI_STEPS:
            hint = "Напишите номера выбранных вариантов через запятую (например: 1, 3)."
        else:
            hint = "Напишите номер выбранного варианта (например: 1)."
        message = f"{QUESTIONS[step_key]}\n\n{list_text}\n\n{hint}"
        await send_message(session, chat_id, message, user_id=user_id)
    else:
        await send_message(session, chat_id, QUESTIONS[step_key], user_id=user_id)

async def advance_step(session, chat_id, db_id, step_index, user_id=None):
    next_idx = step_index + 1
    if next_idx >= len(STEPS):
        conn = get_db()
        c = conn.cursor()
        c.execute(
            "UPDATE answers SET created_at=%s WHERE user_id=%s",
            (datetime.now(), db_id)
        )
        conn.commit()
        conn.close()

        set_progress(db_id, next_idx, 0, 2)
        await send_message(session, chat_id, MESSAGES["finished"], keyboard_type="restart", user_id=user_id)
    else:
        set_progress(db_id, next_idx, 0, 1)
        await ask_step(session, chat_id, db_id, STEPS[next_idx], user_id=user_id)

# ----------------- ПАРСИНГ -----------------
def validate_contact(text):
    text = text.strip()
    if PHONE_PATTERN.match(text):
        digits = re.sub(r'\D', '', text)
        if len(digits) == 11 and digits.startswith('8'):
            digits = '7' + digits[1:]
        elif len(digits) == 10:
            digits = '7' + digits
        if len(digits) == 11:
            return True, '+7' + digits[-10:]
    if EMAIL_PATTERN.match(text):
        return True, text.lower()
    return False, None

def parse_single_number(text, max_val):
    text = text.strip()
    if text.isdigit():
        n = int(text)
        if 1 <= n <= max_val:
            return n
    return None

def parse_multi_numbers(text, max_val):
    try:
        parts = [p.strip() for p in text.split(",") if p.strip()]
        nums = [int(p) for p in parts]
        if any(n < 1 or n > max_val for n in nums):
            return None
        return nums
    except ValueError:
        return None

# ----------------- ПОДСЧЁТ БАЛЛОВ -----------------
def calculate_scores(row):
    scores = {}

    emp = (row.get("employment_status") or "").lower()
    if "трудовому договору" in emp:
        scores["employment"] = 0
    elif any(k in emp for k in ["гражданско-правовому", "самозанят", "стажировк"]):
        scores["employment"] = 0
    elif "ничего из вышеперечисленного" in emp:
        scores["employment"] = 1
    elif "Работаю временно (разовые подработки), не по специальности обучения" in emp:
        scores ["employment"] = 1
        
    tc = (row.get("target_contract") or "").lower()
    if "да" in tc and "нет" not in tc:
        scores["target_contract"] = 0
    elif "нет" in tc:
        scores["target_contract"] = 2

    exp = (row.get("experience") or "").lower()
    if "да, есть опыт" in exp:
        scores["experience"] = 0
    elif "вне специальности" in exp:
        scores["experience"] = 3
    elif "нет, опыта" in exp:
        scores["experience"] = 3

    pe = (row.get("practice_eval") or "").lower()
    if "не доволен" in pe or "недоволен" in pe:
        scores["practice_eval"] = 2
    elif "доволен" in pe:
        scores["practice_eval"] = 0

    ev = (row.get("events") or "").lower()
    if "за последний год" in ev:
        scores["events"] = 0
    elif "более года назад" in ev or "ни разу" in ev:
        scores["events"] = 2

    rs = (row.get("resume_status") or "").lower()
    if "актуальное" in rs:
        scores["resume"] = 0
    elif "устарело" in rs or "не составлял" in rs:
        scores["resume"] = 1

    it = (row.get("interview_training") or "").lower()
    if "да" in it and "не проходил" not in it:
        scores["interview"] = 1
    elif "не проходил" in it:
        scores["interview"] = 0

    ss = (row.get("special_status") or "").lower()
    if "ничего из вышеперечисленного" in ss:
        scores["special_status"] = 0
    elif ss:
        scores["special_status"] = 1

    mil = (row.get("military") or "").lower()
    if "да, планируется" in mil:
        scores["military"] = 1
    elif "нет" in mil or "не подлежу" in mil:
        scores["military"] = 0

    total = sum(v for v in scores.values())
    return scores, total

# ----------------- ИСТОРИЯ РАБОТЫ (/работа) -----------------
DISTRICT_SERVICE_KEYS = ("pkr_plan", "pkr_any", "pkr_full", "internship", "practice", "target_education")
WORK_IMPORT_CHANNEL = "import"
WORK_IMPORT_COMMANDS = {"/работа", "/работы", "/работа_файл", "/загрузить_работы", "/импорт_работ"}
WORK_IMPORT_CONFIRM = {"загрузить", "загружай", "/загрузить", "подтверждаю", "да", "ок", "окей"}
WORK_IMPORT_CANCEL = {"отмена", "отменить", "/отмена", "нет", "cancel"}
WORK_IMPORT_MAX_FILE_MB = float(os.getenv("WORK_IMPORT_MAX_FILE_MB", "25"))
WORK_IMPORT_MAX_ROWS = int(os.getenv("WORK_IMPORT_MAX_ROWS", "5000"))
WORK_IMPORT_TEXT_LIMIT = 3800

def _outreach_actions_for_users(user_ids):
    user_ids = [u for u in user_ids if u is not None]
    if not user_ids:
        return {}
    conn = get_db()
    try:
        c = conn.cursor()
        c.execute("SELECT user_id, created_at, action FROM outreach_actions "
                  "WHERE user_id = ANY(%s) ORDER BY created_at ASC, id ASC", (user_ids,))
        rows = c.fetchall()
    except Exception:
        conn.rollback()
        return {}
    finally:
        conn.close()
    history = {}
    for uid, created, action in rows:
        when = created.strftime("%d.%m.%Y") if hasattr(created, "strftime") else str(created)
        history.setdefault(uid, []).append(f"{when} {action}")
    return history

def _work_services_for_users(user_ids):
    user_ids = [u for u in user_ids if u is not None]
    if not user_ids:
        return {}
    conn = get_db()
    try:
        c = conn.cursor(cursor_factory=RealDictCursor)
        c.execute("SELECT * FROM work_services WHERE user_id = ANY(%s)", (user_ids,))
        rows = c.fetchall()
    except Exception:
        conn.rollback()
        return {}
    finally:
        conn.close()
    out = {}
    for row in rows:
        p = {k: row.get(k) for k in DISTRICT_SERVICE_KEYS if str(row.get(k) or "").strip()}
        if p:
            out[row.get("user_id")] = p
    return out

def _yes_no_text(v):
    t = str(v or "").strip().casefold()
    if t.startswith("да"):
        return "да"
    if t.startswith("нет"):
        return "нет"
    return str(v or "").strip()

def _message_documents(attachments):
    docs = []
    for att in attachments or []:
        if not isinstance(att, dict):
            continue
        if att.get("type") == "file":
            p = att.get("payload") or att.get("file") or {}
            url = p.get("url") or p.get("download_url")
            docs.append({"url": url, "token": p.get("token"),
                         "filename": p.get("filename") or p.get("title") or "файл",
                         "size": p.get("size")})
    return docs

async def _download_max_document(session, doc):
    if doc.get("size") and float(doc["size"]) > WORK_IMPORT_MAX_FILE_MB * 1024 * 1024:
        raise RuntimeError(f"файл больше {WORK_IMPORT_MAX_FILE_MB:.0f} МБ")
    url = doc.get("url")
    if not url and doc.get("token"):
        url = f"{BASE_URL}/files/{doc['token']}"
    if not url:
        raise RuntimeError("MAX не отдал ссылку на файл")
    headers = {"Authorization": MAX_TOKEN}
    async with session.get(url, headers=headers,
                           timeout=aiohttp.ClientTimeout(total=120)) as resp:
        if resp.status != 200:
            raise RuntimeError(f"загрузка файла -> HTTP {resp.status}")
        return doc.get("filename") or "файл", await resp.read()

def _save_work_draft(admin_id, draft):
    conn = get_db()
    try:
        c = conn.cursor()
        c.execute(
            "INSERT INTO work_import_drafts (admin_id, source, payload, created_at) "
            "VALUES (%s,%s,%s, now()) ON CONFLICT (admin_id) DO UPDATE SET "
            "source=EXCLUDED.source, payload=EXCLUDED.payload, created_at=now()",
            (admin_id, draft.get("source") or "", json.dumps(draft, ensure_ascii=False))
        )
        conn.commit()
    finally:
        conn.close()

def _get_work_draft(admin_id):
    conn = get_db()
    try:
        c = conn.cursor()
        c.execute("SELECT source, payload FROM work_import_drafts WHERE admin_id=%s", (admin_id,))
        row = c.fetchone()
    finally:
        conn.close()
    if not row:
        return None
    try:
        draft = json.loads(row[1] or "{}")
    except (TypeError, ValueError):
        return None
    if not isinstance(draft, dict):
        return None
    draft["source"] = row[0] or draft.get("source") or ""
    draft.setdefault("rows", [])
    return draft

def _clear_work_draft(admin_id):
    conn = get_db()
    try:
        c = conn.cursor()
        c.execute("DELETE FROM work_import_drafts WHERE admin_id=%s", (admin_id,))
        conn.commit()
    finally:
        conn.close()

def _answer_candidates():
    conn = get_db()
    try:
        c = conn.cursor(cursor_factory=RealDictCursor)
        c.execute("SELECT user_id, fio, institution, contacts FROM answers")
        return [dict(r) for r in c.fetchall()]
    finally:
        conn.close()

def _prepare_work_rows(raw_rows):
    matched = work_import.match_rows(raw_rows, _answer_candidates())
    return matched[:WORK_IMPORT_MAX_ROWS]

def _short(text, limit=70):
    text = " ".join(str(text or "").split())
    return text if len(text) <= limit else text[:limit - 1] + "…"

def _work_row_summary(row, limit=70):
    parts = []
    action = " ".join(str(row.get("action") or "").split())
    if action:
        parts.append(action)
    services = row.get("services") or {}
    if services:
        parts.append("; ".join(f"{work_import.SERVICE_TITLES.get(k, k)}: {v}" for k, v in services.items()))
    return _short("; ".join(parts), limit)

def _work_import_preview(draft, added=None):
    rows = draft.get("rows") or []
    counts = work_import.count_statuses(rows)
    ready = work_import.ready_rows(rows)
    lines = ["📥 Предпросмотр загрузки истории работы", ""]
    if draft.get("source"):
        lines.append(f"• Источник: {_short(draft['source'], 60)}")
    if added is not None:
        lines.append(f"• Добавлено строк в этом сообщении: {added}")
    lines.append(f"• Строк прочитано: {len(rows)}")
    lines.append(f"• Нашли студента: {len(ready)}")
    ws_count = sum(1 for r in ready if r.get("services"))
    if ws_count:
        lines.append(f"• С отметками ПКР/сервисов: {ws_count}")
    for status, title in (
        ("ambiguous", "Однофамильцы, угадывать не буду"),
        ("not_found", "Студент не найден"),
        ("empty_action", "Работа не заполнена"),
        ("no_student", "Не понятно, о ком речь"),
    ):
        if counts.get(status):
            lines.append(f"• {title}: {counts[status]}")
    examples = ready[:8]
    if examples:
        lines += ["", "Что запишу (примеры):"]
        lines += [f"• {_short(r.get('matched_fio') or r.get('fio'), 42)} — {_work_row_summary(r, 60)}" for r in examples]
    problems = [r for r in rows if r.get("status") in ("not_found", "ambiguous")][:10]
    if problems:
        lines += ["", "Проверьте руками:"]
        for row in problems:
            if row.get("status") == "ambiguous":
                variants = "; ".join(_short(v, 40) for v in (row.get("candidates") or []))
                lines.append(f"• {_short(row.get('fio'), 40)} — однофамильцы: {variants}")
            else:
                lines.append(f"• {_short(row.get('fio'), 40)} — не найден")
    lines += ["", f"Отправьте «загрузить», чтобы записать {len(ready)} записей, или «отмена»."]
    message = "\n".join(lines)
    if len(message) > WORK_IMPORT_TEXT_LIMIT:
        message = message[:WORK_IMPORT_TEXT_LIMIT - 1] + "…"
    return message

def _work_row_key(row):
    return (
        tuple(str(row.get(f) or "").strip().casefold()
              for f in ("fio", "contacts", "institution", "action"))
        + (tuple(sorted((str(k), str(v or "").strip().casefold())
                        for k, v in (row.get("services") or {}).items())),)
    )

def _work_import_help_text():
    return (
        "📥 Загрузка истории работы («Какая работа проведена»)\n\n"
        "1. Отправьте «/работа», затем пришлите файл .xlsx/.xlsm/.csv с колонками "
        "«ФИО» и «Какая работа проведена». «Контакты», «Учебное заведение», "
        "«Дата работы» помогут развести однофамильцев. Колонки ПКР/сервисов "
        "(«да/нет») тоже прочитаются и вернутся в выгрузках.\n"
        "2. Можно текстом: ФИО | Учебное заведение | что сделано (по строке на человека).\n"
        "3. Я покажу предпросмотр, затем отправьте «загрузить» или «отмена».\n\n"
        "Старые записи не меняются: история только дописывается."
    )

def _work_import_from_file(admin_id, title, data):
    try:
        rows, meta = work_import.parse_file(title, data)
    except Exception as exc:
        log.warning("Загрузка работы: файл %r не разобран (%s)", title, exc)
        return f"Не смог прочитать файл «{_short(title, 40)}»: {exc}\n\n" + _work_import_help_text()
    if not rows:
        return f"«{_short(title, 40)}»: строк с ФИО не нашлось.\n\n" + _work_import_help_text()
    if not meta.get("work_filled"):
        return (f"«{_short(title, 40)}»: колонки «Какая работа проведена» и "
                f"ПКР/сервисов пустые (строк: {len(rows)}).")
    new_draft = {"mode": "awaiting", "source": title, "rows": _prepare_work_rows(rows)}
    _save_work_draft(admin_id, new_draft)
    log.info("Загрузка работы (MAX): admin=%s файл=%r строк=%s",
             admin_id, title, len(new_draft["rows"]))
    return _work_import_preview(new_draft)

def _work_import_from_text(admin_id, text, draft):
    raw_rows = work_import.rows_from_text(text)
    if not raw_rows:
        return ("Не увидел строк вида «ФИО | что сделано». Пример:\n"
                "Иванов Иван Иванович | отправлено письмо в техникум\n\n"
                "Или пришлите файл .xlsx/.csv. " + _work_import_help_text())
    rows = list((draft or {}).get("rows") or [])
    seen = {_work_row_key(r) for r in rows}
    added = 0
    for row in _prepare_work_rows(raw_rows):
        key = _work_row_key(row)
        if key in seen:
            continue
        seen.add(key)
        rows.append(row)
        added += 1
    new_draft = {"mode": "awaiting",
                 "source": (draft or {}).get("source") or "строки из MAX",
                 "rows": rows[:WORK_IMPORT_MAX_ROWS]}
    _save_work_draft(admin_id, new_draft)
    return _work_import_preview(new_draft, added=added)

def _apply_work_import(draft):
    ready = work_import.ready_rows(draft.get("rows") or [])[:WORK_IMPORT_MAX_ROWS]
    if not ready:
        return 0, 0
    conn = get_db()
    try:
        c = conn.cursor()
        user_ids = sorted({row["user_id"] for row in ready})
        c.execute("SELECT user_id, action FROM outreach_actions WHERE user_id = ANY(%s)", (user_ids,))
        existing = {(u, str(a or "").strip().casefold()) for u, a in c.fetchall()}
        current_services = {}
        services_available = True
        try:
            c.execute(
                "SELECT user_id, pkr_plan, pkr_any, pkr_full, internship, practice, "
                "target_education FROM work_services WHERE user_id = ANY(%s)", (user_ids,)
            )
            for rec in c.fetchall():
                current_services[rec[0]] = {
                    k: str(v or "").strip().casefold()
                    for k, v in zip(DISTRICT_SERVICE_KEYS, rec[1:])
                }
        except Exception:
            services_available = False
            conn.rollback()
        inserts, duplicates = [], 0
        service_updates, service_inserts, service_duplicates = {}, 0, 0
        for row in ready:
            action = str(row.get("action") or "").strip()
            services = {k: str(v or "").strip()
                        for k, v in (row.get("services") or {}).items() if str(v or "").strip()}
            if services and services_available:
                service_updates.setdefault(row["user_id"], {}).update(services)
                cur = current_services.get(row["user_id"], {})
                if any(cur.get(k) != v.casefold() for k, v in services.items()):
                    service_inserts += 1
                elif not action:
                    service_duplicates += 1
            if not action:
                continue
            key = (row["user_id"], action.casefold())
            if key in existing:
                duplicates += 1
                continue
            existing.add(key)
            inserts.append((row["user_id"], row.get("city"), WORK_IMPORT_CHANNEL, action,
                            row.get("date") or None))
        if inserts:
            c.executemany(
                "INSERT INTO outreach_actions (user_id, city, channel, action, created_at) "
                "VALUES (%s,%s,%s,%s, COALESCE(%s::timestamp, now()))", inserts
            )
        if services_available:
            for user_id, services in service_updates.items():
                values = [services.get(k) for k in DISTRICT_SERVICE_KEYS]
                c.execute(
                    "INSERT INTO work_services "
                    "(user_id, pkr_plan, pkr_any, pkr_full, internship, practice, "
                    "target_education, updated_at) VALUES (%s,%s,%s,%s,%s,%s,%s, now()) "
                    "ON CONFLICT (user_id) DO UPDATE SET "
                    "pkr_plan=COALESCE(EXCLUDED.pkr_plan, work_services.pkr_plan), "
                    "pkr_any=COALESCE(EXCLUDED.pkr_any, work_services.pkr_any), "
                    "pkr_full=COALESCE(EXCLUDED.pkr_full, work_services.pkr_full), "
                    "internship=COALESCE(EXCLUDED.internship, work_services.internship), "
                    "practice=COALESCE(EXCLUDED.practice, work_services.practice), "
                    "target_education=COALESCE(EXCLUDED.target_education, "
                    "work_services.target_education), updated_at=now()",
                    (user_id, *values)
                )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return len(inserts) + service_inserts, duplicates + service_duplicates

async def _handle_work_import_command(session, chat_id, db_id, text, text_lower,
                                      normalized, attachments, user_id=None):
    """Диалог загрузки истории работы. True — сообщение обработано здесь."""
    is_admin = abs(db_id) in ADMIN_IDS
    documents = _message_documents(attachments)

    if work_import is None:
        if text_lower.split(maxsplit=1)[0] in WORK_IMPORT_COMMANDS:
            await send_message(
                session, chat_id,
                "⚠️ Загрузка истории работы недоступна: на сервере нет work_import.py."
                if is_admin else MESSAGES["admin_only"], user_id=user_id,
            )
            return True
        return False

    if not is_admin:
        if text_lower.split(maxsplit=1)[0] in WORK_IMPORT_COMMANDS:
            await send_message(session, chat_id, MESSAGES["admin_only"], user_id=user_id)
            return True
        return False

    head = text.strip().split(maxsplit=1)[0].lower() if text.strip() else ""
    draft = _get_work_draft(db_id)

    if documents:
        if draft is not None or head in WORK_IMPORT_COMMANDS:
            reply = None
            for doc in documents:
                try:
                    title, data = await _download_max_document(session, doc)
                except Exception as exc:
                    log.warning("Загрузка работы (MAX): не скачал %r (%s)", doc.get("filename"), exc)
                    reply = f"Не смог скачать файл: {exc}"
                    break
                reply = _work_import_from_file(db_id, title, data)
                break
            await send_message(session, chat_id, reply, user_id=user_id)
            return True
        await send_message(
            session, chat_id,
            "Файл получил, но сейчас я не жду загрузку. Отправьте «/работа» и пришлите файл ещё раз.",
            user_id=user_id,
        )
        return True

    if head in WORK_IMPORT_COMMANDS:
        rest = text.strip().split(maxsplit=1)
        tail = rest[1].strip() if len(rest) > 1 else ""
        if tail:
            reply = _work_import_from_text(db_id, tail, draft)
            await send_message(session, chat_id, reply, user_id=user_id)
            return True
        _save_work_draft(db_id, {"mode": "awaiting", "source": "", "rows": []})
        await send_message(session, chat_id, _work_import_help_text(), user_id=user_id)
        return True

    if draft is not None and draft.get("rows"):
        if normalized in WORK_IMPORT_CONFIRM:
            try:
                inserted, duplicates = _apply_work_import(draft)
            except Exception:
                log.exception("Не удалось записать историю работы admin=%s", db_id)
                await send_message(
                    session, chat_id,
                    "Не получилось записать: ошибка базы. Черновик сохранил, попробуйте ещё раз.",
                    user_id=user_id,
                )
                return True
            counts = work_import.count_statuses(draft.get("rows") or [])
            _clear_work_draft(db_id)
            report = ["✅ История работы записана.", f"• Новых записей: {inserted}"]
            if duplicates:
                report.append(f"• Пропущено как уже записанное: {duplicates}")
            if counts.get("not_found"):
                report.append(f"• Студент не найден: {counts['not_found']} (не записаны)")
            if counts.get("ambiguous"):
                report.append(f"• Однофамильцы: {counts['ambiguous']} (не записаны)")
            report += ["", "Смотреть колонку «Какая работа проведена»: «/Ижевск» или «/выгрузить»."]
            log.info("Загрузка работы (MAX): admin=%s записано=%s дублей=%s",
                     db_id, inserted, duplicates)
            await send_message(session, chat_id, "\n".join(report), user_id=user_id)
            return True
        if normalized in WORK_IMPORT_CANCEL:
            _clear_work_draft(db_id)
            await send_message(session, chat_id, "Отменил: ничего не записал.", user_id=user_id)
            return True

    if draft is not None and text and not text_lower.startswith("/") \
            and normalized not in ("начать анкету", "🔄 пройти заново"):
        reply = _work_import_from_text(db_id, text, draft)
        await send_message(session, chat_id, reply, user_id=user_id)
        return True

    return False

# __WORK5__

# ----------------- ГОРОД / ПЕРИОД / ВЫГРУЗКА -----------------
BROADCAST_CITY_ALIASES = {
    "ижевск": "Ижевск", "воткинск": "Воткинск", "глазов": "Глазов",
    "можга": "Можга", "сарапул": "Сарапул", "алнаши": "Алнаши",
    "дебесы": "Дебесы", "игра": "Игра", "сюмси": "Сюмси",
    "кез": "Кез", "камбарка": "Камбарка", "ува": "Ува", "яр": "Яр",
}

_EXPORT_DATE_TOKEN_RE = re.compile(
    r"(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)"
    r"|(?<!\d)(\d{1,2})[.\-/](\d{1,2})(?:[.\-/](\d{2,4}))?(?!\d)"
)

def _export_date_from_token(tok):
    tok = (tok or "").strip().strip(",;.:")
    try:
        m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", tok)
        if m:
            return date(*map(int, m.groups()))
        m = re.fullmatch(r"(\d{1,2})[.\-/](\d{1,2})(?:[.\-/](\d{2,4}))?", tok)
        if m:
            day, mon, y = m.groups()
            year = date.today().year if y is None else int(y)
            if year < 100:
                year += 2000
            return date(year, int(mon), int(day))
    except ValueError:
        return None
    return None

def _parse_export_period(text):
    norm = " ".join((text or "").lower().replace("ё", "е").split())
    found = []
    for m in _EXPORT_DATE_TOKEN_RE.finditer(norm):
        p = _export_date_from_token(m.group(0))
        if p is None:
            raise ValueError(f"некорректная дата «{m.group(0)}»")
        found.append(p)
    if found:
        if len(found) > 2:
            raise ValueError("укажите одну дату или период из двух дат")
        return (found[0], found[-1]) if found[0] <= found[-1] else (found[-1], found[0])
    words = set(re.findall(r"[а-я]+", norm))
    today = date.today()
    if "сегодня" in words:
        return today, today
    if "вчера" in words:
        return today - timedelta(days=1), today - timedelta(days=1)
    if "позавчера" in words:
        return today - timedelta(days=2), today - timedelta(days=2)
    return None

def _period_label(df, dt):
    if not df or not dt:
        return None
    return df.strftime("%d.%m.%Y") if df == dt else f"{df.strftime('%d.%m.%Y')}–{dt.strftime('%d.%m.%Y')}"

def _resolve_city(raw):
    key = " ".join((raw or "").strip().lower().split())
    if not key:
        return None
    for city in DISTRICTS_UNIVERSITIES:
        if city.lower() == key:
            return city
    return BROADCAST_CITY_ALIASES.get(key)

def _city_from_export_command(text):
    parts = (text or "").strip().split(maxsplit=1)
    if not parts:
        return None
    head = parts[0].lstrip("/").strip().lower()
    if head in ("город", "выгрузить_город", "export_city", "город_выгрузка"):
        if len(parts) < 2:
            return None
        rest = _EXPORT_DATE_TOKEN_RE.sub(" ", parts[1])
        rest = re.sub(r"(?i)\b(?:за|с|по|до|сегодня|вчера|позавчера|период)\b", " ", rest)
        rest = " ".join(rest.split()).strip(" -—–")
        return _resolve_city(rest) if rest else None
    if head in ("рассылка_город", "рассылка"):
        return None
    return _resolve_city(head)

def _is_city_export_command(text):
    parts = (text or "").strip().split(maxsplit=1)
    if not parts:
        return False
    head = parts[0].lstrip("/").strip().lower()
    if not head:
        return False
    if head in ("город", "выгрузить_город", "export_city", "город_выгрузка"):
        return bool(parts[1].strip()) if len(parts) > 1 else False
    if head in ("рассылка_город", "рассылка"):
        return False
    return _resolve_city(head) is not None

def _city_export_help_text():
    cities = ", ".join(f"/{n}" for n in DISTRICTS_UNIVERSITIES)
    return ("📊 Выгрузка по городу\n\nОтправьте «/Ижевск» (или другой город) — файл "
            "с анкетами этого города, колонкой «Отпуск по уходу за ребёнком» и "
            "колонкой «Какая работа проведена».\n\n"
            "Можно указать период: «/Ижевск 01.10.2026-15.10.2026».\n\n"
            f"Города: {cities}.")

def _fetch_answers(today_only=False, city=None, date_from=None, date_to=None):
    conn = get_db()
    try:
        c = conn.cursor(cursor_factory=RealDictCursor)
        q = "SELECT a.* FROM answers a LEFT JOIN progress p ON a.user_id = p.user_id"
        params = []
        if date_from and date_to:
            q += " WHERE a.created_at::date BETWEEN %s AND %s"
            params += [date_from, date_to]
        elif today_only:
            q += " WHERE a.created_at::date = %s"
            params.append(date.today())
        q += " ORDER BY p.started_at ASC NULLS FIRST"
        c.execute(q, params)
        rows = c.fetchall()
    finally:
        conn.close()
    rows = [dict(r) for r in rows]
    if city:
        insts = set(DISTRICTS_UNIVERSITIES.get(city, []))
        rows = [r for r in rows if (r.get("institution") or "") in insts]
    return rows

def generate_xlsx(today_only=False, city=None, date_from=None, date_to=None):
    rows = _fetch_answers(today_only, city=city, date_from=date_from, date_to=date_to)

    if not rows:
        return None, None

    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    ws = wb.active
    ws.title = "Анкеты"

    cols = list(rows[0].keys())
    header_font = Font(bold=True)

    for col_idx, col_name in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=EXPORT_HEADERS.get(col_name, col_name))
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for row_idx, r in enumerate(rows, start=2):
        for col_idx, col_name in enumerate(cols, start=1):
            val = r[col_name]
            if col_name == "created_at" and val is not None:
                val = val.strftime("%Y-%m-%d %H:%M")
            ws.cell(row=row_idx, column=col_idx, value=val if val is not None else "")

    for col_idx, col_name in enumerate(cols, start=1):
        display_name = EXPORT_HEADERS.get(col_name, col_name)
        max_len = max(len(str(display_name)), max(
            (len(str(r[col_name])) if r[col_name] else 0) for r in rows
        ))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 50)

    bold_font = Font(bold=True)
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    district_headers = [
        "ФИО", "Учебное заведение", "Контакты",
        "Согласие на обработку ПДн",
        "Статус занятости", "Целевой договор", "Опыт работы",
        "Оценка практик", "Мероприятия", "Резюме",
        "Собеседование", "Особый статус", "Военный призыв",
        "Отпуск по уходу за ребёнком", "Сумма баллов",
        "Реализуется индивидуальный план карьерного развития (ПКР) (да/нет)",
        "Получивший хотя бы один сервис из ПКР, (да/нет)",
        "Полностью получивший сервисы из ПКР, (да/нет)",
        "Получивший сервис «Подбор стажировки», (да/нет)",
        "Получивший сервис «Подбор практики», (да/нет)",
        "Получивший сервис «Целевое обучение», (да/нет)",
        "Какая работа проведена",
    ]

    score_keys = [
        "employment", "target_contract", "experience",
        "practice_eval", "events", "resume",
        "interview", "special_status", "military",
    ]

    def write_score_sheet(workbook, sheet_name, sheet_rows, actions=None, services=None):
        actions = actions or {}
        services = services or {}
        ws2 = workbook.create_sheet(title=sheet_name)
        for col_idx, h in enumerate(district_headers, start=1):
            cell = ws2.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        sorted_rows = sorted(sheet_rows, key=lambda r: r.get("created_at") or datetime.min)
        row_idx = 2
        for r in sorted_rows:
            scores, total = calculate_scores(dict(r))
            ws2.cell(row=row_idx, column=1, value=r.get("fio") or "")
            ws2.cell(row=row_idx, column=2, value=r.get("institution") or "")
            ws2.cell(row=row_idx, column=3, value=r.get("contacts") or "")
            consent_val = r.get("consent_status")
            ws2.cell(row=row_idx, column=4, value="Да" if consent_val is True else ("Нет" if consent_val is False else ""))
            for i, key in enumerate(score_keys, start=5):
                val = scores.get(key)
                ws2.cell(row=row_idx, column=i, value=val if val is not None else "")
            ws2.cell(row=row_idx, column=14, value=r.get("maternity") or "")
            total_cell = ws2.cell(row=row_idx, column=15, value=total)
            total_cell.font = bold_font
            total_cell.fill = total_fill
            person_services = services.get(r.get("user_id")) or {}
            for offset, skey in enumerate(DISTRICT_SERVICE_KEYS):
                v = _yes_no_text(person_services.get(skey))
                if v:
                    ws2.cell(row=row_idx, column=16 + offset, value=v)
            history = actions.get(r.get("user_id")) or []
            if history:
                ac = ws2.cell(row=row_idx, column=22, value="\n".join(history))
                ac.alignment = Alignment(vertical="top", wrap_text=True)
            row_idx += 1
        for col_idx in range(1, len(district_headers) + 1):
            col_letter = ws2.cell(row=1, column=col_idx).column_letter
            max_len = len(district_headers[col_idx - 1])
            for r_idx in range(2, row_idx):
                val = ws2.cell(row=r_idx, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws2.column_dimensions[col_letter].width = min(max_len + 2, 50)

    all_user_ids = [r.get("user_id") for r in rows]
    actions_map = _outreach_actions_for_users(all_user_ids)
    services_map = _work_services_for_users(all_user_ids)

    for district_name in DISTRICTS_UNIVERSITIES:
        district_rows = [r for r in rows if INSTITUTION_TO_DISTRICT.get(r.get("institution")) == district_name]
        if district_rows:
            write_score_sheet(wb, district_name, district_rows, actions_map, services_map)

    other_rows = [r for r in rows if r.get("institution") and INSTITUTION_TO_DISTRICT.get(r.get("institution")) is None]
    if other_rows:
        write_score_sheet(wb, "Прочие", other_rows, actions_map, services_map)

    fname = "survey_export_max.xlsx"
    wb.save(fname)
    return fname, rows

async def export_to_max(session, chat_id, today_only=False, user_id=None,
                        city=None, date_from=None, date_to=None):
    fname, rows = generate_xlsx(today_only=today_only, city=city,
                                date_from=date_from, date_to=date_to)

    if not rows:
        label = _period_label(date_from, date_to)
        if city:
            txt = (f"В «{city}» нет анкет за {label}." if label
                   else f"В «{city}» нет анкет для выгрузки.")
        elif label:
            txt = f"За {label} анкет для выгрузки нет."
        else:
            txt = MESSAGES["no_data_today"] if today_only else MESSAGES["no_data"]
        await send_message(session, chat_id, txt, user_id=user_id)
        return

    try:
        label = _period_label(date_from, date_to)
        if city:
            file_title = f"{city} — выгрузка" + (f" за {label}" if label else "") + ".xlsx"
        elif label:
            file_title = f"Выгрузка за {label}.xlsx"
        elif today_only:
            file_title = f"Выгрузка за {date.today().strftime('%d.%m.%Y')}.xlsx"
        else:
            file_title = "Выгрузка анкет.xlsx"

        result = await api_upload_file(session, fname, file_title)
        if "token" not in result:
            raise Exception(f"Нет token в ответе: {result}")
        file_token = result["token"]
        attachments = [{"type": "file", "payload": {"token": file_token}}]

        sheet_list = []
        for district_name in DISTRICTS_UNIVERSITIES:
            count = sum(1 for r in rows if INSTITUTION_TO_DISTRICT.get(r.get("institution")) == district_name)
            if count:
                sheet_list.append(f"  • «{district_name}» — {count} чел.")
        other_rows = [r for r in rows if r.get("institution") and INSTITUTION_TO_DISTRICT.get(r.get("institution")) is None]
        if other_rows:
            sheet_list.append(f"  • «Прочие» — {len(other_rows)} чел.")
        sheets_text = "\n".join(sheet_list) if sheet_list else ""

        if city:
            header = f"📊 Выгрузка анкет по городу «{city}»"
            if label:
                header += f" за {label}"
            header += ":\n\n"
        elif label:
            header = f"📊 Выгрузка анкет за {label}:\n\n"
        elif today_only:
            header = f"📊 Выгрузка анкет за сегодня ({date.today().strftime('%d.%m.%Y')}):\n\n"
        else:
            header = "📊 Вот полная выгрузка анкет:\n\n"

        msg = (
            f"{header}"
            "• Лист «Анкеты» — полные ответы, отсортированы по времени (новые внизу)\n"
            "• Листы по районам — ФИО, учебное заведение, контакты, баллы, сумма и колонка «Какая работа проведена»:\n\n"
            f"{sheets_text}\n\n"
            f"Всего анкет: {len(rows)}"
        )

        await api_send_message(session, chat_id, msg, attachments, user_id)

    except Exception as e:
        log.error("Ошибка загрузки .xlsx: %s", e)
        await send_message(
            session, chat_id,
            f"❌ Не удалось отправить файл Excel.\nОшибка: {e}",
            user_id=user_id,
        )

    finally:
        if os.path.exists(fname):
            os.remove(fname)

def _normalize_institution_name(name):
    """Привести название заведения к сравнимому виду.

    В анкетах встречаются лишние пробелы, «ё/е», «им.» вместо «имени»,
    другие кавычки и точки, а также слипшиеся названия («филиалГлазовский»),
    поэтому сравниваем нормализованные строки.
    """
    text = str(name or "").replace("ё", "е").replace("Ё", "Е")
    # Слипшиеся названия: «филиалГлазовский» -> «филиал Глазовский».
    text = re.sub(r"(?<=[а-яеА-ЯЕa-zA-Z])(?=[А-ЯЁA-Z])", " ", text)
    text = text.casefold()
    text = text.replace("им.", "имени")
    text = re.sub(r"[«»\"'()\.,;:!?]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text

INSTITUTION_ALIASES = {
    (
        "Камбарский машиностроительный колледж. Филиал Ижевского государственного "
        "технического университета им. М.Т. Калашникова."
    ): "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» Камбарский филиал",
    "Камбарский машиностроительный колледж": "Камбарский Машиностроительный Колледж (филиал)",
    "Камбарский филиал ИжГТУ имени М.Т. Калашникова": (
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» "
        "Камбарский филиал"
    ),
    # Слипшееся название из старых анкет: Камбарский филиал + Глазовский институт.
    (
        "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» "
        "Камбарский филиалГлазовский инженерно-экономический институт(филиал) ФГБОУ ВО "
        "«ИжГТУ имени М.Т. Калашникова»"
    ): "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. Калашникова» Камбарский филиал",
}

INSTITUTION_ALIASES_NORMALIZED = {
    _normalize_institution_name(alias): target for alias, target in INSTITUTION_ALIASES.items()
}

def _is_yes(value):
    """Ответ анкеты начинается с «да» (выпускной курс, призыв, отпуск по уходу)."""
    return str(value or "").strip().casefold().startswith("да")

def _has_special_circumstances(row):
    """Призыв на военную службу или уход за ребёнком."""
    return any(_is_yes(row.get(field)) for field in ("military", "maternity"))

COURSE_LABELS = ("1 курс", "2 курс", "3 курс", "4 курс", "5 курс", "Курс не указан")

def _course_label(row):
    """Нормализовать курс из анкеты: «1 курс» … «5 курс» или «Курс не указан»."""
    raw = str(row.get("course") or "").strip()
    match = re.search(r"[1-5]", raw)
    if match:
        return COURSE_LABELS[int(match.group()) - 1]
    return COURSE_LABELS[-1]

def _present_course_labels(rows):
    """Только те курсы, по которым есть хотя бы одна анкета."""
    present = {_course_label(row) for row in rows}
    return [label for label in COURSE_LABELS if label in present]

def _course_counts(rows, labels=None):
    """Сколько анкет пришло с каждого курса (по умолчанию — все COURSE_LABELS)."""
    if labels is None:
        labels = COURSE_LABELS
    labels = list(labels)
    counts = {label: 0 for label in labels}
    for row in rows:
        label = _course_label(row)
        if label in counts:
            counts[label] += 1
    return [counts[label] for label in labels]

REPORT_TITLE = "Оценка риска нетрудоустройства (уч. год 2026-2027)"

REPORT_FORM_SHEET = "Лист1"

REPORT_SUMMARY_SHEET = "Сводка"

REPORT_HEADER_ROWS = 5

REPORT_RISK_THRESHOLD = 5

REPORT_EMPTY_MARKER = "х"

REPORT_EMPTY_FILL_COLOR = "D9D9D9"

REPORT_FORM_HEADERS = {
    "A1": "Место на-хождение",
    "B1": "Наименование учебного заведения",
    "C1": (
        "Количество студентов ПОО, в отношении которых проведена оценка "
        "риска нетрудоустройства, чел."
    ),
    "C2": "Всего",
    "D2": "из них",
    "D3": "студентов выпускных курсов",
    "E1": "Число студентов ПОО, находящихся под риском нетрудоустройства, чел.",
    "E2": "Всего",
    "F2": "из них",
    "F3": (
        "студентов, призывающихся на военную службу или собирающихся "
        "осуществлять уход за ребенком"
    ),
    "G3": "студентов выпускных курсов",
    "H3": "из них",
    "H4": (
        "студентов, призывающихся на военную службу или собирающихся "
        "осуществлять уход за ребенком"
    ),
    "I1": (
        "Количество студентов ОО ВО, в отношении которых проведена оценка "
        "риска нетрудоустройства, чел."
    ),
    "I2": "Всего",
    "J2": "из них",
    "J3": "студентов выпускных курсов",
    "K1": "Число студентов ОО ВО, находящихся под риском нетрудоустройства, чел.",
    "K2": "Всего",
    "L2": "из них",
    "L3": (
        "студентов, призывающихся на военную службу или собирающихся "
        "осуществлять уход за ребенком"
    ),
    "M3": "студентов выпускных курсов",
    "N3": "из них",
    "N4": (
        "студентов, призывающихся на военную службу или собирающихся "
        "осуществлять уход за ребенком"
    ),
}

REPORT_FORM_MERGES = (
    "A1:A4", "B1:B4", "C1:D1", "C2:C4", "D3:D4",
    "E1:H1", "E2:E4", "F2:H2", "F3:F4", "G3:G4",
    "I1:J1", "I2:I4", "J3:J4",
    "K1:N1", "K2:K4", "L2:N2", "L3:L4", "M3:M4",
)

REPORT_COLUMN_LABELS = (
    "1", "1а", "2", "2а", "2б", "2в",
    "3", "3а", "4", "4а", "4б", "4в",
)

REPORT_FORM_WIDTHS = {
    "A": 13.4, "B": 38.4, "C": 11.0, "D": 15.7, "E": 11.0, "F": 16.7, "G": 9.7,
    "H": 16.9, "I": 11.0, "J": 15.4, "K": 11.0, "L": 16.0, "M": 11.1, "N": 19.1,
}

REPORT_FORM_ROWS = (
    (
        "Алнаши", "БПОУ УР «Асановский аграрно-технический техникум»", "СПО",
        ("БПОУ УР «Асановский аграрно-технический техникум»",),
    ),
    (
        "Воткинск", "БПОУ УР «Воткинский промышленный техникум»", "СПО",
        ("БПОУ УР «Воткинский промышленный техникум»",),
    ),
    (
        "Воткинск",
        "БПОУ УР «Воткинский музыкально-педагогический колледж  имени П.И. Чайковского»",
        "СПО",
        ("БПОУ УР «Воткинский музыкально-педагогический колледж имени П.И. Чайковского»",),
    ),
    (
        "Воткинск", "БПОУ УР «Воткинский машиностроительный техникум имени В.Г.Садовникова»",
        "СПО",
        ("БПОУ УР «Воткинский машиностроительный техникум имени В.Г.Садовникова»",),
    ),
    (
        "Воткинск", "УдГУ филиал в г. Воткинске", "ВО",
        ("ФГБОУ ВО «Удмуртский государственный университет» филиал в г.Воткинске",),
    ),
    ("Воткинск", "ВФ ФГБОУ ВО им. Калашникова филиал в г.Воткинске", "ВО", ()),
    (
        "Воткинск", "Воткинский медицинский колледж", "СПО",
        (
            "Воткинский филиал АПОУ УР «Республиканский медицинский колледж имени Героя "
            "Советского Союза Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
        ),
    ),
    (
        "Глазов", "АПОУ УР «Глазовский аграрно-промышленный техникум»", "СПО",
        ("АПОУ УР «Глазовский аграрно-промышленный техникум»",),
    ),
    (
        "Глазов", "БПОУ УР «Глазовский технический колледж»", "СПО",
        ("БПОУ УР «Глазовский технический колледж»",),
    ),
    (
        "Глазов", "БПОУ УР «Глазовский политехнический колледж»", "СПО",
        ("БПОУ УР «Глазовский политехнический колледж»",),
    ),
    (
        "Глазов", "ГИПУ", "ВО",
        (
            "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет "
            "имени В.Г. Короленко»",
            "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет "
            "имени В. Г. Короленко»",
            "ФГБОУ ВО «Глазовский государственный инженерно-педагогический университет "
            "имени В. Г. Корененко»",
        ),
    ),
    (
        "Глазов", "Глазовский филиал Республиканского медицинского колледжа", "СПО",
        (
            "Республиканский медицинский колледж имени Героя Советского Союза "
            "Ф.А. Пушиной, Глазовский филиал",
        ),
    ),
    (
        "Глазов", "ВУЗ «ИжГТУ имени М. Т. Калашникова, филиал»", "ВО",
        (
            "Глазовский инженерно-экономический институт(филиал) ФГБОУ ВО «ИжГТУ имени "
            "М.Т. Калашникова»",
        ),
    ),
    (
        "Дебесы", "БПОУ «Дебесский политехникум»", "СПО",
        ("БПОУ «Дебесский политехникум»",),
    ),
    (
        "Игра", "БПОУР «Игринский политехнический техникум»", "СПО",
        ("БПОУР «Игринский политехнический техникум»",),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский торгово-экономический техникум»", "СПО",
        ("БПОУ УР «Ижевский торгово-экономический техникум»",),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский монтажный техникум»", "СПО",
        ("БПОУ УР «Ижевский монтажный техникум»",),
    ),
    (
        "Ижевск", "БПОУ «Ижевский агростроительный техникум»", "СПО",
        ("БПОУ «Ижевский агростроительный техникум»",),
    ),
    ("Ижевск", "ЧПОО «Нефтяной техникум»", "СПО", ("ЧПОО «Нефтяной техникум»",)),
    (
        "Ижевск", "БПОУ УР «Ижевский политехнический колледж»", "СПО",
        ("БПОУ УР «Ижевский политехнический колледж»",),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский промышленно-экономический колледж»", "СПО",
        ("БПОУ УР «Ижевский промышленно-экономический колледж»",),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский машиностроительный техникум им. С.Н. Борина»", "СПО",
        ("БПОУ УР «Ижевский машиностроительный техникум им. С.Н. Борина»",),
    ),
    (
        "Ижевск", "БПОУ УР «Радиомеханический техникум имени В.А. Шутова»", "СПО",
        ("БПОУ УР «Радиомеханический техникум имени В.А. Шутова»",),
    ),
    (
        "Ижевск", "АПОУ УР «Экономико-технологический колледж»", "СПО",
        ("АПОУ УР «Экономико-технологический колледж»",),
    ),
    (
        "Ижевск", "АПОУ УР «Топливно-энергетический колледж»", "СПО",
        ("АПОУ УР «Топливно-энергетический колледж»",),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский техникум индустрии питания»", "СПО",
        ("БПОУ УР «Ижевский техникум индустрии питания»",),
    ),
    (
        "Ижевск", "КПОУ УР «Удмуртский республиканский колледж культуры»", "СПО",
        ("КПОУ УР «Удмуртский республиканский колледж культуры»",),
    ),
    (
        "Ижевск", "АНПОО «Международный Восточно-Европейский колледж»", "СПО",
        ("АНПОО «Международный Восточно-Европейский колледж»",),
    ),
    (
        "Ижевск",
        "АПОУ УР «Техникум радиоэлектроники и информационных технологий им. А.В. Воскресенского»",
        "СПО",
        (
            "АПОУ УР «Техникум радиоэлектроники и информационных технологий им. А.В. "
            "Воскресенского»",
        ),
    ),
    (
        "Ижевск",
        "АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза Ф.А. "
        "Пушиной Министерства здравоохранения Удмуртской Республики»",
        "СПО",
        (
            "АПОУ УР «Республиканский медицинский колледж имени Героя Советского Союза "
            "Ф.А. Пушиной Министерства здравоохранения Удмуртской Республики»",
        ),
    ),
    (
        "Ижевск",
        "ПОЧУ «Ижевский техникум экономики, управления и права Удмуртпотребсоюза»",
        "СПО",
        ("ПОЧУ «Ижевский техникум экономики, управления и права Удмуртпотребсоюза»",),
    ),
    (
        "Ижевск", "АНПОО СПО «Ижевский финансово-юридический колледж»", "СПО",
        ("АНПОО СПО «Ижевский финансово-юридический колледж»",),
    ),
    (
        "Ижевск", "БПОУ УР «Удмуртский республиканский социально-педагогический колледж»",
        "СПО",
        ("БПОУ УР «Удмуртский республиканский социально-педагогический колледж»",),
    ),
    (
        "Ижевск", "АПОУ УР «Строительный техникум»", "СПО",
        ("АПОУ УР «Строительный техникум»",),
    ),
    (
        "Ижевск", "ФГБОУ ВО «Ижевская государственная медицинский университет»", "ВО",
        ("ФГБОУ ВО «Ижевская государственная медицинская академия»",),
    ),
    (
        "Ижевск", "КПОУ УР Республиканский музыкальный колледж»", "СПО",
        ("КПОУ УР «Республиканский музыкальный колледж»",),
    ),
    (
        "Ижевск",
        "БПОУ УР «Ижевский индустриальный техникум имени Евгения Фёдоровича Драгунова»",
        "СПО",
        (
            "БПОУ УР «Ижевский индустриальный техникум имени Евгения Фёдоровича "
            "Драгунова»",
        ),
    ),
    (
        "Ижевск",
        "Ижевский институт (филиал) Всероссийского государственного университета юстиции "
        "(РПА Минюста России)",
        "ВО",
        (
            "Ижевский институт (филиал) ВГУЮ (РПА Минюста России)",
            "Министерство юстиции Российской Федерации",
        ),
    ),
    (
        "Ижевск", "УдГУ", "ВО",
        ("ФГБОУ ВО «Удмуртский государственный университет»",),
    ),
    (
        "Ижевск", "УдГАУ", "ВО",
        ("ФГБОУ ВО «Удмуртский государственный аграрный университет»",),
    ),
    (
        "Ижевск", "ИжГТУ", "ВО",
        (
            "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. "
            "Калашникова»",
        ),
    ),
    (
        "Ижевск", "БПОУ УР «Ижевский автотранспортный техникум»", "СПО",
        ("БПОУ УР «Ижевский автотранспортный техникум»",),
    ),
    (
        "Ижевск", "ФГБОУ ВО «Приволжский государственный университет путей сообщения»", "ВО",
        ("ФГБОУ ВО «Приволжский государственный университет путей сообщения»",),
    ),
    (
        "Камбарка",
        "Камбарский машиностроительный колледж. Филиал Ижевского государственного "
        "технического университета им. М.Т. Калашникова.",
        "СПО",
        (
            "Камбарский Машиностроительный Колледж (филиал)",
            "Камбарский машиностроительный колледж. Филиал Ижевского государственного "
            "технического университета им. М.Т. Калашникова.",
            "Камбарский филиал ФГБОУ ВО «Ижевский государственный технический университет "
            "имени М.Т. Калашникова»",
            "ФГБОУ ВО «Ижевский государственный технический университет имени М.Т. "
            "Калашникова» Камбарский филиал",
            "Камбарский филиал ФГБОУ ВО «Ижевский государственный технический университет "
            "имени М.Т. Калашникова»Глазовский инженерно-экономический институт(филиал) "
            "ФГБОУ ВО «ИжГТУ имени М.Т. Калашникова»",
        ),
    ),
    (
        "Кез", 'БПОУ УР "Дебесский политехникум"', "СПО",
        ("Филиал БПОУ УР «Дебесский политехникум» п. Кез",),
    ),
    (
        "Можга", "БПОУ УР «Ижевский промышленно-экономический колледж» в г.Можга", "СПО",
        (
            "Филиал АПОУ УР Ижевский промышленно-экономический колледж в г.Можга",


            
            "БПОУ УР «Ижевский промышленно-экономический колледж» в г. Можга",
        ),
    ),
    (
        "Можга", "БПОУ УР «Можгинский педагогический колледж имени Т.К. Борисова»", "СПО",
        ("БПОУ УР «Можгинский педагогический колледж имени Т.К. Борисова»",),
    ),
    (
        "Можга", "БПОУ УР «Можгинский агропромышленный колледж»", "СПО",
        ("БПОУ УР «Можгинский агропромышленный колледж»",),
    ),
    (
        "Можга", "Можгинский филиал Республиканского медицинского колледжа", "СПО",
        (
            "Можгинский филиал АПОУ УР Республиканский медицинский колледж имени Героя "
            "Советского Союза Ф.А. Пушиной",
        ),
    ),
    (
        "Сарапул", "Сарапульский техникум машиностроения и информационных технологий", "СПО",
        ("Сарапульский техникум машиностроения и информационных технологий",),
    ),
    (
        "Сарапул", "БПОУ УР «Сарапульский политехнический техникум»", "СПО",
        ("БПОУ УР «Сарапульский политехнический техникум»",),
    ),
    (
        "Сарапул", "БПОУ УР «Сарапульский многопрофильный колледж»", "СПО",
        ("БПОУ УР «Сарапульский многопрофильный колледж»",),
    ),
    (
        "Сарапул",
        "БПОУ УР «Сарапульский колледж социально-педагогических технологий сервис»",
        "СПО",
        (
            "БПОУ УР «Сарапульский колледж социально-педагогических технологий и сервиса»",
        ),
    ),
    (
        "Сарапул", "Медицинский колледж филиал в г.Сарапуле", "СПО",
        (
            "Сарапульский филиал АПОУ УР Республиканский медицинский колледж имени Героя "
            "Советского Союза Ф.А. Пушиной",
        ),
    ),
    (
        "Сюмси", "БПОУ УР «Сюмсинский техникум лесного и сельского хозяйства»", "СПО",
        ("БПОУ УР «Сюмсинский техникум лесного и сельского хозяйства»",),
    ),
    (
        "Ува", "БПОУ УР «Увинский профессиональный колледж»", "СПО",
        ("БПОУ УР «Увинский профессиональный колледж»",),
    ),
    (
        "Яр", "БПОУ УР «Ярский политехникум»", "СПО",
        ("БПОУ УР «Ярский политехникум»",),
    ),
)

REPORT_INSTITUTION_TO_FORM = {}

for _form_index, (_form_district, _form_name, _form_level, _form_sources) in enumerate(REPORT_FORM_ROWS):
    for _form_source in _form_sources:
        REPORT_INSTITUTION_TO_FORM[_normalize_institution_name(_form_source)] = _form_index

def _resolve_form_index(institution):
    """Номер строки формы для заведения из анкеты; терпимо к написанию названия."""
    key = _normalize_institution_name(institution)
    if not key:
        return None
    form_index = REPORT_INSTITUTION_TO_FORM.get(key)
    if form_index is not None:
        return form_index
    alias_target = INSTITUTION_ALIASES_NORMALIZED.get(key)
    if alias_target:
        return REPORT_INSTITUTION_TO_FORM.get(_normalize_institution_name(alias_target))
    close = difflib.get_close_matches(key, REPORT_INSTITUTION_TO_FORM, n=1, cutoff=0.9)
    if close:
        form_index = REPORT_INSTITUTION_TO_FORM[close[0]]
        log.warning(
            "Заведение %r отнесено к строке формы %r", institution, REPORT_FORM_ROWS[form_index][1]
        )
        return form_index
    return None

def _form_level_metrics(level_rows):
    """Показатели графы формы для одной группы студентов (ПОО или ВО)."""
    risk_rows = [r for r in level_rows if calculate_scores(dict(r))[1] >= REPORT_RISK_THRESHOLD]
    graduate_rows = [r for r in level_rows if _is_yes(r.get("graduate"))]
    risk_graduate_rows = [r for r in risk_rows if _is_yes(r.get("graduate"))]
    return {
        "assessed": len(level_rows),
        "graduates": len(graduate_rows),
        "risk": len(risk_rows),
        "risk_special": sum(1 for r in risk_rows if _has_special_circumstances(r)),
        "risk_graduates": len(risk_graduate_rows),
        "risk_graduates_special": sum(
            1 for r in risk_graduate_rows if _has_special_circumstances(r)
        ),
    }

def _form_metrics_values(metrics):
    """Шесть чисел графы: всего, из них выпускники, под риском и далее по форме."""
    return [
        metrics["assessed"], metrics["graduates"], metrics["risk"],
        metrics["risk_special"], metrics["risk_graduates"],
        metrics["risk_graduates_special"],
    ]

def _collect_form_stats(rows):
    """Разложить анкеты по строкам формы; анкеты вне формы не учитываются.

    Уровень берём из самой формы (графы ПОО или ОО ВО), а не из названия
    заведения: так цифры всегда попадают в те графы, что размечены в шаблоне.
    """
    stats = [{"СПО": [], "ВО": [], "Не указано": []} for _ in REPORT_FORM_ROWS]
    for row in rows:
        form_index = _resolve_form_index(row.get("institution"))
        if form_index is None:
            continue
        stats[form_index][REPORT_FORM_ROWS[form_index][2]].append(row)
    return stats

def _count_rows_outside_form(rows):
    """Сколько анкет не нашло себе строку в форме (такого заведения в перечне нет)."""
    return sum(
        1 for row in rows
        if _resolve_form_index(row.get("institution")) is None
    )

def _count_unfinished_surveys(today_only=False):
    """Сколько человек начали анкету, но так и не дошли до конца.

    Учтены только те, кто ни разу не завершил анкету: если человек уже
    заполнил её когда-то (есть created_at), он в форму попадает.
    """
    conn = get_db()
    try:
        c = conn.cursor()
        sql = (
            "SELECT COUNT(*) FROM progress p "
            "LEFT JOIN answers a ON a.user_id = p.user_id "
            "WHERE p.started <> 2 AND p.step_index < %s AND a.created_at IS NULL"
        )
        params = [len(STEPS)]
        if today_only:
            sql += " AND p.started_at::date = %s"
            params.append(date.today())
        c.execute(sql, tuple(params))
        row = c.fetchone()
        return int(row[0]) if row else 0
    finally:
        conn.close()

def _write_report_form_sheet(ws, stats):
    """Лист с заполненной формой: шапка шаблона, номера граф и строки заведений."""
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(bold=True, size=10)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for coordinate, text in REPORT_FORM_HEADERS.items():
        cell = ws[coordinate]
        cell.value = text
    for merged_range in REPORT_FORM_MERGES:
        ws.merge_cells(merged_range)

    for col_idx, label in enumerate(REPORT_COLUMN_LABELS, start=3):
        ws.cell(row=REPORT_HEADER_ROWS, column=col_idx, value=label)

    first_data_row = REPORT_HEADER_ROWS + 1
    for offset, (district, name, form_level, _sources) in enumerate(REPORT_FORM_ROWS):
        excel_row = first_data_row + offset
        ws.cell(row=excel_row, column=1, value=district)
        ws.cell(row=excel_row, column=2, value=name)
        spo_values = _form_metrics_values(_form_level_metrics(stats[offset]["СПО"]))
        vo_values = _form_metrics_values(_form_level_metrics(stats[offset]["ВО"]))
        empty_marker = [REPORT_EMPTY_MARKER] * 6
        if form_level == "ВО":
            # ВУЗу нечего показывать в графах ПОО, если среди его анкет нет студентов ПОО.
            spo_cells = spo_values if stats[offset]["СПО"] else empty_marker
            vo_cells = vo_values
        else:
            spo_cells = spo_values
            vo_cells = vo_values if stats[offset]["ВО"] else empty_marker
        for col_idx, value in enumerate(list(spo_cells) + list(vo_cells), start=3):
            ws.cell(row=excel_row, column=col_idx, value=value)
        name_lines = max(1, -(-len(name) // 38))
        ws.row_dimensions[excel_row].height = max(31.5, 15.0 * name_lines + 3)

    last_data_row = first_data_row + len(REPORT_FORM_ROWS) - 1

    # «Место на-хождение» объединяем по группам одного района, как в шаблоне.
    group_start = 0
    districts = [form_row[0] for form_row in REPORT_FORM_ROWS]
    for index in range(1, len(districts) + 1):
        if index == len(districts) or districts[index] != districts[group_start]:
            if index - group_start > 1:
                ws.merge_cells(
                    start_row=first_data_row + group_start, start_column=1,
                    end_row=first_data_row + index - 1, end_column=1
                )
            group_start = index

    empty_fill = PatternFill(
        start_color=REPORT_EMPTY_FILL_COLOR,
        end_color=REPORT_EMPTY_FILL_COLOR,
        fill_type="solid"
    )
    for cells_row in ws.iter_rows(
        min_row=1, max_row=last_data_row, min_col=1, max_col=14
    ):
        for cell in cells_row:
            cell.border = border
            if cell.row <= REPORT_HEADER_ROWS:
                cell.font = header_font
                cell.alignment = center
            elif cell.column == 2:
                cell.alignment = Alignment(
                    horizontal="justify", vertical="center", wrap_text=True
                )
            else:
                cell.alignment = center
            # Графы с пометкой «х» (информации нет) заливаем серым.
            if cell.row > REPORT_HEADER_ROWS and cell.value == REPORT_EMPTY_MARKER:
                cell.fill = empty_fill

    ws.row_dimensions[1].height = 56.25
    ws.row_dimensions[4].height = 77.25
    for column, width in REPORT_FORM_WIDTHS.items():
        ws.column_dimensions[column].width = width

    ws.print_title_rows = f"1:{REPORT_HEADER_ROWS}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

def _write_report_summary_row(
    ws, row, label, rows, border, center, bold=False, fill=None, indent=0
):
    """Записать строку сводки: уровень/курс и те же шесть показателей."""
    values = [label] + _form_metrics_values(_form_level_metrics(rows))
    for col_idx, value in enumerate(values, start=1):
        cell = ws.cell(row=row, column=col_idx, value=value)
        cell.alignment = center
        cell.border = border
        if bold:
            cell.font = Font(bold=True)
        if fill is not None:
            cell.fill = fill
    if indent:
        ws.cell(row=row, column=1).alignment = Alignment(
            horizontal="left", vertical="center", indent=indent
        )

def _write_report_summary_sheet(ws, stats, skipped, today_only):
    """Сводка по уровням обучения и сколько человек не попало в форму."""
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    ws["A1"] = f"Сводка к отчёту «{REPORT_TITLE}»"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    ws["A3"] = (
        f"Учтены анкеты за {date.today().strftime('%d.%m.%Y')}"
        if today_only else "Учтены все анкеты из базы"
    )

    headers = (
        "Уровень обучения",
        "Анкет, чел.",
        "Из них выпускных курсов",
        "Под риском нетрудоустройства (5 и более баллов)",
        "из них призывающихся на военную службу или собирающихся осуществлять "
        "уход за ребенком",
        "из них студентов выпускных курсов",
        "из них призывающихся на военную службу или собирающихся осуществлять "
        "уход за ребенком",
    )
    header_row = 5
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(bold=True, size=10)
        cell.alignment = center
        cell.border = border
        cell.fill = header_fill

    grouped = _grouped_report_rows(stats)
    totals = grouped["СПО"] + grouped["ВО"] + grouped["Не указано"]
    levels = [
        level for level in ("СПО", "ВО", "Не указано") if grouped[level]
    ]

    level_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    total_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    excel_row = header_row
    for level in levels:
        level_rows = grouped[level]
        excel_row += 1
        _write_report_summary_row(
            ws, excel_row, level, level_rows, border, center,
            bold=True, fill=level_fill
        )
        # Под уровнем — только те курсы, по которым есть анкеты.
        for course_label in COURSE_LABELS:
            course_rows = [
                r for r in level_rows if _course_label(r) == course_label
            ]
            if not course_rows:
                continue
            excel_row += 1
            _write_report_summary_row(
                ws, excel_row, f"{level} {course_label}", course_rows,
                border, center, indent=1
            )

    excel_row += 1
    _write_report_summary_row(
        ws, excel_row, "ИТОГО", totals, border, center,
        bold=True, fill=total_fill
    )

    # Сколько человек осталось за рамками формы: не завершили анкету или их
    # заведения нет в перечне.
    excel_row += 2
    ws.cell(row=excel_row, column=1, value="Не попали в форму отчёта").font = Font(
        bold=True, size=11
    )
    for label, value in (
        ("Начали, но не завершили анкету, чел.", skipped["unfinished"]),
        ("Анкет с заведением, которого нет в форме, чел.", skipped["outside_form"]),
    ):
        excel_row += 1
        label_cell = ws.cell(row=excel_row, column=1, value=label)
        label_cell.alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )
        label_cell.border = border
        value_cell = ws.cell(row=excel_row, column=2, value=value)
        value_cell.alignment = center
        value_cell.border = border

    for column, width in {
        "A": 46, "B": 12, "C": 14, "D": 20, "E": 26, "F": 16, "G": 26
    }.items():
        ws.column_dimensions[column].width = width

def _grouped_report_rows(stats):
    """Собрать строки отчёта по уровням обучения (СПО, ВО, Не указано)."""
    grouped = {"СПО": [], "ВО": [], "Не указано": []}
    for row_stats in stats:
        for level, level_rows in row_stats.items():
            grouped[level].extend(level_rows)
    return grouped

def _build_report_workbook(rows, today_only=False, unfinished_count=0):
    """Собрать книгу отчёта (форма и сводка с разбивкой по курсам)."""
    stats = _collect_form_stats(rows)
    skipped = {
        "unfinished": unfinished_count,
        "outside_form": _count_rows_outside_form(rows),
    }
    wb = Workbook()
    form_ws = wb.active
    form_ws.title = REPORT_FORM_SHEET
    _write_report_form_sheet(form_ws, stats)
    _write_report_summary_sheet(
        wb.create_sheet(title=REPORT_SUMMARY_SHEET), stats, skipped, today_only
    )

    fd, path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    wb.save(path)
    if not os.path.exists(path) or os.path.getsize(path) == 0:
        raise RuntimeError("Не удалось создать файл отчёта.")
    return path

def _report_message_text(stats, today_only):
    spo_rows = [row for row_stats in stats for row in row_stats["СПО"]]
    vo_rows = [row for row_stats in stats for row in row_stats["ВО"]]
    form_rows = spo_rows + vo_rows
    period = "за сегодня" if today_only else "за весь период"
    return (
        "📋 Отчёт по форме " + period + ":\n"
        + f"Всего анкет: {len(form_rows)} (ПОО — {len(spo_rows)}, ВО — {len(vo_rows)})"
    )


async def report_to_max(session, chat_id, today_only=False, user_id=None):
    """Сформировать и отправить админу заполненную форму отчёта (MAX)."""
    rows = _fetch_answers(today_only)

    if not rows:
        await send_message(
            session, chat_id,
            MESSAGES["no_data_report_today"] if today_only else MESSAGES["no_data_report"],
            user_id=user_id,
        )
        return True

    stats = _collect_form_stats(rows)
    unfinished_count = _count_unfinished_surveys(today_only)
    path = None
    try:
        path = _build_report_workbook(rows, today_only, unfinished_count)
        size = os.path.getsize(path)
        log.info("Отчёт: файл готов chat_id=%s rows=%s size=%s байт", chat_id, len(rows), size)
        title = (
            f"Отчёт за {date.today().strftime('%d.%m.%Y')}"
            if today_only else "Отчёт о риске нетрудоустройства"
        )
        result = await api_upload_file(session, path, title + ".xlsx")
        token = result.get("token")
        if not token:
            raise RuntimeError(f"Нет token в ответе upload: {result}")
        attachments = [{"type": "file", "payload": {"token": token}}]
        await api_send_message(
            session, chat_id,
            _report_message_text(stats, today_only),
            attachments, user_id,
        )
        log.info("Отчёт: отправлен chat_id=%s", chat_id)
        return True
    except Exception as exc:
        log.exception("Не удалось сформировать/отправить отчёт для chat_id=%s", chat_id)
        try:
            await send_message(
                session, chat_id,
                "❌ Не удалось сформировать или отправить отчёт. Подробности в журнале.",
                user_id=user_id,
            )
        except Exception:
            log.exception("Не удалось отправить сообщение об ошибке отчёта")
    finally:
        if path:
            try:
                os.remove(path)
            except OSError:
                log.warning("Не удалось удалить временный файл отчёта: %s", path)

# ----------------- ОСНОВНАЯ ЛОГИКА -----------------
async def handle_message(session, chat_id, db_id, text, user_id=None, attachments=None):
    log.info("handle_message: chat_id=%s, db_id=%s, text=%r", chat_id, db_id, text[:50])

    text_lower = text.lower()
    _normalized = " ".join(text.strip().lower().split())

    # --- /работа: диалог загрузки истории работы (файл/текст/подтверждение) ---
    if await _handle_work_import_command(session, chat_id, db_id, text, text_lower,
                                         _normalized, attachments, user_id=user_id):
        return

    # --- /отчет: форма «Оценка риска нетрудоустройства» ---
    if text_lower.startswith("/отчет") or text_lower.startswith("/отчёт") or text_lower.startswith("/report"):
        if abs(db_id) in ADMIN_IDS:
            today_only = "сегодня" in text_lower or "today" in text_lower
            asyncio.create_task(report_to_max(session, chat_id, today_only=today_only, user_id=user_id))
        else:
            await send_message(session, chat_id, MESSAGES["admin_only"], user_id=user_id)
        return

    # --- /Ижевск, /город Ижевск [период] ---
    if _is_city_export_command(text):
        if abs(db_id) in ADMIN_IDS:
            city = _city_from_export_command(text)
            if city is None:
                await send_message(session, chat_id, _city_export_help_text(), user_id=user_id)
                return
            try:
                period = _parse_export_period(text)
            except ValueError as exc:
                await send_message(session, chat_id, f"Не понял период: {exc}", user_id=user_id)
                return
            date_from, date_to = (period if period else (None, None))
            await export_to_max(session, chat_id, user_id=user_id, city=city,
                                date_from=date_from, date_to=date_to)
        else:
            await send_message(session, chat_id, MESSAGES["admin_only"], user_id=user_id)
        return

    # --- /export, /export today, /выгрузить [период] ---
    if text_lower.startswith("/export") or text_lower.startswith("/выгрузить"):
        if abs(db_id) not in ADMIN_IDS:
            await send_message(session, chat_id, MESSAGES["admin_only"], user_id=user_id)
            return
        today_only = "today" in text_lower or "сегодня" in text_lower
        try:
            period = _parse_export_period(text)
        except ValueError as exc:
            await send_message(session, chat_id, f"Не понял период: {exc}", user_id=user_id)
            return
        date_from, date_to = (period if period else (None, None))
        await export_to_max(session, chat_id, today_only=today_only, user_id=user_id,
                            date_from=date_from, date_to=date_to)
        return

    if text_lower == "/restart":
        set_progress(db_id, 0, 0, 0)
        await send_message(session, chat_id, "Анкета сброшена. Нажмите «Начать анкету».", keyboard_type="start", user_id=user_id)
        return

    if text == "🔄 Пройти заново":
        set_progress(db_id, 0, 0, 0)
        await send_message(session, chat_id, MESSAGES["welcome"], keyboard_type="start", user_id=user_id)
        return

    step_index, uni_page, started = get_progress(db_id)

    if started == 0:
        if text == "Начать анкету":
            set_progress(db_id, 0, 0, 1)
            await ask_step(session, chat_id, db_id, STEPS[0], user_id=user_id)
        else:
            await send_message(session, chat_id, MESSAGES["welcome"], keyboard_type="start", user_id=user_id)
        return

    if started == 2 or step_index >= len(STEPS):
        await send_message(session, chat_id, MESSAGES["already_finished"], keyboard_type="restart", user_id=user_id)
        return

    step_key = STEPS[step_index]

    if step_key == "institution":
        if text.lower() in ["далее", ">", "следующий"]:
            max_page = (len(UNIVERSITIES) - 1) // ITEMS_PER_PAGE
            if uni_page < max_page:
                set_progress(db_id, step_index, uni_page + 1, 1)
                await ask_university_page(session, chat_id, db_id, uni_page + 1, user_id)
            else:
                await send_message(session, chat_id, "Это последняя страница.", user_id=user_id)
                await ask_university_page(session, chat_id, db_id, uni_page, user_id)
            return
        elif text.lower() in ["назад", "<", "←"]:
            if uni_page > 0:
                set_progress(db_id, step_index, uni_page - 1, 1)
                await ask_university_page(session, chat_id, db_id, uni_page - 1, user_id)
            else:
                await send_message(session, chat_id, "Это первая страница.", user_id=user_id)
                await ask_university_page(session, chat_id, db_id, uni_page, user_id)
            return
        if text.isdigit():
            idx = int(text) - 1
            if 0 <= idx < len(UNIVERSITIES):
                save_answer(db_id, "institution", UNIVERSITIES[idx])
                await advance_step(session, chat_id, db_id, step_index, user_id)
                return
        await send_message(session, chat_id, "Пожалуйста, введите номер учебного заведения из списка или используйте «далее» / «назад».", user_id=user_id)
        await ask_university_page(session, chat_id, db_id, uni_page, user_id)
        return

    if step_key == "contacts":
        ok, value = validate_contact(text)
        if ok:
            save_answer(db_id, "contacts", value)
            await advance_step(session, chat_id, db_id, step_index, user_id)
        else:
            await send_message(session, chat_id, MESSAGES["invalid_contact"], user_id=user_id)
        return

    if step_key in OPTIONS:
        opts = OPTIONS[step_key]
        if step_key == "consent":
            n = parse_single_number(text, len(opts))
            if n is None:
                await send_message(session, chat_id, MESSAGES["invalid_number"].format(len(opts)), user_id=user_id)
                return
            is_consent = (n == 1)
            conn = get_db()
            c = conn.cursor()
            c.execute("INSERT INTO answers (user_id) VALUES (%s) ON CONFLICT (user_id) DO NOTHING", (db_id,))
            c.execute("UPDATE answers SET consent_status=%s WHERE user_id=%s", (is_consent, db_id))
            conn.commit()
            conn.close()
            await advance_step(session, chat_id, db_id, step_index, user_id)
            return
        if step_key in MULTI_STEPS:
            nums = parse_multi_numbers(text, len(opts))
            if nums is None:
                await send_message(session, chat_id, MESSAGES["invalid_multi"].format(len(opts)), user_id=user_id)
                return
            label = "; ".join(opts[n - 1] for n in nums)
            save_answer(db_id, STEP_TO_DB[step_key], label)
        else:
            n = parse_single_number(text, len(opts))
            if n is None:
                await send_message(session, chat_id, MESSAGES["invalid_number"].format(len(opts)), user_id=user_id)
                return
            save_answer(db_id, STEP_TO_DB[step_key], opts[n - 1])
        await advance_step(session, chat_id, db_id, step_index, user_id)
        return

    if step_key not in ["post_plans", "help_needed"]:
        if len(text) < 2:
            await send_message(session, chat_id, "Пожалуйста, введите более развёрнутый ответ.", user_id=user_id)
            return

    save_answer(db_id, STEP_TO_DB[step_key], text)
    await advance_step(session, chat_id, db_id, step_index, user_id)

# ----------------- ОБРАБОТКА СОБЫТИЙ -----------------
async def handle_update(session, update):
    update_type = update.get("update_type", "")
    log.info("=== Получено событие: %s ===", update_type)
    log.debug("Полное событие: %s", json.dumps(update, ensure_ascii=False, indent=2))

    if update_type == "bot_started":
        chat = update.get("chat", {})
        chat_id = chat.get("chat_id") if chat else None
        user = update.get("user", {})
        user_id = user.get("user_id") if user else None

        target = chat_id if chat_id else user_id
        if not target:
            log.error("bot_started: не найден ни chat_id, ни user_id!")
            return

        await send_message(session, target, MESSAGES["welcome"], keyboard_type="start",
                            user_id=user_id if not chat_id else None)
        return

    if update_type == "message_created":
        message = update.get("message", {})
        body = message.get("body", {})
        text = body.get("text", "").strip()
        attachments = body.get("attachments") or []

        if not text and not attachments:
            log.warning("message_created: пустой текст и нет вложений")
            return

        recipient = message.get("recipient", {})
        chat_id = recipient.get("chat_id")
        sender = message.get("sender", {})
        user_id = sender.get("user_id")

        log.info("message_created: text=%r, chat_id=%s, user_id=%s", text[:80], chat_id, user_id)

        target = chat_id if chat_id else user_id
        if not target:
            log.error("message_created: не найден ни chat_id, ни user_id!")
            return

        send_user_id = user_id if not chat_id else None
        db_id = to_db_id(target)

        try:
            await handle_message(session, target, db_id, text, user_id=send_user_id,
                                 attachments=attachments)
        except Exception as e:
            log.error("Ошибка обработки сообщения: %s", e, exc_info=True)
        return

    log.info("Неизвестный тип события: %s", update_type)

# ----------------- ОБРАБОТКА НЕПРОЧИТАННЫХ ПРИ ЗАПУСКЕ -----------------
async def process_unread_on_startup(session, old_updates, bot_user_id):
    """
    При запуске обрабатывает только те старые сообщения, на которые бот ещё не ответил.
    Для каждого уникального chat_id берёт историю через GET /messages и проверяет:
    если последнее сообщение от бота — пропускаем (уже ответили).
    Если от пользователя — обрабатываем.
    """
    if not old_updates:
        log.info("Старых обновлений нет.")
        return

    # Группируем по chat_id, берём последнее сообщение от пользователя из старых апдейтов
    chat_last_msg = {}  # chat_id -> (text, user_id_for_send)

    for update in old_updates:
        update_type = update.get("update_type", "")

        if update_type == "bot_started":
            chat = update.get("chat", {})
            chat_id = chat.get("chat_id") if chat else None
            user = update.get("user", {})
            user_id = user.get("user_id") if user else None
            target = chat_id if chat_id else user_id
            if target:
                chat_last_msg[target] = ("__bot_started__", user_id if not chat_id else None)
            continue

        if update_type == "message_created":
            message = update.get("message", {})
            body = message.get("body", {})
            text = body.get("text", "").strip()
            if not text:
                continue
            recipient = message.get("recipient", {})
            chat_id = recipient.get("chat_id")
            sender = message.get("sender", {})
            user_id = sender.get("user_id")
            target = chat_id if chat_id else user_id
            if target:
                send_user_id = user_id if not chat_id else None
                chat_last_msg[target] = (text, send_user_id)
            continue

    if not chat_last_msg:
        log.info("Нет сообщений для проверки.")
        return

    processed = 0
    skipped = 0

    for target, (text, send_user_id) in chat_last_msg.items():
        # bot_started — всегда показываем приветствие
        if text == "__bot_started__":
            log.info("Обрабатываю bot_started для %s", target)
            db_id = to_db_id(target)
            try:
                await send_message(session, target, MESSAGES["welcome"], keyboard_type="start",
                                   user_id=send_user_id)
                processed += 1
            except Exception as e:
                log.error("Ошибка обработки bot_started: %s", e)
            await asyncio.sleep(0.3)
            continue

        # Для message_created — проверяем историю чата
        if bot_user_id:
            messages = await api_get_chat_messages(session, target, count=5)
            if messages:
                # Сообщения идут от новых к старым — первое самое свежее
                last_msg = messages[0]
                # Проверяем, от кого последнее сообщение
                # В GET /messages ответе поле может называться "from" или "sender"
                from_obj = last_msg.get("from") or last_msg.get("sender") or {}
                from_user_id = from_obj.get("user_id")

                if from_user_id == bot_user_id:
                    # Последнее сообщение от бота — уже ответили, пропускаем
                    log.info("Чат %s: последнее сообщение от бота — пропускаю", target)
                    skipped += 1
                    continue

        # Если не удалось получить историю или последнее сообщение от пользователя — обрабатываем
        log.info("Чат %s: последнее сообщение от пользователя — обрабатываю", target)
        db_id = to_db_id(target)
        try:
            await handle_message(session, target, db_id, text, user_id=send_user_id)
            processed += 1
        except Exception as e:
            log.error("Ошибка обработки старого сообщения для %s: %s", target, e)

        await asyncio.sleep(0.3)

    log.info("Обработано при запуске: %d, пропущено (бот уже ответил): %d", processed, skipped)

# ----------------- ЗАПУСК -----------------
async def main():
    init_db()
    log.info("=== MAX бот запускается ===")
    log.info("Токен: %s...%s", MAX_TOKEN[:8], MAX_TOKEN[-4:])
    log.info("Base URL: %s", BASE_URL)

    bot_start_time = time.time()
    log.info("Время старта: %s", time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(bot_start_time)))

    certs_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "full_certs.pem")
    # Доверяем и стандартным корням (certifi: Let's Encrypt и др.),
    # и сертификатам Минцифры (положитель платформы MAX).
    # MAX API (platform-api2.max.ru) — Минцифры, а CDN загрузки (fu.oneme.ru) — Let's Encrypt.
    ssl_context = ssl.create_default_context(cafile=certifi.where())
    if os.path.exists(certs_path):
        try:
            ssl_context.load_verify_locations(cafile=certs_path)
            log.info("Дополнительно загружены сертификаты: %s", certs_path)
        except Exception as cert_err:
            log.warning("Не удалось загрузить full_certs.pem (%s): %s", certs_path, cert_err)
    else:
        log.warning("Файл full_certs.pem не найден по пути: %s", certs_path)

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    async with aiohttp.ClientSession(connector=connector) as session:
        # Удаляем webhook
        log.info("Удаляю webhook (DELETE /subscriptions)...")
        try:
            async with session.delete(
                f"{BASE_URL}/subscriptions",
                headers={"Authorization": MAX_TOKEN}
            ) as resp:
                log.info("DELETE /subscriptions -> статус %s", resp.status)
                resp_text = await resp.text()
                log.info("Ответ: %s", resp_text)
        except Exception as e:
            log.error("Ошибка при удалении webhook: %s", e)

        await asyncio.sleep(1)

        # Получаем user_id бота для проверки авторства сообщений
        log.info("Получаю информацию о боте (GET /me)...")
        bot_user_id = await api_get_bot_info(session)

        # Собираем все накопленные обновления при старте
        log.info("=== Собираю накопленные обновления ===")
        marker = None
        old_updates = []

        # Делаем несколько запросов чтобы выкачать все накопленные апдейты
        for _ in range(10):
            data = await api_get_updates(session, marker)
            new_marker = data.get("marker")
            if new_marker is not None:
                marker = new_marker
            updates = data.get("updates", [])
            if not updates:
                break
            for update in updates:
                ts = update.get("timestamp")
                if ts and ts < bot_start_time:
                    old_updates.append(update)
                # Если есть свежие среди первой пачки — тоже сохраняем
            if len(updates) < 100:
                break
            await asyncio.sleep(0.2)

        log.info("Собрано старых обновлений: %d", len(old_updates))

        # Обрабатываем только те, на которые бот ещё не ответил
        if old_updates:
            log.info("Проверяю непрочитанные диалоги...")
            await process_unread_on_startup(session, old_updates, bot_user_id)

        log.info("=== Polling запущен. Ожидание сообщений... ===")

        poll_count = 0
        while True:
            try:
                poll_count += 1
                data = await api_get_updates(session, marker)

                new_marker = data.get("marker")
                if new_marker is not None:
                    marker = new_marker

                updates = data.get("updates", [])

                if poll_count % 10 == 0:
                    log.info("Poll #%d: получено %d обновлений, marker=%s",
                             poll_count, len(updates), marker)

                if updates:
                    log.info("Получено %d обновлений", len(updates))

                for update in updates:
                    try:
                        await handle_update(session, update)
                    except Exception as e:
                        log.error("Ошибка обработки update: %s", e, exc_info=True)

            except asyncio.TimeoutError:
                continue
            except Exception as e:
                log.error("Ошибка polling: %s", e)
                await asyncio.sleep(5)

if __name__ == "__main__":
    asyncio.run(main())
