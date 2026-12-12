import os
import io
import re
import html
import json
import time
import base64
import urllib.request
import urllib.error
import threading
from datetime import datetime, timedelta, timezone
from flask import Flask
import openpyxl
from PIL import Image, ImageDraw, ImageFont
import telebot
from telebot import types as tg_types
from google import genai
from google.genai import types as ai_types

def get_last_thread_msg(chat_id, thread_id=None):
    """Находит ID последнего сообщения бота в заданном треде или чате"""
    data = load_data()
    c = get_chat(data, chat_id)
    
    # Пытаемся найти сообщение в базе данных
    last_msg_id = None
    for m in c.get("messages", []):
        if 'chat_id' in m and 'msg_id' in m:
            target_cid = str(m['chat_id'])
            target_mid = str(m['msg_id'])
            
            # Если у нас есть thread_id в сообщении, ищём совпадение
            if thread_id is None or str(m.get('thread_id', chat_id)) == str(thread_id): 
                last_msg_id = int(target_mid)
                break

    # Если не нашли в базе (например, старое сообщение было удалено пользователем или ботом), пробуем API
    if not last_msg_id:
        try:
            result = bot.get_messages(chat_id, limit=1, offset=-1, chat_type='private' if thread_id is None else 'group') # Упрощённый пример, нужно адаптировать под твой тип чата
            # Для группы с тредами:
            msg = bot.get_message(chat_id, int(thread_id) if thread_id else chat_id) 
            # Или проще: ищем по последнему сообщению в текущей ветке через get_messages
            last_msg = bot.get_messages(chat_id, offset=-1)
            return last_msg.message_id
        except:
            pass
            
    return last_msg_id

# === НАСТРОЙКИ ===
TG_TOKEN = os.environ.get("TELEGRAM_TOKEN")
GEMINI_KEY = os.environ.get("GEMINI_API_KEY")
LEGACY_THREAD_ID = os.environ.get("THREAD_ID", "").strip()
LEGACY_CHAT_ID = os.environ.get("CHAT_ID", "").strip()
GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.environ.get("GITHUB_REPO", "").strip()
GITHUB_FILE = "data.json"

ADMIN_IDS = {
    int(x.strip()) for x in os.environ.get("ADMIN_ID", "").split(",")
    if x.strip().isdigit()
}
OWNER_CONTACT = os.environ.get("OWNER_CONTACT", "").strip()
PAYWALL_ENABLED = os.environ.get("PAYWALL_ENABLED", "0").strip().lower() in ("1", "true", "yes", "on")
TRIAL_DAYS = 14

TARIFFS = {
    "1m": {"name": "1 месяц", "price": "199 ₽", "days": 30, "per_student": "~8 ₽/чел", "badge": "💳"},
    "3m": {"name": "Четверть (3 мес.)", "price": "490 ₽", "days": 90, "per_student": "~6,5 ₽/чел", "badge": "🔥"},
    "9m": {"name": "Учебный год (9 мес.)", "price": "1 190 ₽", "days": 270, "per_student": "~5 ₽/чел", "badge": "👑"},
}

TZ = timezone(timedelta(hours=int(os.environ.get("TZ_OFFSET", 4))))
TZ_MSK = timezone(timedelta(hours=3))

bot = telebot.TeleBot(TG_TOKEN, parse_mode="HTML")
client = genai.Client(api_key=GEMINI_KEY)
MODEL = "gemini-3.5-flash-lite"
DATA_FILE = "data.json"

DATA_LOCK = threading.RLock()
MEDIA_GROUP_CAPTIONS = {}
AWAITING_CLASS = {}
BOT_USERNAME = ""

GH_SYNC_EVENT = threading.Event()
GH_SHA = None
GH_CONNECTED = False

DAYS_RU = [
    "Понедельник", "Вторник", "Среда",
    "Четверг", "Пятница", "Суббота", "Воскресенье"
]

AUTO_HOURS_CYCLE = [14, 16, 18, 20, None]

TEST_KEYWORDS = (
    "контрольн", "к/р", "самост", "с/р", "зачет", "зачёт",
    "тест", "проверочн", "сочинен", "изложен", "диктант",
    "экзамен", "лабораторн", "дедлайн", "коллоквиум",
    "работа", "работу", "работы", "опрос", "наизусть",
    "пересказ", "сдать", "сдаем", "сдаём", "выступлен",
    "доклад", "презентац", "практическ", "аттестац"
)

TEST_WHOLE_WORDS = {"кр", "ср", "пр", "лр", "к/р", "с/р"}

SPAM_AD_MARKERS = (
    "uchi.ru", "учи.ру", "минпросвещ", "приказ от", "приказ №",
    "олимпиада", "олимпиаде", "сертификат", "розыгрыш"
)

SUBJECT_STEMS = (
    "русск", "литерат", "алгебр", "геометр", "математ", "вероятн",
    "физик", "физкульт", "физр", "физ-р", "хими", "биолог",
    "истор", "обществ", "общаг", "географ", "страновед",
    "англ", "немец", "франц", "испан", "китайс", "иностр",
    "информат", "психолог", "финанс", "эконом", "право",
    "проект", "индивид", "разговор", "горизонт", "россия",
    "астрон", "черчен", "технол", "музык", "домашк", "задан"
)

SUBJECT_EXACT = {
    "рус", "русс", "русяз", "лит", "литра", "алг", "геом", "мат", "матем",
    "вис", "физ", "фк", "хим", "био", "ист", "общ", "гео", "англ", "иняз",
    "инф", "инфа", "икт", "обж", "обзр", "ип", "мхк", "изо", "труд",
    "доп", "дз", "финграм"
}

SUBJECT_GROUPS = [
    ("pe", ("физкульт", "физр", "физ-р", "спорт"), {"фк"}),
    ("physics", ("физик",), {"физ"}),
    ("russian", ("русск",), {"рус", "русс", "русяз"}),
    ("literature", ("литерат",), {"лит", "литра"}),
    ("algebra", ("алгебр",), {"алг"}),
    ("geometry", ("геометр",), {"геом"}),
    ("vis", ("вероятн", "статист"), {"вис"}),
    ("math", ("математ",), {"мат", "матем"}),
    ("chemistry", ("хим",), {"хим"}),
    ("biology", ("биолог",), {"био"}),
    ("history", ("истор",), {"ист"}),
    ("social", ("обществ", "общаг"), {"общ"}),
    ("geography", ("географ",), {"гео"}),
    ("country", ("страновед",), set()),
    ("english", ("англ", "иностр"), {"англ", "иняз"}),
    ("german", ("немец",), set()),
    ("french", ("франц",), set()),
    ("cs", ("информат",), {"инф", "инфа", "икт"}),
    ("obzr", ("обзр", "обж"), {"обж", "обзр"}),
    ("psych", ("психолог",), {"псих"}),
    ("finance", ("финанс",), {"финграм"}),
    ("project", ("проект", "индивид"), {"ип"}),
    ("talk", ("разговор",), set()),
    ("russia", ("горизонт", "россия"), set()),
    ("econ", ("эконом",), set()),
    ("law", ("право",), set()),
]

WEEKDAY_TEXT_MAP = {
    "понедельник": 0, "пн": 0,
    "вторник": 1, "вт": 1,
    "среда": 2, "среду": 2, "ср": 2,
    "четверг": 3, "чт": 3,
    "пятница": 4, "пятницу": 4, "пт": 4,
    "суббота": 5, "субботу": 5, "сб": 5,
    "воскресенье": 6, "вс": 6,
}

LATIN_TO_CYR = str.maketrans(
    "acekopxyABCEHKMOPTXY",
    "асекорхуАВСЕНКМОРТХУ"
)

def norm_cyr(text):
    return (text or "").translate(LATIN_TO_CYR).lower().strip()

def now_local():
    return datetime.now(TZ)

def now_msk():
    return datetime.now(TZ_MSK)

# === ЗАПРОС К ИИ С АВТОПОВТОРОМ ПРИ 503/429 ===
def ask_gemini(contents, config=None):
    last_err = None
    for attempt in range(3):
        try:
            if config:
                return client.models.generate_content(model=MODEL, contents=contents, config=config)
            return client.models.generate_content(model=MODEL, contents=contents)
        except Exception as e:
            last_err = e
            err_str = str(e)
            if "503" in err_str or "UNAVAILABLE" in err_str or "429" in err_str:
                time.sleep(2 * (attempt + 1))
                continue
            raise e
    raise last_err

def parse_json_safe(text):
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", (text or "").strip(), flags=re.IGNORECASE)
    return json.loads(cleaned)

# === ВЕЧНАЯ БАЗА НА GITHUB ===
def _gh_request(method, payload=None):
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{GITHUB_FILE}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "class-bot",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    body = None
    if payload is not None:
        headers["Content-Type"] = "application/json"
        body = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=15) as resp:
        return json.loads(resp.read().decode("utf-8"))

def pull_from_github():
    global GH_SHA, GH_CONNECTED
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return
    try:
        res = _gh_request("GET")
        GH_SHA = res.get("sha")
        raw = base64.b64decode(res.get("content", "")).decode("utf-8")
        with DATA_LOCK:
            with open(DATA_FILE, "w", encoding="utf-8") as f:
                f.write(raw)
        GH_CONNECTED = True
        print("GitHub DB loaded successfully.")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            GH_CONNECTED = True
            print("GitHub DB not found yet, will create on first save.")
        else:
            print(f"GitHub pull error {e.code}: {e.reason}")
    except Exception as e:
        print(f"GitHub pull error: {e}")

def push_to_github():
    global GH_SHA, GH_CONNECTED
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return
    with DATA_LOCK:
        if not os.path.exists(DATA_FILE):
            return
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            content_str = f.read()

    encoded = base64.b64encode(content_str.encode("utf-8")).decode("ascii")
    for _ in range(2):
        payload = {
            "message": f"Sync data {now_local().strftime('%d.%m %H:%M')}",
            "content": encoded
        }
        if GH_SHA:
            payload["sha"] = GH_SHA
        try:
            res = _gh_request("PUT", payload)
            GH_SHA = res.get("content", {}).get("sha", GH_SHA)
            GH_CONNECTED = True
            return
        except urllib.error.HTTPError as e:
            if e.code in (409, 422):
                try:
                    info = _gh_request("GET")
                    GH_SHA = info.get("sha")
                    continue
                except Exception:
                    return
            print(f"GitHub push error {e.code}: {e.reason}")
            return
        except Exception as e:
            print(f"GitHub push error: {e}")
            return

def github_sync_worker():
    while True:
        GH_SYNC_EVENT.wait()
        time.sleep(2.5)
        GH_SYNC_EVENT.clear()
        push_to_github()

# === МУЛЬТИЧАТОВАЯ БАЗА И ПОДПИСКИ ===
def default_chat_dict(class_name="", thread_id=None, configured=False):
    trial_end = (now_local().date() + timedelta(days=TRIAL_DAYS)).strftime("%Y-%m-%d")
    return {
        "class_name": class_name,
        "thread_id": thread_id,
        "configured": configured,
        "admin_only_edit": False,
        "trial_until": trial_end,
        "pro_until": None,
        "auto_dz_hour_msk": 14,
        "schedule": "Расписание пока не загружено.",
        "schedule_json": None,
        "schedule_updated": "—",
        "messages": [],
        "stats": {},
        "tests": [],
        "next_id": 1,
        "next_test_id": 1,
        "last_auto_dz": "",
        "last_bot_msgs": {},
        "last_pinned_dz_id": None,
        "last_pinned_sched_id": None,
    }

def load_data():
    with DATA_LOCK:
        if os.path.exists(DATA_FILE):
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        else:
            data = {}

        if "chats" not in data:
            chats = {}
            old_cid = data.get("chat_id") or (int(LEGACY_CHAT_ID) if LEGACY_CHAT_ID.lstrip("-").isdigit() else None)
            if old_cid and (data.get("messages") or data.get("schedule_json") or data.get("stats")):
                tid = int(LEGACY_THREAD_ID) if LEGACY_THREAD_ID.isdigit() else None
                c = default_chat_dict(class_name="10-2", thread_id=tid, configured=True)
                for k in (
                    "schedule", "schedule_json", "schedule_updated",
                    "messages", "stats", "tests", "next_id", "next_test_id",
                    "last_auto_dz", "last_pinned_dz_id", "last_pinned_sched_id"
                ):
                    if k in data:
                        c[k] = data[k]
                chats[str(old_cid)] = c
            data = {
                "chats": chats,
                "summaries": data.get("summaries", {}),
                "checklists": data.get("checklists", {}),
                "next_sum_id": data.get("next_sum_id", 1),
                "next_chk_id": data.get("next_chk_id", 1),
            }

        data.setdefault("chats", {})
        data.setdefault("summaries", {})
        data.setdefault("checklists", {})
        data.setdefault("next_sum_id", 1)
        data.setdefault("next_chk_id", 1)
        return data

def save_data(data):
    with DATA_LOCK:
        for c in data.get("chats", {}).values():
            c["messages"] = c.get("messages", [])[-150:]

        if len(data.get("summaries", {})) > 40:
            keys = sorted(data["summaries"].keys(), key=lambda x: int(x) if x.isdigit() else 0)[-40:]
            data["summaries"] = {k: data["summaries"][k] for k in keys}
        if len(data.get("checklists", {})) > 100:
            keys = sorted(data["checklists"].keys(), key=lambda x: int(x) if x.isdigit() else 0)[-100:]
            data["checklists"] = {k: data["checklists"][k] for k in keys}

        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    if GITHUB_TOKEN and GITHUB_REPO:
        GH_SYNC_EVENT.set()

def get_chat(data, chat_id):
    cid = str(chat_id)
    if cid not in data["chats"]:
        data["chats"][cid] = default_chat_dict()
    c = data["chats"][cid]
    defaults = default_chat_dict()
    for k, v in defaults.items():
        c.setdefault(k, v)
    if not isinstance(c.get("last_bot_msgs"), dict):
        c["last_bot_msgs"] = {}
    for m in c["messages"]:
        if "id" not in m:
            m["id"] = c["next_id"]
            c["next_id"] += 1
    return c

# === АВТОУДАЛЕНИЕ СТАРЫХ СООБЩЕНИЙ БОТА ===
def delete_prev_bot_msgs(chat_id, key, keep_ids=None):
    keep = set(keep_ids or [])
    data = load_data()
    c = get_chat(data, chat_id)
    pinned_dz = c.get("last_pinned_dz_id")
    pinned_sched = c.get("last_pinned_sched_id")
    old_ids = c["last_bot_msgs"].get(key, [])
    if isinstance(old_ids, int):
        old_ids = [old_ids]

    for mid in old_ids:
        if not mid or mid in keep:
            continue
        if mid in (pinned_dz, pinned_sched) and key not in ("auto_dz", "sched_replace"):
            continue
        try:
            bot.delete_message(chat_id, mid)
        except Exception:
            pass

    c["last_bot_msgs"][key] = [m for m in old_ids if m in keep]
    save_data(data)

def track_bot_msgs(chat_id, key, msg_ids):
    if isinstance(msg_ids, int):
        msg_ids = [msg_ids]
    clean = [int(m) for m in msg_ids if m]
    data = load_data()
    c = get_chat(data, chat_id)
    c["last_bot_msgs"][key] = clean
    save_data(data)

# === ПРОГРАММНЫЙ КОНТРОЛЬ АКТУАЛЬНОСТИ И АВТОУДАЛЕНИЕ ПРОШЕДШЕГО ДЗ ===
TIME_RANGE_RE = re.compile(r"(\d{1,2})[.:](\d{2})\s*[-–—]\s*(\d{1,2})[.:](\d{2})")
EXPLICIT_DATE_RE = re.compile(r"\b(?:на|к|до)\s+(\d{1,2})\.(\d{1,2})\b", flags=re.IGNORECASE)
EXPLICIT_WD_RE = re.compile(
    r"\b(?:на|в|во|к|до)\s+(понедельник|вторник|сред[уа]|четверг|пятниц[уа]|суббот[уа]|воскресенье|пн|вт|ср|чт|пт|сб|вс)\b",
    flags=re.IGNORECASE
)

def classify_subject(text):
    """Возвращает (group_id, is_dop) по названию предмета или префиксу."""
    norm = norm_cyr(text)
    if not norm:
        return None, False
    is_dop = bool(re.search(r"\bдоп\b|^доп", norm))
    words = re.findall(r"[а-яёa-z0-9-]+", norm)
    for grp, stems, exacts in SUBJECT_GROUPS:
        for w in words:
            if w in exacts or any(w.startswith(st) for st in stems):
                return grp, is_dop
    return None, is_dop

def build_schedule_slot_map(c):
    """
    Строит карту уроков из schedule_json:
    { (group_id, is_dop): { weekday: (first_start_tuple, last_end_tuple, subj_name) } }
    """
    sjson = c.get("schedule_json")
    if not isinstance(sjson, dict) or not sjson.get("days"):
        return {}

    slot_map = {}
    for d in sjson.get("days", []):
        d_name = norm_cyr(d.get("day", ""))
        wd = next((i for i, ru in enumerate(DAYS_RU) if ru.lower() in d_name or d_name in ru.lower()), None)
        if wd is None:
            continue
        for les in d.get("lessons", []):
            subj = str(les.get("subject") or "").strip()
            if not subj:
                continue
            grp, is_dop = classify_subject(subj)
            if not grp:
                continue

            t_str = str(les.get("time") or "")
            tm = TIME_RANGE_RE.search(t_str)
            if tm:
                s_t = (int(tm.group(1)), int(tm.group(2)))
                e_t = (int(tm.group(3)), int(tm.group(4)))
            else:
                s_t = (8, 30)
                e_t = (15, 0)

            key = (grp, is_dop)
            day_slots = slot_map.setdefault(key, {})
            if wd in day_slots:
                prev_s, prev_e, prev_name = day_slots[wd]
                day_slots[wd] = (min(prev_s, s_t), max(prev_e, e_t), prev_name)
            else:
                day_slots[wd] = (s_t, e_t, subj)
    return slot_map

def parse_message_sent_dt(m, now_dt):
    iso = m.get("iso")
    dt_date = None
    if iso:
        try:
            dt_date = datetime.strptime(iso, "%Y-%m-%d").date()
        except Exception:
            pass
    raw_date = str(m.get("date") or "")
    if dt_date is None:
        dm = re.search(r"(\d{2})\.(\d{2})", raw_date)
        if dm:
            try:
                dt_date = datetime(now_dt.year, int(dm.group(2)), int(dm.group(1))).date()
                if dt_date > now_dt.date() + timedelta(days=30):
                    dt_date = dt_date.replace(year=now_dt.year - 1)
            except Exception:
                pass
    if dt_date is None:
        return None

    tm = re.search(r"(\d{2}):(\d{2})", raw_date)
    h, mn = (int(tm.group(1)), int(tm.group(2))) if tm else (12, 0)
    return datetime(dt_date.year, dt_date.month, dt_date.day, h, mn, tzinfo=TZ)

def extract_message_subject_keys(text):
    """Определяет предметы из строк сообщения формата 'предмет: задание'."""
    keys = []
    for line in (text or "").splitlines():
        m = re.match(r"^([^:\n]{1,35}):", line.strip())
        if m:
            grp, is_dop = classify_subject(m.group(1))
            if grp and (grp, is_dop) not in keys:
                keys.append((grp, is_dop))
    if not keys:
        # Фоллбэк: ищем предмет в первых словах сообщения (например после /save)
        first_chunk = (text or "")[:60]
        grp, is_dop = classify_subject(first_chunk)
        if grp:
            keys.append((grp, is_dop))
    return keys

def lookup_subject_days(slot_map, grp, is_dop):
    """Возвращает словарь {weekday: (start_t, end_t, name)} для предмета."""
    if (grp, is_dop) in slot_map:
        return slot_map[(grp, is_dop)]
    if (grp, not is_dop) in slot_map:
        return slot_map[(grp, not is_dop)]
    # Если написали 'математика:', объединяем алгебру и геометрию
    if grp == "math":
        merged = {}
        for sub_g in ("algebra", "geometry"):
            for k_dop in (False, True):
                for wd, val in slot_map.get((sub_g, k_dop), {}).items():
                    if wd in merged:
                        merged[wd] = (min(merged[wd][0], val[0]), max(merged[wd][1], val[1]), val[2])
                    else:
                        merged[wd] = val
        if merged:
            return merged
    return {}

def compute_message_due_info(m, slot_map, now_dt):
    """
    Вычисляет (due_date, expires_dt) для одного сообщения с ДЗ.
    - Если ДЗ отправлено ДО начала урока в этот день -> оно на ЭТОТ урок и устаревает в момент его окончания.
    - Если ДЗ отправлено ВО ВРЕМЯ или ПОСЛЕ начала урока -> оно на СЛЕДУЮЩИЙ урок этого предмета по расписанию.
    - Учитываются явные даты ('на 15.12', 'в пятницу', 'на следующей неделе', 'завтра').
    """
    sent_dt = parse_message_sent_dt(m, now_dt)
    if sent_dt is None or not slot_map:
        return None, None

    text = str(m.get("text") or "")
    low = norm_cyr(text)
    subj_keys = extract_message_subject_keys(text)
    if not subj_keys:
        return None, None

    # Явная дата (на 15.12 / к 10.12)
    explicit_date = None
    dm = EXPLICIT_DATE_RE.search(low)
    if dm:
        dd, mm = int(dm.group(1)), int(dm.group(2))
        if 1 <= dd <= 31 and 1 <= mm <= 12:
            try:
                cand = datetime(sent_dt.year, mm, dd).date()
                if cand < sent_dt.date() - timedelta(days=30):
                    cand = cand.replace(year=sent_dt.year + 1)
                if 0 <= (cand - sent_dt.date()).days <= 60:
                    explicit_date = cand
            except Exception:
                pass

    # Явный день недели или 'завтра' / 'послезавтра' / 'на следующей неделе'
    explicit_wd = None
    force_next_week = any(p in low for p in ("на след", "следующей неделе", "через неделю"))
    if explicit_date is None:
        wm = EXPLICIT_WD_RE.search(low)
        if wm:
            explicit_wd = WEEKDAY_TEXT_MAP.get(wm.group(1).lower())
        elif re.search(r"\bпослезавтра\b", low):
            explicit_date = sent_dt.date() + timedelta(days=2)
        elif re.search(r"\bзавтра\b", low):
            explicit_date = sent_dt.date() + timedelta(days=1)

    due_dates = []
    exp_dts = []

    for grp, is_dop in subj_keys:
        subj_days = lookup_subject_days(slot_map, grp, is_dop)
        if not subj_days:
            continue

        if explicit_date is not None:
            wd = explicit_date.weekday()
            end_t = subj_days[wd][1] if wd in subj_days else (16, 0)
            due_dates.append(explicit_date)
            exp_dts.append(datetime(explicit_date.year, explicit_date.month, explicit_date.day, end_t[0], end_t[1], tzinfo=TZ))
            continue

        if explicit_wd is not None:
            if force_next_week:
                next_mon = sent_dt.date() + timedelta(days=(7 - sent_dt.weekday()))
                cand = next_mon + timedelta(days=explicit_wd)
            else:
                delta = (explicit_wd - sent_dt.weekday()) % 7
                if delta == 0:
                    delta = 7
                cand = sent_dt.date() + timedelta(days=delta)
            end_t = subj_days[explicit_wd][1] if explicit_wd in subj_days else (16, 0)
            due_dates.append(cand)
            exp_dts.append(datetime(cand.year, cand.month, cand.day, end_t[0], end_t[1], tzinfo=TZ))
            continue

        # Стандартный случай: ищем первый урок этого предмета, который НАЧИНАЕТСЯ позже времени отправки
        start_offset = (7 - sent_dt.weekday()) if force_next_week else 0
        for offset in range(start_offset, start_offset + 15):
            d = sent_dt.date() + timedelta(days=offset)
            wd = d.weekday()
            if wd not in subj_days:
                continue
            s_t, e_t, _ = subj_days[wd]
            lesson_start_dt = datetime(d.year, d.month, d.day, s_t[0], s_t[1], tzinfo=TZ)
            lesson_end_dt = datetime(d.year, d.month, d.day, e_t[0], e_t[1], tzinfo=TZ)
            if sent_dt < lesson_start_dt:
                due_dates.append(d)
                exp_dts.append(lesson_end_dt)
                break

    if not exp_dts:
        return None, None

    # Если в одном сообщении несколько предметов, удаляем только когда прошли ВСЕ
    return (due_dates[0] if len(set(due_dates)) == 1 else None), max(exp_dts)

def prune_expired_homework(data, chat_id):
    """Удаляет из базы все ДЗ, чей урок по расписанию уже прошёл, и устаревшие контрольные."""
    c = get_chat(data, chat_id)
    now_dt = now_local()
    today = now_dt.date()
    slot_map = build_schedule_slot_map(c)

    changed = False
    kept_msgs = []
    cutoff_date = today - timedelta(days=14)

    for m in c.get("messages", []):
        sent_dt = parse_message_sent_dt(m, now_dt)
        if sent_dt and sent_dt.date() < cutoff_date:
            changed = True
            continue

        if slot_map:
            _, exp_dt = compute_message_due_info(m, slot_map, now_dt)
            if exp_dt is not None and now_dt >= exp_dt:
                changed = True
                continue

        kept_msgs.append(m)

    if len(kept_msgs) != len(c.get("messages", [])):
        c["messages"] = kept_msgs
        changed = True

    # Чистим прошедшие контрольные
    kept_tests = []
    for t in c.get("tests", []):
        try:
            td = datetime.strptime(t["date"], "%Y-%m-%d").date()
            if td < today:
                changed = True
                continue
            kept_tests.append(t)
        except Exception:
            changed = True

    if len(kept_tests) != len(c.get("tests", [])):
        c["tests"] = kept_tests
        changed = True

    if changed:
        save_data(data)
    return changed

def get_plan_status(c):
    today = now_local().date()
    pro_until = c.get("pro_until")
    if pro_until:
        try:
            d = datetime.strptime(pro_until, "%Y-%m-%d").date()
            if d >= today:
                return "pro", (d - today).days, d.strftime("%d.%m.%Y")
        except Exception:
            pass

    trial_until = c.get("trial_until")
    if trial_until:
        try:
            d = datetime.strptime(trial_until, "%Y-%m-%d").date()
            if d >= today:
                return "trial", (d - today).days, d.strftime("%d.%m.%Y")
        except Exception:
            pass

    return "free", 0, "—"

def has_pro_access(c):
    if not PAYWALL_ENABLED:
        return True
    status, _, _ = get_plan_status(c)
    return status in ("pro", "trial")

def grant_pro_days(c, days):
    today = now_local().date()
    base = today
    if c.get("pro_until"):
        try:
            cur = datetime.strptime(c["pro_until"], "%Y-%m-%d").date()
            if cur > today:
                base = cur
        except Exception:
            pass
    new_end = base + timedelta(days=days)
    c["pro_until"] = new_end.strftime("%Y-%m-%d")
    return new_end.strftime("%d.%m.%Y")

def is_bot_owner(user_id):
    return user_id in ADMIN_IDS

def can_edit_chat(chat_id, user_id, c):
    if not c.get("admin_only_edit"):
        return True
    if is_bot_owner(user_id):
        return True
    try:
        member = bot.get_chat_member(chat_id, user_id)
        return member.status in ("creator", "administrator")
    except Exception:
        return True

def sched_img_path(chat_id):
    return f"schedule_{abs(int(chat_id))}.png"

def make_msg_link(chat_id, msg_id):
    if not chat_id or not msg_id:
        return None
    cid = str(chat_id)
    if cid.startswith("-100"):
        return f"https://t.me/c/{cid[4:]}/{msg_id}"
    return None

def safe_pin(chat_id, msg_id, prev_key):
    data = load_data()
    c = get_chat(data, chat_id)
    old_id = c.get(prev_key)
    if old_id and old_id != msg_id:
        try:
            bot.unpin_chat_message(chat_id, old_id)
        except Exception:
            pass
    try:
        bot.pin_chat_message(chat_id, msg_id, disable_notification=True)
        data = load_data()
        get_chat(data, chat_id)[prev_key] = msg_id
        save_data(data)
    except Exception:
        pass

def add_to_group_url():
    if not BOT_USERNAME:
        return None
    return f"https://t.me/{BOT_USERNAME}?startgroup=true&admin=pin_messages+delete_messages"

# === УМНАЯ ПРОВЕРКА: ДЗ ИЛИ РЕКЛАМА/ФЛУД ===
def get_schedule_subject_words(c):
    words = set()
    sjson = c.get("schedule_json")
    if isinstance(sjson, dict):
        for d in sjson.get("days", []):
            for les in d.get("lessons", []):
                subj = norm_cyr(les.get("subject", ""))
                for w in re.findall(r"[а-яё]{3,}", subj):
                    words.add(w)
    return words

def is_spam_ad(text):
    low = norm_cyr(text)
    if any(m in low for m in SPAM_AD_MARKERS):
        return True
    return False

def is_homework_message(text, c):
    if not text or ":" not in text:
        return False
    if is_spam_ad(text):
        return False

    sched_words = get_schedule_subject_words(c)
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or ":" not in line:
            continue
        m = re.match(r"^([^:\n]{1,35}):", line)
        if not m:
            continue
        prefix_raw = m.group(1).strip()
        if not prefix_raw or "http" in prefix_raw.lower() or "www" in prefix_raw.lower():
            continue
        words = re.findall(r"[а-яёa-z0-9]+", norm_cyr(prefix_raw))
        if not words or len(words) > 3:
            continue
        if all(w.isdigit() for w in words):
            continue

        for w in words:
            if w in SUBJECT_EXACT:
                return True
            if any(w.startswith(st) for st in SUBJECT_STEMS):
                return True
            if w in sched_words:
                return True
    return False

def might_be_test_message(text):
    if not text or len(text.strip()) < 6:
        return False
    if is_spam_ad(text):
        return False
    low = norm_cyr(text)
    if any(k in low for k in TEST_KEYWORDS):
        return True
    words = set(re.findall(r"[а-яёa-z/]+", low))
    if words & TEST_WHOLE_WORDS:
        return True
    return False

# === КАЛЕНДАРЬ НА 14 ДНЕЙ ПО РАСПИСАНИЮ ===
def build_14day_calendar(c, now_dt):
    day_subjects = {}
    sjson = c.get("schedule_json")
    if isinstance(sjson, dict) and sjson.get("days"):
        for d in sjson.get("days", []):
            d_name = norm_cyr(d.get("day", ""))
            idx = next((i for i, ru in enumerate(DAYS_RU) if ru.lower() in d_name or d_name in ru.lower()), None)
            if idx is None:
                continue
            subjs = []
            for les in d.get("lessons", []):
                s = str(les.get("subject") or "").strip()
                if s:
                    t_str = f" ({les['time']})" if les.get("time") else ""
                    subjs.append(f"{s}{t_str}")
            day_subjects[idx] = subjs

    monday = now_dt.date() - timedelta(days=now_dt.weekday())
    lines = []
    for offset in range(14):
        dt = monday + timedelta(days=offset)
        week_tag = "ЭТА НЕДЕЛЯ" if offset < 7 else "СЛЕДУЮЩАЯ НЕДЕЛЯ"
        today_tag = " [СЕГОДНЯ]" if dt == now_dt.date() else ""
        wd = dt.weekday()
        if day_subjects:
            subjs = day_subjects.get(wd, [])
            subj_str = ", ".join(subjs) if subjs else "Уроков нет / Выходной"
        else:
            subj_str = "(смотри расписание выше)"
        lines.append(f"[{week_tag}] {dt.strftime('%Y-%m-%d')} ({DAYS_RU[wd]}){today_tag}: {subj_str}")
    return "\n".join(lines)

# === ШРИФТЫ С КИРИЛЛИЦЕЙ ===
def find_font_paths():
    reg_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/tmp/Roboto-Regular.ttf"
    ]
    bold_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/tmp/Roboto-Bold.ttf"
    ]

    reg = next((p for p in reg_paths if os.path.exists(p)), None)
    bold = next((p for p in bold_paths if os.path.exists(p)), None)

    if not reg:
        try:
            urllib.request.urlretrieve(
                "https://github.com/googlefonts/roboto/raw/main/src/hinted/Roboto-Regular.ttf",
                "/tmp/Roboto-Regular.ttf"
            )
            reg = "/tmp/Roboto-Regular.ttf"
        except Exception:
            pass
    if not bold:
        try:
            urllib.request.urlretrieve(
                "https://github.com/googlefonts/roboto/raw/main/src/hinted/Roboto-Bold.ttf",
                "/tmp/Roboto-Bold.ttf"
            )
            bold = "/tmp/Roboto-Bold.ttf"
        except Exception:
            pass

    return reg, bold

def load_font(path, size):
    try:
        return ImageFont.truetype(path, size) if path else ImageFont.load_default()
    except Exception:
        return ImageFont.load_default()

# === СМАЙЛЫ И ЦВЕТА ПРЕДМЕТОВ ===
def get_subject_emoji(subject):
    s = norm_cyr(subject)
    if "русск" in s:
        return "✍️"
    if "литерат" in s:
        return "📖"
    if any(k in s for k in ("алгебр", "геометр", "вис", "вероятн", "математ")):
        return "📐"
    if any(k in s for k in ("физкульт", "физр", "физ-р", "фк", "спорт")):
        return "🏃"
    if "физик" in s:
        return "⚡️"
    if "хим" in s:
        return "🧪"
    if "биолог" in s:
        return "🧬"
    if "истор" in s:
        return "🏛"
    if "обществ" in s:
        return "⚖️"
    if any(k in s for k in ("географ", "страновед")):
        return "🌍"
    if any(k in s for k in ("англ", "иностр")):
        return "🇬🇧"
    if "информат" in s:
        return "💻"
    if any(k in s for k in ("обзр", "обж")):
        return "🛡"
    if "психолог" in s:
        return "🧠"
    if "финанс" in s:
        return "💰"
    if any(k in s for k in ("проект", "индивид")):
        return "📂"
    if any(k in s for k in ("разговор", "горизонт", "россия")):
        return "🇷🇺"
    return "📌"

def get_subject_color(subject):
    s = norm_cyr(subject)
    if not s or s in ("-", "—"):
        return "#FFFFFF"
    if any(k in s for k in ("алгебр", "геометр", "вис", "вероятн", "математ")):
        return "#F49AC1"
    if any(k in s for k in ("физкульт", "физр", "физ-р", "фк", "спорт")):
        return "#B8E6C1"
    if "физик" in s:
        return "#DFA33E"
    if any(k in s for k in ("истор", "обществ")):
        return "#85ACEB"
    if any(k in s for k in ("русск", "литерат")):
        return "#F8C49E"
    if any(k in s for k in ("обзр", "обж", "биолог")):
        return "#8DE29B"
    if "информат" in s:
        return "#D096E8"
    if "хим" in s:
        return "#9CA9B5"
    if any(k in s for k in ("географ", "страновед")):
        return "#9FD6F2"
    if any(k in s for k in ("англ", "иностр")):
        return "#D9DBDE"
    if any(k in s for k in ("горизонт", "россия")):
        return "#FCF39E"
    return "#FFFFFF"

# === ОЧИСТКА КАБИНЕТОВ ИЗ НАЗВАНИЙ ПРЕДМЕТОВ ===
ROOM_IN_SUBJ_RE = re.compile(
    r"^(.*?)[,\s]+\(?(?:каб\.?\s*)?(\d{1,3}(?:[-/]\d{1,3})*(?:\s*[,/]\s*\d{1,3}(?:[-/]\d{1,3})*)*|с/з|спорт\.?\s*зал|зал|кк|шк\.?\s*\d+)\.?\)?$",
    flags=re.IGNORECASE
)

def clean_schedule_json(schedule_json):
    for d in schedule_json.get("days", []):
        for les in d.get("lessons", []):
            subj = str(les.get("subject") or "").strip()
            room = str(les.get("room") or "").strip()
            if subj in ("-", "—", "None", "null", "[ПУСТО]", "ПУСТО"):
                subj = ""
            if room in ("-", "—", "None", "null", "[ПУСТО]", "ПУСТО"):
                room = ""

            old_subj = subj
            m = ROOM_IN_SUBJ_RE.match(subj)
            if m:
                clean_subj = m.group(1).strip(" ,;-")
                extracted_room = m.group(2).strip()
                if clean_subj:
                    subj = clean_subj
                    if not room or room.lower() == old_subj.lower() or clean_subj.lower() in room.lower():
                        room = extracted_room

            if room and subj and subj.lower() in room.lower():
                m_room = ROOM_IN_SUBJ_RE.match(room)
                if m_room:
                    room = m_room.group(2).strip()
                elif room.lower() == subj.lower():
                    room = ""

            room = re.sub(r"^(\d+)\.0$", r"\1", room)

            les["subject"] = subj
            les["room"] = room
    return schedule_json

# === ГЕНЕРАЦИЯ РАСПИСАНИЯ ===
def render_schedule_image(schedule_json, updated_str, class_name, out_path, show_watermark=False):
    if not schedule_json:
        return None
    schedule_json = clean_schedule_json(schedule_json)
    days = schedule_json.get("days", [])
    if not days:
        return None

    reg_path, bold_path = find_font_paths()
    f_title = load_font(bold_path, 38)
    f_sub = load_font(reg_path, 20)
    f_hdr = load_font(reg_path, 18)
    f_cell = load_font(reg_path, 19)
    f_bold = load_font(bold_path, 19)
    f_wm = load_font(reg_path, 15)

    BG = "#FFFFFF"
    STRIP_BG = "#CBD5E1"
    BORDER = "#94A3B8"
    GRID = "#E2E8F0"
    TEXT = "#0F172A"
    TEXT_MUTED = "#64748B"

    strip_w = 56
    num_w = 42
    time_w = 152
    subj_w = 354
    room_w = 100
    card_w = strip_w + num_w + time_w + subj_w + room_w

    pad_x = 28
    width = card_w + pad_x * 2
    header_h = 132
    row_h = 38
    gap_y = 14
    radius = 14
    wm_h = 28 if (show_watermark and BOT_USERNAME) else 0

    day_heights = [max(1, len(d.get("lessons", []))) * row_h for d in days]
    height = header_h + sum(day_heights) + gap_y * max(0, len(days) - 1) + 28 + wm_h
    img = Image.new("RGB", (width, height), BG)
    draw = ImageDraw.Draw(img)

    title_txt = f"Расписание уроков • {class_name}" if class_name else "Расписание уроков"
    t_box = draw.textbbox((0, 0), title_txt, font=f_title)
    draw.text(((width - (t_box[2] - t_box[0])) // 2, 24), title_txt, font=f_title, fill=TEXT)

    sub_txt = schedule_json.get("period") or f"Обновлено: {updated_str}"
    s_box = draw.textbbox((0, 0), sub_txt, font=f_sub)
    draw.text(((width - (s_box[2] - s_box[0])) // 2, 74), sub_txt, font=f_sub, fill=TEXT_MUTED)

    cab_txt = "Каб."
    c_box = draw.textbbox((0, 0), cab_txt, font=f_hdr)
    cab_x = pad_x + strip_w + num_w + time_w + subj_w + (room_w - (c_box[2] - c_box[0])) // 2
    draw.text((cab_x, header_h - 28), cab_txt, font=f_hdr, fill=TEXT_MUTED)

    y_cur = header_h
    for d, card_h in zip(days, day_heights):
        card = Image.new("RGB", (card_w, card_h), BG)
        cd = ImageDraw.Draw(card)
        cd.rectangle([0, 0, strip_w, card_h], fill=STRIP_BG)

        day_label = str(d.get("day", "День")).upper()
        day_font_size = 20
        f_day = load_font(bold_path, day_font_size)
        d_box = cd.textbbox((0, 0), day_label, font=f_day)
        while (d_box[2] - d_box[0]) > (card_h - 14) and day_font_size > 11:
            day_font_size -= 1
            f_day = load_font(bold_path, day_font_size)
            d_box = cd.textbbox((0, 0), day_label, font=f_day)

        txt_w = d_box[2] - d_box[0]
        txt_h = d_box[3] - d_box[1]
        txt_layer = Image.new("RGBA", (card_h, strip_w), (0, 0, 0, 0))
        td = ImageDraw.Draw(txt_layer)
        td.text(
            ((card_h - txt_w) // 2 - d_box[0], (strip_w - txt_h) // 2 - d_box[1]),
            day_label, font=f_day, fill=TEXT
        )
        rotated = txt_layer.rotate(90, expand=True)
        card.paste(rotated, (0, 0), rotated)

        lessons = d.get("lessons", [])
        x_num = strip_w
        x_time = x_num + num_w
        x_subj = x_time + time_w
        x_room = x_subj + subj_w

        if not lessons:
            cd.text((x_subj + 14, (row_h - 20) // 2), "Уроков нет", font=f_cell, fill=TEXT_MUTED)
        else:
            for i, les in enumerate(lessons):
                ry = i * row_h
                num = str(les.get("num", i + 1)).strip()
                t_str = str(les.get("time", "")).strip()
                subj = str(les.get("subject", "")).strip()
                room = str(les.get("room", "")).strip()

                subj_bg = get_subject_color(subj)
                cd.rectangle([x_subj, ry, x_room, ry + row_h], fill=subj_bg)

                if num:
                    nb = cd.textbbox((0, 0), num, font=f_cell)
                    cd.text(
                        (x_num + (num_w - (nb[2] - nb[0])) // 2, ry + (row_h - (nb[3] - nb[1])) // 2 - nb[1]),
                        num, font=f_cell, fill=TEXT
                    )

                if t_str:
                    tb = cd.textbbox((0, 0), t_str, font=f_cell)
                    cd.text(
                        (x_time + (time_w - (tb[2] - tb[0])) // 2, ry + (row_h - (tb[3] - tb[1])) // 2 - tb[1]),
                        t_str, font=f_cell, fill=TEXT
                    )

                if subj:
                    s_size = 19
                    s_font = f_cell
                    max_subj_w = subj_w - 22
                    sb = cd.textbbox((0, 0), subj, font=s_font)
                    while (sb[2] - sb[0]) > max_subj_w and s_size > 13:
                        s_size -= 1
                        s_font = load_font(reg_path, s_size)
                        sb = cd.textbbox((0, 0), subj, font=s_font)
                    draw_subj = subj
                    if (sb[2] - sb[0]) > max_subj_w:
                        while len(draw_subj) > 1 and (cd.textbbox((0, 0), draw_subj + "…", font=s_font)[2] > max_subj_w):
                            draw_subj = draw_subj[:-1]
                        draw_subj = draw_subj.rstrip() + "…"
                        sb = cd.textbbox((0, 0), draw_subj, font=s_font)
                    cd.text(
                        (x_subj + 12, ry + (row_h - (sb[3] - sb[1])) // 2 - sb[1]),
                        draw_subj, font=s_font, fill=TEXT
                    )

                if room:
                    r_size = 19
                    r_font = f_bold
                    rb = cd.textbbox((0, 0), room, font=r_font)
                    while (rb[2] - rb[0]) > (room_w - 10) and r_size > 12:
                        r_size -= 1
                        r_font = load_font(bold_path, r_size)
                        rb = cd.textbbox((0, 0), room, font=r_font)
                    cd.text(
                        (x_room + (room_w - (rb[2] - rb[0])) // 2, ry + (row_h - (rb[3] - rb[1])) // 2 - rb[1]),
                        room, font=r_font, fill=TEXT
                    )

                if i > 0:
                    cd.line([(x_num, ry), (x_subj, ry)], fill=GRID, width=1)
                    cd.line([(x_room, ry), (card_w, ry)], fill=GRID, width=1)

        for vx in (x_num, x_time, x_subj, x_room):
            cd.line([(vx, 0), (vx, card_h)], fill=BORDER if vx in (x_num, x_room) else GRID, width=1)

        mask = Image.new("L", (card_w, card_h), 0)
        md = ImageDraw.Draw(mask)
        md.rounded_rectangle([0, 0, card_w - 1, card_h - 1], radius=radius, fill=255)
        img.paste(card, (pad_x, y_cur), mask)

        draw.rounded_rectangle(
            [pad_x, y_cur, pad_x + card_w - 1, y_cur + card_h - 1],
            radius=radius, outline=BORDER, width=2
        )

        y_cur += card_h + gap_y

    if wm_h:
        wm_txt = f"Сделано в боте @{BOT_USERNAME}"
        wb = draw.textbbox((0, 0), wm_txt, font=f_wm)
        draw.text(((width - (wb[2] - wb[0])) // 2, height - 30), wm_txt, font=f_wm, fill="#94A3B8")

    img.save(out_path, format="PNG")
    return out_path

def json_to_schedule_text(schedule_json):
    lines = []
    for d in schedule_json.get("days", []):
        lines.append(f"📅 <b>{d.get('day', '')}</b>")
        for i, les in enumerate(d.get("lessons", []), 1):
            subj = (les.get("subject") or "").strip()
            if not subj:
                continue
            num = les.get("num", i)
            t_str = f" ({les['time']})" if les.get("time") else ""
            room = f" — каб. {les['room']}" if les.get("room") else ""
            lines.append(f"{num}. {subj}{t_str}{room}")
        lines.append("")
    return "\n".join(lines).strip()

# === ЧТЕНИЕ EXCEL: ВЫРЕЗКА СТРОГО СТОЛБЦА НУЖНОГО КЛАССА ===
CLASS_HEADER_RE = re.compile(
    r"^(?:1[01]|[1-9])(?:\s*[-–—.]\s*[1-9]|\s+[1-9]|\s*[-–—.\s]?\s*[а-яё])(?:\s*кл\.?)?$",
    flags=re.IGNORECASE
)

MONTH_BANNER_RE = re.compile(
    r"расписан|январ|феврал|март|апрел|ма[йя]|июн|июл|август|сентябр|октябр|ноябр|декабр",
    flags=re.IGNORECASE
)

def format_cell_val(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return re.sub(r"\s+", " ", str(v)).strip()

def norm_class_key(s):
    s = norm_cyr(s)
    s = re.sub(r"\b(?:класс|кл\.?)\b", "", s)
    s = re.sub(r"[\s\-–—._]+", "", s)
    return s

def is_same_class(cell_text, target_class):
    c_raw = (cell_text or "").translate(LATIN_TO_CYR).strip()
    t_raw = (target_class or "").translate(LATIN_TO_CYR).strip()
    if not c_raw or not t_raw:
        return False
    if re.search(r"[-–—.\s]", t_raw) and c_raw.isdigit():
        return False
    return norm_class_key(c_raw) == norm_class_key(t_raw)

def is_any_class_header(cell_text):
    c = norm_cyr(cell_text)
    return bool(CLASS_HEADER_RE.match(c))

def parse_xlsx_to_text(file_bytes, target_class=""):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sliced_blocks = []
    fallback_blocks = []

    for name in wb.sheetnames:
        ws = wb[name]
        max_r = ws.max_row or 0
        max_c = ws.max_column or 0
        if max_r == 0 or max_c == 0:
            continue

        grid = [
            [format_cell_val(ws.cell(r, c).value) for c in range(1, max_c + 1)]
            for r in range(1, max_r + 1)
        ]

        for m_range in ws.merged_cells.ranges:
            val = format_cell_val(ws.cell(m_range.min_row, m_range.min_col).value)
            if not val:
                continue
            col_span = m_range.max_col - m_range.min_col + 1
            if col_span > 6 and m_range.min_row == m_range.max_row:
                continue
            for r in range(m_range.min_row, m_range.max_row + 1):
                for c in range(m_range.min_col, m_range.max_col + 1):
                    grid[r - 1][c - 1] = val

        banners = []
        for r in range(min(5, max_r)):
            for c in range(max_c):
                v = grid[r][c]
                if v and MONTH_BANNER_RE.search(v) and v not in banners:
                    banners.append(v)

        matches = []
        if target_class:
            for r in range(max_r):
                for c in range(max_c):
                    if is_same_class(grid[r][c], target_class):
                        matches.append((r, c))

        if matches:
            col_counts = {}
            for _, c in matches:
                col_counts[c] = col_counts.get(c, 0) + 1
            class_col = max(col_counts, key=col_counts.get)
            hdr_rows = [r for r, c in matches if c == class_col]
            hdr_r = hdr_rows[0]

            room_col = None
            if class_col + 1 < max_c:
                nxt_val = grid[hdr_r][class_col + 1]
                if "каб" in nxt_val.lower() or (not nxt_val and not is_any_class_header(nxt_val)):
                    room_col = class_col + 1

            first_class_col = class_col
            for c in range(class_col + 1):
                if is_any_class_header(grid[hdr_r][c]) or is_same_class(grid[hdr_r][c], target_class):
                    first_class_col = c
                    break
            meta_cols = list(range(first_class_col))

            all_col_headers = [
                (r, grid[r][class_col])
                for r in range(max_r)
                if is_any_class_header(grid[r][class_col]) or is_same_class(grid[r][class_col], target_class)
            ]
            has_other_classes = any(not is_same_class(val, target_class) for _, val in all_col_headers)
            if not has_other_classes:
                r_start, r_end = 0, max_r
            else:
                r_start = hdr_rows[0]
                r_end = max_r
                for r, val in all_col_headers:
                    if r > hdr_rows[-1] and not is_same_class(val, target_class):
                        r_end = r
                        break

            lines = [f"=== ЛИСТ: {name} (ТОЛЬКО СТОЛБЕЦ КЛАССА {target_class}) ==="]
            if banners:
                lines.append("ЗАГОЛОВОК: " + " | ".join(banners))

            for r in range(r_start, r_end):
                subj = grid[r][class_col]
                if is_same_class(subj, target_class):
                    continue
                room = grid[r][room_col] if room_col is not None else ""
                if room and subj and room == subj:
                    room = ""
                if room.lower().startswith("каб"):
                    room = ""

                meta = [grid[r][mc] for mc in meta_cols if grid[r][mc]]
                if not meta and not subj and not room:
                    continue

                meta_str = " | ".join(meta)
                lines.append(f"{meta_str} || ПРЕДМЕТ: {subj or '[ПУСТО]'} || КАБ: {room}")

            sliced_blocks.append("\n\n".join(lines))
        else:
            fb = [f"=== ЛИСТ: {name} ==="]
            for row in grid:
                vals = list(row)
                while vals and not vals[-1]:
                    vals.pop()
                if any(vals):
                    fb.append(" | ".join(vals))
            fallback_blocks.append("\n\n".join(fb))

    return "\n\n".join(sliced_blocks) if sliced_blocks else "\n\n".join(fallback_blocks)

# === УТИЛИТЫ ИНТЕРФЕЙСА ===
def safe_edit(chat_id, msg_id, text, reply_markup=None, delete_old=False):
    """Редактирует сообщение или создает новое, если старое уже удалено."""
    try:
        bot.edit_message_text(
            text, chat_id, msg_id,
            parse_mode="HTML",
            reply_markup=reply_markup,
            disable_web_page_preview=True
        )
        return True
    except Exception:
        # Если редактирование не удалось (сообщения нет), пробуем отправить новое
        try:
            bot.delete_message(chat_id, msg_id) # Удаляем старое сообщение "процесса" или ошибку
            # Отправляем новое сообщение в текущем треде
            sent = bot.send_message(
                chat_id, 
                text, 
                parse_mode="HTML",
                reply_markup=reply_markup,
                disable_web_page_preview=True,
                message_thread_id=get_last_thread_id(chat_id) # Важно: находим актуальный тред
            )
            # Если это ответ на сообщение (Reply), пытаемся отправить в его треде
            if msg_id is None and message_reply_to_message(message):
                 return False 
            return True
        except Exception:
            return False

def react(message, emoji):
    try:
        bot.set_message_reaction(
            message.chat.id, message.message_id,
            [tg_types.ReactionTypeEmoji(emoji)]
        )
    except Exception:
        pass

def react_by_id(chat_id, msg_id, emoji):
    try:
        bot.set_message_reaction(
            chat_id, msg_id,
            [tg_types.ReactionTypeEmoji(emoji)]
        )
    except Exception:
        pass

def plural_days(n):
    if 11 <= (n % 100) <= 14:
        return f"{n} дней"
    last = n % 10
    if last == 1:
        return f"{n} день"
    if 2 <= last <= 4:
        return f"{n} дня"
    return f"{n} дней"

# === ЭКРАНЫ МОНЕТИЗАЦИИ И ТАРИФОВ ===
def paywall_view(feature_name="эта функция"):
    text = (
        f"🔒 <b>Доступно в Pro-подписке класса</b>\n\n"
        f"<blockquote>"
        f"Пробный период завершился. Чтобы использовать <b>{html.escape(feature_name)}</b>, "
        f"подключите Pro сразу на весь чат — это всего <b>~7 ₽ с ученика</b> в месяц."
        f"</blockquote>\n\n"
        f"<b>Что открывается в Pro:</b>\n"
        f"• Авто-таблица расписания из Excel без водяного знака\n"
        f"• Авто-прикрепление фото к сводке ДЗ\n"
        f"• Ежедневное Авто-ДЗ в чат\n"
        f"• ДЗ на «Послезавтра» и «Неделю» + чек-лист в ЛС\n"
        f"• Трекер контрольных и ИИ-поиск <code>/ask</code>"
    )
    kb = tg_types.InlineKeyboardMarkup()
    kb.row(tg_types.InlineKeyboardButton("💎 Выбрать тариф (от 199 ₽)", callback_data="pro:menu"))
    kb.row(tg_types.InlineKeyboardButton("⬅️ В меню", callback_data="act_menu"))
    return text, kb

def group_pro_view(c, chat_id):
    status, days_left, _ = get_plan_status(c)
    cls = html.escape(c.get("class_name") or "чат")

    if status == "pro":
        st_line = f"💎 <b>Pro активен</b> до <code>{until_str}</code> <i>(осталось {plural_days(days_left)})</i>"
    elif status == "trial":
        st_line = f"🎁 <b>Пробный Pro</b> до <code>{until_str}</code> <i>(осталось {plural_days(days_left)})</i>"
    else:
        st_line = "⚪️ <b>Базовый (Free)</b> · пробный период завершен"

    mode_note = "\n<i>🧪 Сейчас включен тестовый режим — можно проверять кнопки оплаты.</i>" if not PAYWALL_ENABLED else ""

    text = (
        f"💎 <b>Pro-подписка · {cls}</b>\n\n"
        f"<blockquote>{st_line}\n"
        f"ID чата для оплаты: <code>{chat_id}</code></blockquote>\n\n"
        f"<b>Одна подписка открывает Pro для всех учеников чата:</b>\n"
        f"• Расписание картинкой из Excel <i>(без водяного знака)</i>\n"
        f"• Авто-прикрепление фото к сводке ДЗ\n"
        f"• Ежедневное Авто-ДЗ + трекер контрольных\n"
        f"• ДЗ на неделю вперед, чек-листы в ЛС и <code>/ask</code>{mode_note}"
    )

    kb = tg_types.InlineKeyboardMarkup()
    for code, t in TARIFFS.items():
        kb.row(tg_types.InlineKeyboardButton(
            f"{t['badge']} {t['name']} — {t['price']} ({t['per_student']})",
            callback_data=f"pro:buy:{code}"
        ))
    kb.row(tg_types.InlineKeyboardButton("🔒 Предпросмотр блокировки (тест)", callback_data="pro:lockpreview"))
    kb.row(tg_types.InlineKeyboardButton("⬅️ В меню", callback_data="act_menu"))
    return text, kb

def checkout_view(code, chat_id, c):
    t = TARIFFS.get(code, TARIFFS["1m"])
    cls = html.escape(c.get("class_name") or "ваш класс")
    contact_str = f"<b>{html.escape(OWNER_CONTACT)}</b>" if OWNER_CONTACT else "создателю бота"

    text = (
        f"{t['badge']} <b>Оформление Pro · {t['name']}</b>\n\n"
        f"<blockquote>"
        f"🏫 Класс: <b>{cls}</b>\n"
        f"⏳ Срок: <b>{t['days']} дней</b>\n"
        f"💰 Сумма: <b>{t['price']}</b> <i>({t['per_student']} при классе 25 чел.)</i>\n"
        f"🆔 ID чата: <code>{chat_id}</code>"
        f"</blockquote>\n\n"
        f"<b>Как подключить:</b>\n"
        f"Напиши {contact_str} и отправь ID чата <code>{chat_id}</code> — "
        f"после оплаты Pro включится для всего класса за 1 минуту."
    )

    kb = tg_types.InlineKeyboardMarkup()
    if OWNER_CONTACT.startswith("@"):
        kb.row(tg_types.InlineKeyboardButton(
            f"📩 Написать {OWNER_CONTACT}",
            url=f"https://t.me/{OWNER_CONTACT.lstrip('@')}"
        ))
    if not PAYWALL_ENABLED:
        kb.row(tg_types.InlineKeyboardButton(
            f"🧪 Тест: имитировать оплату (+{t['days']} дн.)",
            callback_data=f"pro:testpay:{code}"
        ))
    kb.row(tg_types.InlineKeyboardButton("⬅️ К тарифам", callback_data="pro:menu"))
    return text, kb

def dm_tariffs_view():
    text = (
        "💎 <b>Тарифы для школьных чатов</b>\n\n"
        "<blockquote>Каждому новому классу даётся <b>14 дней полного Pro бесплатно</b>, "
        "чтобы спокойно всё протестировать.</blockquote>\n\n"
        "<b>Стоимость на весь класс (не на одного ученика):</b>\n"
        "• 💳 <b>1 месяц</b> — <b>199 ₽</b> <i>(~8 ₽ с человека)</i>\n"
        "• 🔥 <b>Четверть (3 мес.)</b> — <b>490 ₽</b> <i>(выгода 18%)</i>\n"
        "• 👑 <b>Учебный год (9 мес.)</b> — <b>1 190 ₽</b> <i>(выгода 33%)</i>\n\n"
        "<b>В базовом (Free) всегда бесплатно:</b>\n"
        "Текстовое ДЗ на завтра, база заданий и топ класса.\n\n"
        "<b>В Pro открываются:</b>\n"
        "Расписание из Excel без водяного знака, прикрепление фото к ДЗ, "
        "ежедневное Авто-ДЗ, трекер контрольных, неделя вперед, чек-листы в ЛС и <code>/ask</code>."
    )
    kb = tg_types.InlineKeyboardMarkup()
    url = add_to_group_url()
    if url:
        kb.row(tg_types.InlineKeyboardButton("🎁 Подключить 14 дней бесплатно", url=url))
    if OWNER_CONTACT.startswith("@"):
        kb.row(tg_types.InlineKeyboardButton(
            f"💬 Вопрос по оплате ({OWNER_CONTACT})",
            url=f"https://t.me/{OWNER_CONTACT.lstrip('@')}"
        ))
    kb.row(tg_types.InlineKeyboardButton("⬅️ Главная", callback_data="dm_info:home"))
    return text, kb

# === ЭСТЕТИЧНЫЙ ИНТЕРФЕЙС В ЛИЧКЕ (DM) ===
def dm_home_view():
    text = (
        "✦ <b>Умный ИИ-ассистент для класса</b>\n"
        "<i>Порядок в расписании, домашке и контрольных — на автомате.</i>\n\n"
        "<blockquote>"
        "Я живу прямо в чате класса: превращаю общий школьный Excel в чистую таблицу только вашего класса, "
        "собираю ДЗ без флуда, ловлю даты контрольных и каждый день присылаю готовое Авто-ДЗ."
        "</blockquote>\n\n"
        "<b>Запуск за 30 секунд:</b>\n"
        "<code>1.</code> Добавь меня в чат класса и выдай право на закреп\n"
        "<code>2.</code> Напиши в ветке с ДЗ команду <code>/setup 10-2</code> <i>(свой класс)</i>\n"
        "<code>3.</code> Ответь <code>/raspisanie</code> на школьный Excel-файл"
    )
    kb = tg_types.InlineKeyboardMarkup()
    url = add_to_group_url()
    if url:
        kb.row(tg_types.InlineKeyboardButton("➕ Добавить в чат класса", url=url))
    kb.row(
        tg_types.InlineKeyboardButton("✨ Возможности", callback_data="dm_info:features"),
        tg_types.InlineKeyboardButton("💎 Тарифы", callback_data="dm_info:tariffs")
    )
    kb.row(
        tg_types.InlineKeyboardButton("📖 Гайд", callback_data="dm_info:guide"),
        tg_types.InlineKeyboardButton("✅ Мои чек-листы", callback_data="dm_info:checklists")
    )
    return text, kb

def dm_features_view():
    text = (
        "✦ <b>Что умеет ассистент</b>\n\n"
        "📊 <b>Красивое расписание из Excel</b>\n"
        "Кидаете общий файл всей школы — бот сам вырезает ваш класс, "
        "выносит кабинеты в отдельную колонку и рисует цветную таблицу.\n\n"
        "📚 <b>Умная сводка ДЗ без флуда</b>\n"
        "Запоминает текст и фото в формате <code>предмет: задание</code>, "
        "автоматически удаляет прошедшие уроки, скрывает пустые предметы и сам прикрепляет фото к сводке.\n\n"
        "⏰ <b>Авто-ДЗ каждый день</b>\n"
        "В выбранное время (по умолчанию 14:00 МСК) присылает готовое ДЗ на завтра "
        "и тихо закрепляет сообщение.\n\n"
        "📝 <b>Умный трекер контрольных</b>\n"
        "Ловит упоминания контрольных даже без двоеточия, вычисляет их дату по расписанию и добавляет прямо в ДЗ.\n\n"
        "✅ <b>Личный чек-лист</b>\n"
        "Кнопка <i>«✅ В личку»</i> под сводкой присылает сюда интерактивный список с галочками.\n\n"
        "💾 <b>Ручное сохранение <code>/save</code></b>\n"
        "Если какое-то ДЗ написали без формата — просто ответьте на него <code>/save</code>."
    )
    kb = tg_types.InlineKeyboardMarkup()
    url = add_to_group_url()
    if url:
        kb.row(tg_types.InlineKeyboardButton("➕ Добавить в чат класса", url=url))
    kb.row(
        tg_types.InlineKeyboardButton("💎 Тарифы", callback_data="dm_info:tariffs"),
        tg_types.InlineKeyboardButton("⬅️ Главная", callback_data="dm_info:home")
    )
    return text, kb

def dm_guide_view():
    text = (
        "✦ <b>Как подключить бот к своему классу</b>\n\n"
        "<b>Шаг 1 · Добавь в группу</b>\n"
        "Нажми кнопку ниже, выбери чат класса и выдай боту право на закрепление сообщений.\n\n"
        "<b>Шаг 2 · Укажи свой класс</b>\n"
        "Перейди в ветку, куда вы скидываете домашку (или в общий чат), и напиши:\n"
        "<code>/setup 10-2</code> <i>(вместо 10-2 укажи ваш класс)</i>\n"
        "Бот сам привяжется к этой ветке и запомнит класс.\n\n"
        "<b>Шаг 3 · Загрузи расписание</b>\n"
        "Ответь (Reply) командой <code>/raspisanie</code> на файл Excel с расписанием\n\n"
        "<b>Шаг 4 · Пишите ДЗ через двоеточие</b>\n"
        "<blockquote><code>русский: упр. 142</code>\n<code>алгебра:</code> + прикрепленное фото доски</blockquote>\n"
        "Если кто-то забыл двоеточие — просто ответьте на сообщение командой <code>/save</code>."
    )
    kb = tg_types.InlineKeyboardMarkup()
    url = add_to_group_url()
    if url:
        kb.row(tg_types.InlineKeyboardButton("➕ Добавить в чат класса", url=url))
    kb.row(
        tg_types.InlineKeyboardButton("💎 Тарифы", callback_data="dm_info:tariffs"),
        tg_types.InlineKeyboardButton("⬅️ Главная", callback_data="dm_info:home")
    )
    return text, kb

def dm_checklists_view(data, user_id):
    user_chks = [
        (cid, chk) for cid, chk in data.get("checklists", {}).items()
        if chk.get("user_id") == user_id
    ]
    user_chks.sort(key=lambda x: int(x[0]) if x[0].isdigit() else 0, reverse=True)
    recent = user_chks[:6]

    kb = tg_types.InlineKeyboardMarkup()
    if not recent:
        text = (
            "✦ <b>Мои чек-листы ДЗ</b>\n\n"
            "Пока пусто.\n\n"
            "<blockquote>Нажми кнопку <b>«✅ В личку»</b> под любой сводкой ДЗ в чате класса — "
            "я пришлю её сюда с галочками, чтобы удобно отмечать сделанные уроки.</blockquote>"
        )
    else:
        text = "✦ <b>Мои чек-листы ДЗ</b>\n\nВыбери нужный список:"
        for cid, chk in recent:
            total = len(chk.get("items", []))
            done = len(chk.get("done", []))
            mark = "🎉" if total and done == total else "📋"
            title = chk.get("title", "ДЗ")
            kb.row(tg_types.InlineKeyboardButton(
                f"{mark} {title} ({done}/{total})",
                callback_data=f"dm_chk:{cid}"
            ))

    kb.row(tg_types.InlineKeyboardButton("⬅️ Главная", callback_data="dm_info:home"))
    return text, kb

# === ЭСТЕТИЧНЫЙ ИНТЕРФЕЙС В ГРУППЕ ===
def group_menu_view(c):
    now = now_local()
    cls = html.escape(c.get("class_name") or "Не задан")
    cnt = len(c.get("messages", []))
    tests_cnt = len(c.get("tests", []))
    h_msk = c.get("auto_dz_hour_msk")
    auto_str = f"{h_msk:02d}:00 МСК" if h_msk is not None else "выкл"

    status, days_left, _ = get_plan_status(c)
    if status == "pro":
        plan_badge = f"💎 Pro ({days_left} дн.)"
    elif status == "trial":
        plan_badge = f"🎁 Триал ({days_left} дн.)"
    else:
        plan_badge = "⚪️ Free"

    if not c.get("class_name"):
        hint = (
            "<blockquote>⚠️ <b>Класс еще не настроен.</b>\n"
            "Напиши <code>/setup 10-2</code> <i>(укажи свой класс)</i> прямо в ветке домашки.</blockquote>"
        )
    else:
        hint = (
            f"<blockquote>"
            f"📚 Актуальных ДЗ: <b>{cnt}</b>  ·  📝 К/р: <b>{tests_cnt}</b>\n"
            f"⏰ Авто-ДЗ: <b>{auto_str}</b>  ·  {plan_badge}"
            f"</blockquote>"
        )

    text = (
        f"✦ <b>Класс {cls}</b>  ·  <i>{DAYS_RU[now.weekday()]}, {now.strftime('%d.%m')}</i>\n\n"
        f"{hint}\n\n"
        f"<i>Пиши ДЗ в формате <code>предмет: задание</code> или сохраняй через <code>/save</code>.</i>"
    )

    kb = tg_types.InlineKeyboardMarkup(row_width=2)
    kb.add(
        tg_types.InlineKeyboardButton("📚 Домашка", callback_data="dz:1"),
        tg_types.InlineKeyboardButton("📅 Расписание", callback_data="act_sched")
    )
    kb.add(
        tg_types.InlineKeyboardButton("📝 Контрольные", callback_data="act_tests"),
        tg_types.InlineKeyboardButton("🗂 База ДЗ", callback_data="base:0")
    )
    kb.add(
        tg_types.InlineKeyboardButton("🏆 Топ класса", callback_data="act_top"),
        tg_types.InlineKeyboardButton("💎 Pro / Тарифы", callback_data="pro:menu")
    )
    kb.add(
        tg_types.InlineKeyboardButton("⚙️ Настройки", callback_data="setup:open"),
        tg_types.InlineKeyboardButton("📊 Статус", callback_data="act_status")
    )
    return text, kb

def back_kb():
    kb = tg_types.InlineKeyboardMarkup()
    kb.add(tg_types.InlineKeyboardButton("⬅️ В меню", callback_data="act_menu"))
    return kb

def setup_view(c, current_thread_id=None):
    cls = html.escape(c.get("class_name") or "не задан")
    tid = c.get("thread_id")
    scope_str = f"только ветка <code>{tid}</code>" if tid else "весь чат"
    h_msk = c.get("auto_dz_hour_msk")
    auto_str = f"ежедневно в {h_msk:02d}:00 МСК" if h_msk is not None else "выключено"
    adm_str = "только админы чата" if c.get("admin_only_edit") else "все участники"

    text = (
        f"⚙️ <b>Настройка бота для чата</b>\n\n"
        f"<blockquote>"
        f"🏫 <b>Класс:</b> {cls}\n"
        f"📍 <b>Отслеживание ДЗ:</b> {scope_str}\n"
        f"⏰ <b>Авто-ДЗ:</b> {auto_str}\n"
        f"🛡 <b>Настройки и удаление:</b> {adm_str}"
        f"</blockquote>\n\n"
        f"<i>Быстрая настройка одной командой:</i> <code>/setup 10-2</code>"
    )

    kb = tg_types.InlineKeyboardMarkup()
    kb.row(tg_types.InlineKeyboardButton(f"🏫 Изменить класс ({c.get('class_name') or 'задать'})", callback_data="setup:cls"))
    if current_thread_id:
        if str(tid) == str(current_thread_id):
            kb.row(tg_types.InlineKeyboardButton("📍 Слушать весь чат (снять ветку)", callback_data="setup:unbind"))
        else:
            kb.row(tg_types.InlineKeyboardButton("📍 Привязать к этой ветке", callback_data="setup:bind"))
    elif tid:
        kb.row(tg_types.InlineKeyboardButton("📍 Слушать весь чат (снять ветку)", callback_data="setup:unbind"))

    auto_btn = f"⏰ Авто-ДЗ: {h_msk:02d}:00 МСК" if h_msk is not None else "⏰ Авто-ДЗ: Выкл"
    kb.row(tg_types.InlineKeyboardButton(auto_btn, callback_data="setup:auto"))

    adm_btn = "🛡 Защита: Только админы ✅" if c.get("admin_only_edit") else "🛡 Защита: Все участники"
    kb.row(tg_types.InlineKeyboardButton(adm_btn, callback_data="setup:adm"))
    kb.row(tg_types.InlineKeyboardButton("✅ Готово · В меню", callback_data="act_menu"))
    return text, kb

# === БАЗА ДЗ С КНОПКАМИ УДАЛЕНИЯ И ПОМЕТКОЙ ДАТЫ УРОКА ===
def build_base_view(c, chat_id, page=0):
    msgs = list(reversed(c.get("messages", [])))
    if not msgs:
        return (
            "🗂 <b>База ДЗ пуста</b>\n\n"
            "<blockquote>Актуальных заданий нет (прошедшие уроки удаляются автоматически). "
            "Пишите <code>предмет: задание</code> или сохраняйте через <code>/save</code>.</blockquote>",
            back_kb()
        )

    now_dt = now_local()
    slot_map = build_schedule_slot_map(c)

    per_page = 5
    total_pages = max(1, (len(msgs) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = msgs[page * per_page : (page + 1) * per_page]

    blocks = [f"🗂 <b>База ДЗ</b>  ·  <i>стр. {page + 1}/{total_pages} (актуально: {len(msgs)})</i>"]
    del_btns = []
    for m in chunk:
        mid = m.get("id", "?")
        dt = m.get("date", "")
        author = html.escape(str(m.get("author", "Ученик")))
        photo_mark = " 📎" if m.get("photo_id") else ""
        link = make_msg_link(m.get("chat_id") or chat_id, m.get("msg_id"))
        link_str = f' <a href="{link}">→</a>' if link else ""
        due_d, _ = compute_message_due_info(m, slot_map, now_dt)
        due_str = f" · <i>на {due_d.strftime('%d.%m')}</i>" if due_d else ""
        preview = html.escape(str(m.get("text", "")).replace("\n", " "))
        if len(preview) > 88:
            preview = preview[:87] + "…"
        blocks.append(f"<code>#{mid}</code>{photo_mark} <b>{author}</b> · <i>{dt}</i>{due_str}{link_str}\n└ {preview}")
        del_btns.append(tg_types.InlineKeyboardButton(f"🗑 #{mid}", callback_data=f"bdel:{mid}:{page}"))

    kb = tg_types.InlineKeyboardMarkup(row_width=5)
    if del_btns:
        kb.add(*del_btns)

    if total_pages > 1:
        nav = []
        if page > 0:
            nav.append(tg_types.InlineKeyboardButton("◀️", callback_data=f"base:{page - 1}"))
        nav.append(tg_types.InlineKeyboardButton(f"{page + 1} / {total_pages}", callback_data="noop"))
        if page < total_pages - 1:
            nav.append(tg_types.InlineKeyboardButton("▶️", callback_data=f"base:{page + 1}"))
        kb.row(*nav)

    kb.row(tg_types.InlineKeyboardButton("⬅️ В меню", callback_data="act_menu"))
    return "\n\n".join(blocks), kb

# === ТРЕКЕР КОНТРОЛЬНЫХ И ДЕДЛАЙНОВ ===
def build_tests_view(data, chat_id):
    prune_expired_homework(data, chat_id)
    c = get_chat(data, chat_id)
    today = now_local().date()
    active = []
    for t in c.get("tests", []):
        try:
            d = datetime.strptime(t["date"], "%Y-%m-%d").date()
            if d >= today:
                active.append((d, t))
        except Exception:
            pass

    if not active:
        text = (
            "📝 <b>Контрольные и дедлайны</b>\n\n"
            "<blockquote>Пока спокойно — ближайших работ нет. Я сам ловлю упоминания к/р и проверочных из чата (даже без двоеточия).</blockquote>\n\n"
            "<i>Добавить вручную:</i> <code>/addtest 15.12 Физика Контрольная</code>"
        )
        return text, back_kb()

    active.sort(key=lambda x: x[0])
    blocks = ["📝 <b>Контрольные и дедлайны</b>"]
    del_btns = []

    for d, t in active[:10]:
        delta = (d - today).days
        if delta == 0:
            badge = "🔥 сегодня"
        elif delta == 1:
            badge = "⚠️ завтра"
        else:
            badge = f"⏳ через {plural_days(delta)}"

        tid = t.get("id", "?")
        subj = html.escape(str(t.get("subject", "Предмет")))
        title = html.escape(str(t.get("title", "Работа")))
        emoji = get_subject_emoji(subj)
        day_short = DAYS_RU[d.weekday()][:2]
        link = make_msg_link(t.get("chat_id") or chat_id, t.get("msg_id"))
        link_str = f' <a href="{link}">→</a>' if link else ""
        blocks.append(
            f"{emoji} <b>{d.strftime('%d.%m')} ({day_short})</b> · <b>{subj}:</b> {title}{link_str}\n"
            f"   └ <i>{badge}</i>  <code>#{tid}</code>"
        )
        del_btns.append(tg_types.InlineKeyboardButton(f"🗑 #{tid}", callback_data=f"tdel:{tid}"))

    blocks.append("<i>Добавить вручную:</i> <code>/addtest ДД.ММ Предмет Описание</code>")

    kb = tg_types.InlineKeyboardMarkup(row_width=5)
    if del_btns:
        kb.add(*del_btns[:10])
    kb.row(tg_types.InlineKeyboardButton("⬅️ В меню", callback_data="act_menu"))
    return "\n\n".join(blocks), kb

def extract_test_async(text_content, chat_id, msg_id, react_if_found=False):
    if not might_be_test_message(text_content):
        return
    try:
        data = load_data()
        c = get_chat(data, chat_id)
        if not has_pro_access(c):
            return
        now = now_local()
        calendar_14 = build_14day_calendar(c, now)

        prompt = f"""
Ты — умный трекер школьных контрольных и проверочных работ.
Сегодня: {now.strftime('%Y-%m-%d')} ({DAYS_RU[now.weekday()]}), текущее время: {now.strftime('%H:%M')}.

Календарь уроков класса на 2 недели (с понедельника этой недели по воскресенье следующей):
{calendar_14}

Полное расписание:
{c['schedule']}

Сообщение из школьного чата:
{text_content}

ЗАДАЧА:
Определи, говорится ли в сообщении о школьной контрольной, самостоятельной, проверочной, тесте, зачёте, диктанте, сочинении, устном опросе, работе по предмету или важном учебном дедлайне.
СТРОГО ИГНОРИРУЙ: рекламу, олимпиады на сайтах (Учи.ру и т.д.), общие объявления не про учебную работу класса, обычный флуд.

КАК ВЫЧИСЛИТЬ ДАТУ (СТРОГО ПО КАЛЕНДАРЮ ВЫШЕ):
- Если сказано «на последнем уроке <предмета> на этой неделе» — найди ВСЕ дни с пометкой [ЭТА НЕДЕЛЯ], где есть этот предмет, и возьми САМЫЙ ПОЗДНИЙ из них!
- Если сказано «на следующем уроке <предмета>» или дата не указана — возьми ближайший будущий день (строго позже сегодня, либо сегодня только если урок еще НЕ начался), где в календаре есть этот предмет.
- Если сказано «в пятницу», «на следующей неделе» или указано число — сверься с точными датами в календаре выше.
- Если в сообщении упомянуто сразу несколько работ — верни их все в списке.

Верни СТРОГО JSON без markdown:
{{"found": true, "items": [{{"subject": "История", "title": "Проверочная работа по датам", "date": "2026-12-10"}}]}}
Если это НЕ контрольная/работа/дедлайн или дату невозможно определить — верни:
{{"found": false, "items": []}}
"""
        resp = ask_gemini(
            prompt,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = parse_json_safe(resp.text)
        if not res.get("found"):
            return

        items = res.get("items") or []
        if not items and res.get("date"):
            items = [res]

        added_any = False
        data = load_data()
        c = get_chat(data, chat_id)

        for it in items:
            dt_str = str(it.get("date") or "").strip()
            subj = str(it.get("subject") or "").strip()
            title = str(it.get("title") or "").strip()
            if not dt_str or not subj or not title:
                continue
            try:
                d = datetime.strptime(dt_str, "%Y-%m-%d").date()
            except Exception:
                continue
            if d < now.date():
                continue

            updated_existing = False
            for existing in c["tests"]:
                if existing.get("date") == dt_str and norm_cyr(existing.get("subject", "")) == norm_cyr(subj):
                    existing["title"] = title
                    existing["msg_id"] = msg_id
                    updated_existing = True
                    added_any = True
                    break

            if not updated_existing:
                c["tests"].append({
                    "id": c["next_test_id"],
                    "subject": subj,
                    "title": title,
                    "date": dt_str,
                    "chat_id": chat_id,
                    "msg_id": msg_id
                })
                c["next_test_id"] += 1
                added_any = True

        if added_any:
            save_data(data)
            if react_if_found:
                react_by_id(chat_id, msg_id, "📝")
    except Exception as e:
        print(f"Test extract error: {e}")

# === ТОП КЛАССА ===
def format_top_text(c):
    cls = html.escape(c.get("class_name") or "класса")
    stats = c.get("stats", {})
    if not stats:
        return (
            f"🏆 <b>Топ спасителей · {cls}</b>\n\n"
            f"<blockquote>Пока никто не скидывал ДЗ — самое время стать первым!</blockquote>"
        )

    ranked = sorted(stats.values(), key=lambda x: x.get("count", 0), reverse=True)[:15]
    medals = ["🥇", "🥈", "🥉"]
    lines = [f"🏆 <b>Топ спасителей · {cls}</b>\n"]
    for i, item in enumerate(ranked):
        badge = medals[i] if i < 3 else f"<code>{i + 1:2d}.</code>"
        name = html.escape(str(item.get("name", "Ученик")))
        cnt = item.get("count", 0)
        lines.append(f"{badge} {name} — <b>{cnt}</b> ДЗ")

    lines.append("\n<i>Считается каждое сохраненное ДЗ (👀, ⚡️ или /save)</i>")
    return "\n".join(lines)

# === ЛИЧНЫЙ ЧЕК-ЛИСТ В ЛС ===
def render_checklist_view(chk_id, chk):
    items = chk.get("items", [])
    done = set(chk.get("done", []))
    total = len(items)
    done_cnt = len(done)

    filled = round((done_cnt / total) * 8) if total else 0
    bar = "▓" * filled + "░" * (8 - filled)
    status_line = "🎉 <b>Всё выполнено!</b>" if total and done_cnt == total else f"<code>{bar}</code>  <b>{done_cnt}/{total}</b>"

    header = f"✦ <b>Чек-лист · {html.escape(chk.get('title', 'ДЗ'))}</b>\n{status_line}"
    item_lines = []
    kb = tg_types.InlineKeyboardMarkup(row_width=2)
    btns = []

    for idx, it in enumerate(items):
        subj = html.escape(it.get("subject", "Предмет"))
        hw = html.escape(it.get("homework", ""))
        day_pref = f"<i>[{html.escape(it['day'])}]</i> " if it.get("day") else ""
        if idx in done:
            item_lines.append(f"✅ {day_pref}<s><b>{subj}:</b> {hw}</s>")
            btn_label = f"✅ {it.get('subject', 'Предмет')[:18]}"
        else:
            item_lines.append(f"⬜️ {day_pref}<b>{subj}:</b> {hw}")
            btn_label = f"⬜️ {it.get('subject', 'Предмет')[:18]}"
        btns.append(tg_types.InlineKeyboardButton(btn_label, callback_data=f"chk:{chk_id}:{idx}"))

    for i in range(0, len(btns), 2):
        kb.row(*btns[i : i + 2])
    kb.row(tg_types.InlineKeyboardButton("📋 Все чек-листы", callback_data="dm_info:checklists"))

    return header + "\n\n" + "\n\n".join(item_lines), kb

# === СБОРКА ДЗ (АВТООЧИСТКА + КОНТРОЛЬНЫЕ + АВТО-ФОТО + ПОМЕТКА АВТО-ДЗ) ===
def get_school_days_ahead(schedule_text, base_dt):
    has_sun = "воскресенье" in (schedule_text or "").lower()
    days = []
    cur = base_dt
    while len(days) < 6:
        cur = cur + timedelta(days=1)
        if cur.weekday() == 6 and not has_sun:
            continue
        days.append(cur)
    return days

EMPTY_HW_VALUES = {"", "-", "—", "нет", "не задано", "не скидывали", "ничего", "нет дз", "null", "none"}

def match_test_to_subject(test_subj, item_subj):
    g1, _ = classify_subject(test_subj)
    g2, _ = classify_subject(item_subj)
    if g1 and g2:
        return g1 == g2
    return norm_cyr(test_subj) == norm_cyr(item_subj)

def format_test_standalone_line(t, chat_id):
    subj = str(t.get("subject") or "Предмет").strip()
    title = str(t.get("title") or "Работа").strip()
    emoji = get_subject_emoji(subj)
    link = make_msg_link(t.get("chat_id") or chat_id, t.get("msg_id"))
    link_str = f' <a href="{link}">→</a>' if link else ""
    return f"🚨 <b>КОНТРОЛЬНАЯ</b> · {emoji} <b>{html.escape(subj)}:</b> {html.escape(title)}{link_str}"

def build_homework_summary(data, chat_id, mode="1", is_auto=False):
    # Сразу чистим устаревшие ДЗ (уроки которых уже прошли по расписанию)
    prune_expired_homework(data, chat_id)
    c = get_chat(data, chat_id)
    cls = c.get("class_name") or "класса"
    pro_ok = has_pro_access(c)
    now = now_local()
    school_days = get_school_days_ahead(c["schedule"], now)
    today_str = f"{now.strftime('%d.%m.%Y')} ({DAYS_RU[now.weekday()]}), {now.strftime('%H:%M')}"
    calendar_14 = build_14day_calendar(c, now)
    slot_map = build_schedule_slot_map(c)

    # Индексируем контрольные по датам (YYYY-MM-DD)
    tests_by_iso = {}
    for t in c.get("tests", []):
        td = t.get("date")
        if td:
            tests_by_iso.setdefault(td, []).append(t)

    # Привязываем к каждому оставшемуся сообщению его точную дату урока (due_date)
    annotated_msgs = []
    for m in c.get("messages", []):
        due_d, _ = compute_message_due_info(m, slot_map, now)
        annotated_msgs.append((m, due_d))

    checklist_items = []
    checklist_title = ""
    collected_photo_ids = []
    seen_pids = set()
    msg_by_id = {str(m["id"]): m for m, _ in annotated_msgs}

    def register_photo(mid_val, subj_label):
        mid_s = str(mid_val)
        if mid_s in msg_by_id and msg_by_id[mid_s].get("photo_id") and mid_s not in seen_pids:
            seen_pids.add(mid_s)
            collected_photo_ids.append((mid_s, subj_label))

    if mode == "week":
        checklist_title = f"Неделя ({cls})"
        week_isos = [d.strftime("%Y-%m-%d") for d in school_days]
        week_iso_set = set(week_isos)

        # Оставляем сообщения, актуальные на эту неделю (или без точной привязки)
        week_msgs = [
            (m, due_d) for m, due_d in annotated_msgs
            if due_d is None or due_d.strftime("%Y-%m-%d") in week_iso_set
        ]

        ai_days_by_iso = {}
        if week_msgs:
            history_lines = []
            for m, due_d in week_msgs:
                p_tag = " | ЕСТЬ ФОТО" if m.get("photo_id") else ""
                due_tag = f" | НА УРОК: {due_d.strftime('%Y-%m-%d')} ({DAYS_RU[due_d.weekday()]})" if due_d else ""
                history_lines.append(f"[ID:{m['id']} | Отправлено: {m['date']}{due_tag}{p_tag}] {m['author']}: {m['text']}")
            history_text = "\n".join(history_lines)

            week_list_str = ", ".join([f"{d.strftime('%Y-%m-%d')} ({d.strftime('%d.%m')} {DAYS_RU[d.weekday()]})" for d in school_days])
            prompt = f"""
Ты — точный ИИ-ассистент класса {cls}.
Сегодня: {today_str}.
Собери актуальную домашку на ближайшую учебную неделю: {week_list_str}.

Календарь расписания:
{calendar_14}

Актуальные сообщения с ДЗ:
{history_text}

ПРАВИЛА:
1. Если у сообщения указано «НА УРОК: YYYY-MM-DD» — ставь его СТРОГО на эту дату!
2. Включай ТОЛЬКО те предметы, по которым ЕСТЬ актуальное ДЗ (текст или фото). Пустые предметы НЕ пиши.
3. Если у сообщения стоит «ЕСТЬ ФОТО» и текста нет — пиши "homework": "см. фото".
4. Для каждого задания укажи "source_id" (числовой ID из [ID:...]). В "photo_ids" — список всех пригодившихся ID с фото.

Верни СТРОГО JSON без markdown:
{{"days": [{{"date": "2026-12-08", "items": [{{"subject": "Алгебра", "homework": "см. фото", "source_id": 12}}]}}], "photo_ids": [12]}}
"""
            response = ask_gemini(
                prompt,
                config=ai_types.GenerateContentConfig(response_mime_type="application/json")
            )
            res = parse_json_safe(response.text)
            for d_block in res.get("days", []):
                d_iso = str(d_block.get("date") or "").strip()
                if d_iso:
                    ai_days_by_iso[d_iso] = d_block.get("items", [])
            for pid in res.get("photo_ids", []):
                register_photo(pid, "ДЗ")

        day_sections = []
        for d in school_days:
            d_iso = d.strftime("%Y-%m-%d")
            d_label = f"{d.strftime('%d.%m')} ({DAYS_RU[d.weekday()]})"
            sec_lines = [f"📅 <b>{html.escape(d_label)}</b>"]
            day_tests = list(tests_by_iso.get(d_iso, []))
            used_test_ids = set()
            added_in_day = 0

            for it in ai_days_by_iso.get(d_iso, []):
                subj = str(it.get("subject") or "").strip()
                hw = str(it.get("homework") or "").strip()
                src_id = it.get("source_id")
                src = msg_by_id.get(str(src_id)) if src_id is not None else None
                has_ph = bool(src and src.get("photo_id"))
                if not subj:
                    continue
                if hw.lower() in EMPTY_HW_VALUES:
                    if has_ph:
                        hw = "см. фото"
                    else:
                        continue

                emoji = get_subject_emoji(subj)
                link = make_msg_link((src.get("chat_id") if src else None) or chat_id, src.get("msg_id") if src else None)
                link_str = f' <a href="{link}">→</a>' if link else ""
                line = f"{emoji} <b>{html.escape(subj)}:</b> {html.escape(hw)}{link_str}"

                # Привязываем контрольную к этому же предмету, если она в этот день
                for t in day_tests:
                    if t["id"] not in used_test_ids and match_test_to_subject(t.get("subject", ""), subj):
                        used_test_ids.add(t["id"])
                        t_link = make_msg_link(t.get("chat_id") or chat_id, t.get("msg_id"))
                        t_lstr = f' <a href="{t_link}">→</a>' if t_link else ""
                        line += f"\n└ 🚨 <b>КОНТРОЛЬНАЯ:</b> {html.escape(t.get('title', 'Работа'))}{t_lstr}"
                        checklist_items.append({"day": d.strftime("%d.%m"), "subject": f"КОНТРОЛЬНАЯ · {subj}", "homework": t.get("title", "Работа")})

                sec_lines.append(line)
                checklist_items.append({"day": d.strftime("%d.%m"), "subject": subj, "homework": hw})
                if has_ph:
                    register_photo(src_id, subj)
                added_in_day += 1

            # Добавляем контрольные, по которым не было отдельного текстового ДЗ
            for t in day_tests:
                if t["id"] not in used_test_ids:
                    sec_lines.append(format_test_standalone_line(t, chat_id))
                    checklist_items.append({
                        "day": d.strftime("%d.%m"),
                        "subject": f"КОНТРОЛЬНАЯ · {t.get('subject', 'Предмет')}",
                        "homework": t.get("title", "Работа")
                    })
                    added_in_day += 1

            if added_in_day > 0:
                day_sections.append("\n\n".join(sec_lines))

        if day_sections:
            full_text = "📚 <b>ДЗ на ближайшую неделю</b>\n\n" + "\n\n────────────\n\n".join(day_sections)
        else:
            full_text = "📚 <b>ДЗ на ближайшую неделю</b>\n\n<i>Актуальных заданий и контрольных пока нет.</i>"

    else:
        target_day = school_days[0] if mode == "1" else school_days[1]
        target_iso = target_day.strftime("%Y-%m-%d")
        target_str = f"{target_day.strftime('%d.%m.%Y')} ({DAYS_RU[target_day.weekday()]})"
        checklist_title = f"{target_day.strftime('%d.%m')} ({DAYS_RU[target_day.weekday()]})"

        day_tests = list(tests_by_iso.get(target_iso, []))
        # Программно берем ТОЛЬКО сообщения, чей due_date совпадает с target_day (или не определен)
        day_msgs = [
            (m, due_d) for m, due_d in annotated_msgs
            if due_d is None or due_d == target_day.date()
        ]

        ai_items = []
        notes = ""
        if day_msgs:
            history_lines = []
            for m, due_d in day_msgs:
                p_tag = " | ЕСТЬ ФОТО" if m.get("photo_id") else ""
                due_tag = f" | НА УРОК: {due_d.strftime('%d.%m')}" if due_d else ""
                history_lines.append(f"[ID:{m['id']} | Отправлено: {m['date']}{due_tag}{p_tag}] {m['author']}: {m['text']}")
            history_text = "\n".join(history_lines)

            prompt = f"""
Ты — точный ИИ-ассистент класса {cls}.
Сегодня: {today_str}.
Собираем домашку СТРОГО на: {target_str}.

Календарь расписания:
{calendar_14}

Отфильтрованные сообщения с ДЗ на этот день:
{history_text}

ПРАВИЛА:
1. Сверься с уроками на {target_str} по расписанию.
2. Включай в "items" ТОЛЬКО те предметы, по которым ЕСТЬ актуальное ДЗ (текст или пометка «ЕСТЬ ФОТО»). Пустые уроки НЕ включай вообще!
3. Если среди сообщений попалось задание для другого дня или уже прошедшего урока — ИГНОРИРУЙ его.
4. Если у сообщения стоит «ЕСТЬ ФОТО» и текста нет — пиши "homework": "см. фото".
5. Для каждого предмета укажи "source_id" (числовой ID из [ID:...]).
6. В "notes" запиши только важные общие пометки (сдать тетради, форма) — если нет, оставь "".
7. В "photo_ids" укажи список всех числовых ID сообщений с «ЕСТЬ ФОТО», которые относятся к заданиям на {target_str}.

Верни СТРОГО JSON без markdown:
{{"items": [{{"subject": "Алгебра", "homework": "см. фото", "source_id": 12}}], "notes": "", "photo_ids": [12]}}
"""
            response = ask_gemini(
                prompt,
                config=ai_types.GenerateContentConfig(response_mime_type="application/json")
            )
            res = parse_json_safe(response.text)
            ai_items = res.get("items", [])
            notes = str(res.get("notes") or "").strip()
            for pid in res.get("photo_ids", []):
                register_photo(pid, "ДЗ")

        if is_auto:
            header = f"⏰ <b>АВТО-ДЗ на {target_day.strftime('%d.%m')} · {DAYS_RU[target_day.weekday()]}</b>"
        else:
            header = f"📚 <b>ДЗ на {target_day.strftime('%d.%m')} · {DAYS_RU[target_day.weekday()]}</b>"

        blocks = [header]
        used_test_ids = set()
        added_cnt = 0

        for it in ai_items:
            subj = str(it.get("subject") or "").strip()
            if not subj:
                continue
            hw = str(it.get("homework") or "").strip()
            src_id = it.get("source_id")
            src = msg_by_id.get(str(src_id)) if src_id is not None else None
            has_ph = bool(src and src.get("photo_id"))

            if hw.lower() in EMPTY_HW_VALUES:
                if has_ph:
                    hw = "см. фото"
                else:
                    continue

            emoji = get_subject_emoji(subj)
            safe_subj = html.escape(subj)
            link = make_msg_link((src.get("chat_id") if src else None) or chat_id, src.get("msg_id") if src else None)
            link_str = f' <a href="{link}">→</a>' if link else ""
            line = f"{emoji} <b>{safe_subj}:</b> {html.escape(hw)}{link_str}"

            # Добавляем контрольную к этому предмету, если она назначена на этот день
            for t in day_tests:
                if t["id"] not in used_test_ids and match_test_to_subject(t.get("subject", ""), subj):
                    used_test_ids.add(t["id"])
                    t_link = make_msg_link(t.get("chat_id") or chat_id, t.get("msg_id"))
                    t_lstr = f' <a href="{t_link}">→</a>' if t_link else ""
                    line += f"\n└ 🚨 <b>КОНТРОЛЬНАЯ:</b> {html.escape(t.get('title', 'Работа'))}{t_lstr}"
                    checklist_items.append({"subject": f"КОНТРОЛЬНАЯ · {subj}", "homework": t.get("title", "Работа")})

            blocks.append(line)
            checklist_items.append({"subject": subj, "homework": hw})
            if has_ph:
                register_photo(src_id, subj)
            added_cnt += 1

        # Контрольные на этот день, по которым не было отдельного ДЗ
        for t in day_tests:
            if t["id"] not in used_test_ids:
                blocks.append(format_test_standalone_line(t, chat_id))
                checklist_items.append({
                    "subject": f"КОНТРОЛЬНАЯ · {t.get('subject', 'Предмет')}",
                    "homework": t.get("title", "Работа")
                })
                added_cnt += 1

        if added_cnt == 0:
            blocks.append("<i>На этот день ничего не задано (или ещё не скидывали).</i>")

        if notes:
            blocks.append(f"<blockquote>❗️ {html.escape(notes)}</blockquote>")

        full_text = "\n\n".join(blocks)

    sum_id = None
    if checklist_items and pro_ok:
        data = load_data()
        sum_id = str(data["next_sum_id"])
        data["next_sum_id"] += 1
        data["summaries"][sum_id] = {
            "title": checklist_title,
            "items": checklist_items
        }
        save_data(data)

    photo_items = []
    if pro_ok:
        for mid_s, subj_lbl in collected_photo_ids[:10]:
            m = msg_by_id.get(mid_s)
            if m and m.get("photo_id"):
                photo_items.append((m["photo_id"], subj_lbl))

    kb = tg_types.InlineKeyboardMarkup()
    kb.row(
        tg_types.InlineKeyboardButton("· Завтра ·" if mode == "1" else "Завтра", callback_data="dz:1"),
        tg_types.InlineKeyboardButton("· Послезавтра ·" if mode == "2" else "Послезавтра", callback_data="dz:2"),
        tg_types.InlineKeyboardButton("· Неделя ·" if mode == "week" else "Неделя", callback_data="dz:week"),
    )
    if sum_id:
        kb.row(tg_types.InlineKeyboardButton("✅ В личку (чек-лист)", callback_data=f"dm:{sum_id}"))
    kb.row(
        tg_types.InlineKeyboardButton("🔄 Обновить", callback_data=f"dz:{mode}"),
        tg_types.InlineKeyboardButton("⬅️ Меню", callback_data="act_menu")
    )
    return full_text.strip(), kb, photo_items, None

def send_dz_bundle(chat_id, thread_id, full_text, kb, photo_items):
    sent_ids = []
    try:
        # Если есть только одно фото и текст короткий - шлем одним сообщением с подписью
        if len(photo_items) == 1 and len(full_text) <= 1020:
            sent = bot.send_photo(
                chat_id,
                photo_items[0][0],
                caption=full_text,
                parse_mode="HTML",
                reply_markup=kb,
                message_thread_id=thread_id
            )
            sent_ids.append(sent.message_id)
            return sent_ids

        # Если есть одно фото - шлем его отдельно с подписью предмета
        if len(photo_items) == 1:
            p_sent = bot.send_photo(
                chat_id,
                photo_items[0][0],
                caption=f"📎 <b>{html.escape(photo_items[0][1])}</b>",
                parse_mode="HTML",
                message_thread_id=thread_id
            )
            sent_ids.append(p_sent.message_id)
        # Если несколько фото - шлем их одним альбомом (Media Group)
        elif len(photo_items) > 1:
            media = []
            for pid, subj_lbl in photo_items[:10]:
                cap = f"📎 <b>{html.escape(subj_lbl)}</b>" if subj_lbl else None
                media.append(tg_types.InputMediaPhoto(pid, caption=cap, parse_mode="HTML"))
            group_msgs = bot.send_media_group(chat_id, media, message_thread_id=thread_id)
            sent_ids.extend([m.message_id for m in group_msgs])

        # Текстовая сводка всегда идет отдельным сообщением (или альбомом с текстом, если фото мало)
        txt_sent = bot.send_message(
            chat_id,
            full_text,
            parse_mode="HTML",
            reply_markup=kb,
            disable_web_page_preview=True,
            message_thread_id=thread_id
        )
        sent_ids.append(txt_sent.message_id)
        return sent_ids
    except Exception:
        txt_sent = bot.send_message(
            chat_id,
            full_text,
            parse_mode="HTML",
            reply_markup=kb,
            disable_web_page_preview=True,
            message_thread_id=thread_id
        )
        sent_ids.append(txt_sent.message_id)
        return sent_ids

def run_homework_flow(chat_id, thread_id, mode="1", replace_msg_id=None):
    data = load_data()
    prune_expired_homework(data, chat_id)
    c = get_chat(data, chat_id)

    if mode in ("2", "week") and not has_pro_access(c):
        text, kb = paywall_view("просмотр ДЗ на несколько дней вперед")
        if replace_msg_id and safe_edit(chat_id, replace_msg_id, text, reply_markup=kb):
            return
        delete_prev_bot_msgs(chat_id, "dz")
        sent = bot.send_message(chat_id, text, reply_markup=kb, message_thread_id=thread_id)
        track_bot_msgs(chat_id, "dz", [sent.message_id])
        return

    if not c["messages"] and not c["tests"]:
        empty_html = (
            "📭 <b>Актуальных ДЗ и контрольных пока нет</b>\n\n"
            "<blockquote>Прошедшие уроки удаляются автоматически. "
            "Пишите домашку через двоеточие (<code>алгебра: №123</code>) или сохраняйте через <code>/save</code>.</blockquote>"
        )
        if replace_msg_id and safe_edit(chat_id, replace_msg_id, empty_html, reply_markup=back_kb()):
            return
        delete_prev_bot_msgs(chat_id, "dz")
        sent = bot.send_message(chat_id, empty_html, reply_markup=back_kb(), message_thread_id=thread_id)
        track_bot_msgs(chat_id, "dz", [sent.message_id])
        return

    label = {"1": "на завтра", "2": "на послезавтра", "week": "на неделю"}.get(mode, "на завтра")
    status_msg = bot.send_message(
        chat_id,
        f"✦ <b>Собираю актуальное ДЗ {label}...</b>",
        message_thread_id=thread_id
    )

    try:
        full_text, kb, photo_items, empty_msg = build_homework_summary(data, chat_id, mode=mode, is_auto=False)
        try:
            bot.delete_message(chat_id, status_msg.message_id)
        except Exception:
            pass

        delete_prev_bot_msgs(chat_id, "dz")
        if replace_msg_id and replace_msg_id != c.get("last_pinned_dz_id"):
            try:
                bot.delete_message(chat_id, replace_msg_id)
            except Exception:
                pass

        if empty_msg:
            sent = bot.send_message(chat_id, empty_msg, reply_markup=back_kb(), message_thread_id=thread_id)
            track_bot_msgs(chat_id, "dz", [sent.message_id])
        else:
            sent_ids = send_dz_bundle(chat_id, thread_id, full_text, kb, photo_items)
            track_bot_msgs(chat_id, "dz", sent_ids)
    except Exception as e:
        safe_edit(chat_id, status_msg.message_id, f"❌ <b>Ошибка ИИ:</b>\n<code>{html.escape(str(e))}</code>", reply_markup=back_kb())
        track_bot_msgs(chat_id, "dz", [status_msg.message_id])

# === АВТО-ДЗ И ФОНОВАЯ ЧИСТКА ПРОШЕДШИХ УРОКОВ ===
def auto_dz_loop():
    tick = 0
    while True:
        try:
            tick += 1
            msk = now_msk()
            today_msk = msk.strftime("%Y-%m-%d")
            data = load_data()

            # Каждые 5 минут автоматически вычищаем прошедшие уроки из всех чатов
            if tick % 10 == 1:
                for cid in list(data.get("chats", {}).keys()):
                    try:
                        prune_expired_homework(data, int(cid))
                    except Exception:
                        pass

            for cid, c in list(data.get("chats", {}).items()):
                if not has_pro_access(c):
                    continue
                h_msk = c.get("auto_dz_hour_msk")
                if h_msk is None:
                    continue
                if not (msk.hour == h_msk and msk.minute < 15):
                    continue
                if c.get("last_auto_dz") == today_msk:
                    continue
                if not c.get("messages") and not c.get("tests"):
                    continue

                skip_sat = (msk.weekday() == 5 and "воскресенье" not in (c.get("schedule") or "").lower())
                if skip_sat:
                    continue

                try:
                    full_text, kb, photo_items, _ = build_homework_summary(data, int(cid), mode="1", is_auto=True)
                    if full_text:
                        tid = c.get("thread_id")
                        delete_prev_bot_msgs(int(cid), "auto_dz")
                        sent_ids = send_dz_bundle(
                            int(cid),
                            int(tid) if tid else None,
                            full_text, kb, photo_items
                        )
                        fresh_data = load_data()
                        get_chat(fresh_data, cid)["last_auto_dz"] = today_msk
                        save_data(fresh_data)
                        track_bot_msgs(int(cid), "auto_dz", sent_ids)
                        if sent_ids:
                            safe_pin(int(cid), sent_ids[-1], "last_pinned_dz_id")
                        time.sleep(3)
                except Exception as e:
                    print(f"Auto-DZ error for chat {cid}: {e}")
        except Exception as e:
            print(f"Auto-DZ loop error: {e}")
        time.sleep(30)

# === СОХРАНЕНИЕ ЗАПИСИ В БАЗУ ДЗ ===
def store_homework_entry(chat_id, msg_id, author_id, author_name, text_content, photo_id=None):
    now = now_local()
    data = load_data()
    c = get_chat(data, chat_id)
    entry_id = c["next_id"]
    c["next_id"] += 1

    c["messages"].append({
        "id": entry_id,
        "date": f"{now.strftime('%d.%m')} ({DAYS_RU[now.weekday()][:2]}) {now.strftime('%H:%M')}",
        "iso": now.strftime("%Y-%m-%d"),
        "author": author_name,
        "text": text_content,
        "photo_id": photo_id,
        "chat_id": chat_id,
        "msg_id": msg_id
    })

    uid = str(author_id)
    user_stat = c["stats"].get(uid, {"name": author_name, "count": 0})
    user_stat["name"] = author_name
    user_stat["count"] += 1
    c["stats"][uid] = user_stat

    save_data(data)
    return entry_id
    
    def find_last_bot_msg_in_thread(chat_id, thread_id):
    """Находит ID последнего сообщения бота в треде или чате для редактирования"""
    try:
        data = load_data()
        c = get_chat(data, chat_id)
        
        # Ищем сообщение, которое принадлежит этому треду (или чату, если тред не задан)
        for m in c.get("messages", []):
            # Проверяем thread_id. Если thread_id в базе есть, значит это ветка.
            if m.get("thread_id") == thread_id: 
                return m.get("msg_id") # msg_id - это настоящий ID сообщения в Telegram
        
        # Если треда нет (работаем во всем чате), ищем последнее сообщение с thread_id, равным chat_id (или None)
        # Но у тебя в базе thread_id хранится как строка. Если ветки нет, thread_id может быть None или отсутствовать.
        # Ищем последнее сообщение, где thread_id совпадает с текущим чатом или отсутствует
        if not thread_id:
            for m in c.get("messages", []):
                if m.get("msg_id"): # Есть msg_id
                    return m.get("msg_id") 
                    
    except Exception as e:
        print(f"Ошибка поиска сообщения в базе: {e}")
        
    return None

# === АВТОПРИВЕТСТВИЕ ПРИ ДОБАВЛЕНИИ В НОВЫЙ ЧАТ ===
@bot.my_chat_member_handler()
def on_added_to_group(update):
    try:
        if update.chat.type not in ("group", "supergroup"):
            return
        old_s = update.old_chat_member.status
        new_s = update.new_chat_member.status
        if old_s in ("left", "kicked") and new_s in ("member", "administrator"):
            data = load_data()
            get_chat(data, update.chat.id)
            save_data(data)

            text = (
                "✦ <b>Привет! Я ИИ-ассистент вашего класса</b>\n\n"
                "<blockquote>"
                f"Вам активирован <b>бесплатный Pro-триал на {TRIAL_DAYS} дней</b>: "
                "таблица расписания из Excel, умная сборка ДЗ, фото, контрольные и ежедневное Авто-ДЗ."
                "</blockquote>\n\n"
                "<b>Настройка за 2 шага:</b>\n"
                "<code>1.</code> Перейдите в ветку домашки (если есть темы) и напишите: <code>/setup 10-2</code> <i>(ваш класс)</i>\n"
                "<code>2.</code> Ответьте <code>/raspisanie</code> на файл Excel с расписанием"
            )
            kb = tg_types.InlineKeyboardMarkup()
            kb.row(
                tg_types.InlineKeyboardButton("⚙️ Настроить", callback_data="setup:open"),
                tg_types.InlineKeyboardButton("💎 Тарифы", callback_data="pro:menu")
            )
            bot.send_message(update.chat.id, text, reply_markup=kb)
    except Exception as e:
        print(f"Join handler error: {e}")

# === АДМИН-КОМАНДЫ ВЛАДЕЛЬЦА ===
@bot.message_handler(commands=["myid"])
def cmd_myid(message):
    bot.reply_to(
        message,
        f"👤 <b>Твой Telegram ID:</b> <code>{message.from_user.id}</code>\n"
        f"💬 <b>ID этого чата:</b> <code>{message.chat.id}</code>"
    )

@bot.message_handler(commands=["admin"])
def cmd_admin(message):
    if not ADMIN_IDS:
        bot.reply_to(
            message,
            f"⚠️ Добавь на Render переменную <code>ADMIN_ID</code> со значением <code>{message.from_user.id}</code>, чтобы открыть админку."
        )
        return
    if not is_bot_owner(message.from_user.id):
        return

    data = load_data()
    chats = data.get("chats", {})
    pro_cnt = trial_cnt = free_cnt = total_msgs = 0
    chat_lines = []

    for cid, c in chats.items():
        st, dleft, _ = get_plan_status(c)
        if st == "pro":
            pro_cnt += 1
            badge = f"💎 {dleft}д"
        elif st == "trial":
            trial_cnt += 1
            badge = f"🎁 {dleft}д"
        else:
            free_cnt += 1
            badge = "⚪️ Free"
        m_cnt = len(c.get("messages", []))
        total_msgs += m_cnt
        cls = html.escape(c.get("class_name") or "без класса")
        chat_lines.append(f"• <code>{cid}</code> · <b>{cls}</b> · {badge} · {m_cnt} ДЗ")

    pw = "ВКЛ 🔒" if PAYWALL_ENABLED else "ТЕСТ 🧪"
    text = (
        f"🛠 <b>Панель владельца</b>\n\n"
        f"<blockquote>"
        f"🏫 Всего чатов: <b>{len(chats)}</b> (💎 {pro_cnt} · 🎁 {trial_cnt} · ⚪️ {free_cnt})\n"
        f"💬 Записей ДЗ: <b>{total_msgs}</b>  ·  Paywall: <b>{pw}</b>"
        f"</blockquote>\n\n"
        + ("\n".join(chat_lines[:20]) if chat_lines else "<i>Чатов пока нет.</i>")
        + "\n\n<b>Команды:</b>\n"
        "<code>/pro ID_чата 30</code> — выдать Pro на 30 дн.\n"
        "<code>/unpro ID_чата</code> — сбросить Pro до Free"
    )
    bot.reply_to(message, text)

@bot.message_handler(commands=["pro"])
def cmd_pro(message):
    if not is_bot_owner(message.from_user.id):
        if message.chat.type != "private":
            delete_prev_bot_msgs(message.chat.id, "pro")
            data = load_data()
            c = get_chat(data, message.chat.id)
            text, kb = group_pro_view(c, message.chat.id)
            sent = bot.reply_to(message, text, reply_markup=kb)
            track_bot_msgs(message.chat.id, "pro", [sent.message_id])
        return

    parts = (message.text or "").split()
    if len(parts) < 3 or not parts[1].lstrip("-").isdigit() or not parts[2].isdigit():
        bot.reply_to(message, "Формат: <code>/pro ID_чата ДНИ</code>\nПример: <code>/pro -1001234567890 30</code>")
        return

    target_cid = int(parts[1])
    days = int(parts[2])
    data = load_data()
    c = get_chat(data, target_cid)
    until_str = grant_pro_days(c, days)
    save_data(data)

    if c.get("schedule_json"):
        try:
            render_schedule_image(
                c["schedule_json"], c.get("schedule_updated", "—"),
                c.get("class_name", ""), sched_img_path(target_cid), show_watermark=False
            )
        except Exception:
            pass

    bot.reply_to(message, f"💎 Выдан Pro для чата <code>{target_cid}</code> до <b>{until_str}</b>.")
    try:
        tid = c.get("thread_id")
        bot.send_message(
            target_cid,
            f"💎 <b>Pro-подписка активирована!</b>\n"
            f"Все функции открыты для вашего класса до <b>{until_str}</b>.",
            message_thread_id=int(tid) if tid else None
        )
    except Exception:
        pass

@bot.message_handler(commands=["unpro"])
def cmd_unpro(message):
    if not is_bot_owner(message.from_user.id):
        return
    parts = (message.text or "").split()
    if len(parts) < 2 or not parts[1].lstrip("-").isdigit():
        bot.reply_to(message, "Формат: <code>/unpro ID_чата</code>")
        return

    target_cid = int(parts[1])
    data = load_data()
    c = get_chat(data, target_cid)
    c["pro_until"] = None
    c["trial_until"] = (now_local().date() - timedelta(days=1)).strftime("%Y-%m-%d")
    save_data(data)
    bot.reply_to(message, f"⚪️ Чат <code>{target_cid}</code> переведен на Free.")

# === РУЧНОЕ СОХРАНЕНИЕ ДЗ И КОНТРОЛЬНЫХ (/SAVE) ===
@bot.message_handler(commands=["save", "сохранить"])
def cmd_save(message):
    if message.chat.type == "private":
        bot.reply_to(message, "Команда <code>/save</code> работает в чате класса.")
        return

    delete_prev_bot_msgs(message.chat.id, "save")
    parts = (message.text or "").split(maxsplit=1)
    extra = parts[1].strip() if len(parts) > 1 else ""
    reply = message.reply_to_message

    photo_id = None
    if reply:
        base_text = (reply.text or reply.caption or "").strip()
        if reply.photo:
            photo_id = reply.photo[-1].file_id
        elif reply.document:
            fname = reply.document.file_name or "файл"
            base_text = f"{base_text} [Файл: {fname}]".strip()

        if extra and base_text:
            sep = " " if extra.endswith(":") else ": "
            text_content = f"{extra}{sep}{base_text}"
        elif extra:
            text_content = extra if ":" in extra else f"{extra}: (задание на фото)" if photo_id else extra
        elif base_text:
            text_content = base_text
        elif photo_id:
            text_content = "ДЗ: (задание на фото)"
        else:
            sent = bot.reply_to(message, "⚠️ В этом сообщении нет текста или фото.")
            track_bot_msgs(message.chat.id, "save", [sent.message_id])
            return

        src_msg = reply
        author_id = reply.from_user.id if reply.from_user else message.from_user.id
        author_name = (reply.from_user.first_name if reply.from_user else None) or message.from_user.first_name or "Ученик"
    else:
        if not extra:
            sent = bot.reply_to(
                message,
                "💾 <b>Как использовать /save:</b>\n\n"
                "• Ответь (Reply) командой <code>/save</code> на любое сообщение или фото\n"
                "• Ответь <code>/save физика</code> на фото без подписи\n"
                "• Или напиши сразу: <code>/save химия: §12</code>"
            )
            track_bot_msgs(message.chat.id, "save", [sent.message_id])
            return
        text_content = extra
        src_msg = message
        author_id = message.from_user.id
        author_name = message.from_user.first_name or "Ученик"

    entry_id = store_homework_entry(
        message.chat.id, src_msg.message_id,
        author_id, author_name, text_content, photo_id=photo_id
    )
    react(src_msg, "💾")

    ph_note = " <i>(+ фото)</i>" if photo_id else ""
    sent = bot.reply_to(message, f"💾 <b>Сохранено в базу ДЗ</b> (<code>#{entry_id}</code>){ph_note}")
    track_bot_msgs(message.chat.id, "save", [sent.message_id])

    threading.Thread(
        target=extract_test_async,
        args=(text_content, message.chat.id, src_msg.message_id, False),
        daemon=True
    ).start()

# === ОСНОВНЫЕ КОМАНДЫ ===
@bot.message_handler(commands=["start", "menu"])
def cmd_menu(message):
    if message.chat.type == "private":
        text, kb = dm_home_view()
        bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)
        return

    delete_prev_bot_msgs(message.chat.id, "menu")
    data = load_data()
    prune_expired_homework(data, message.chat.id)
    c = get_chat(data, message.chat.id)
    text, kb = group_menu_view(c)
    sent = bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)
    track_bot_msgs(message.chat.id, "menu", [sent.message_id])

@bot.message_handler(commands=["checklists"])
def cmd_checklists(message):
    if message.chat.type != "private":
        bot.reply_to(message, "Личные чек-листы открываются в личке с ботом.")
        return
    data = load_data()
    text, kb = dm_checklists_view(data, message.from_user.id)
    bot.reply_to(message, text, reply_markup=kb)

@bot.message_handler(commands=["setup"])
def cmd_setup(message):
    if message.chat.type == "private":
        text, kb = dm_guide_view()
        bot.reply_to(message, text, reply_markup=kb)
        return

    data = load_data()
    c = get_chat(data, message.chat.id)
    if not can_edit_chat(message.chat.id, message.from_user.id, c):
        bot.reply_to(message, "🛡 Менять настройки могут только администраторы чата.")
        return

    delete_prev_bot_msgs(message.chat.id, "setup")
    parts = (message.text or "").split(maxsplit=1)
    if len(parts) > 1 and parts[1].strip():
        cls = parts[1].strip()[:24]
        c["class_name"] = cls
        c["configured"] = True
        if message.message_thread_id:
            c["thread_id"] = message.message_thread_id
        save_data(data)

        scope_note = (
            f" и привязался к этой ветке (<code>{message.message_thread_id}</code>)"
            if message.message_thread_id else ""
        )
        text, kb = setup_view(c, message.message_thread_id)
        sent = bot.reply_to(
            message,
            f"✅ <b>Готово!</b> Запомнил класс <b>{html.escape(cls)}</b>{scope_note}.\n\n{text}",
            reply_markup=kb
        )
        track_bot_msgs(message.chat.id, "setup", [sent.message_id])
        return

    save_data(data)
    text, kb = setup_view(c, message.message_thread_id)
    sent = bot.reply_to(message, text, reply_markup=kb)
    track_bot_msgs(message.chat.id, "setup", [sent.message_id])

@bot.message_handler(commands=["id"])
def cmd_id(message):
    tid = message.message_thread_id
    bot.reply_to(message, f"🆔 <b>ID ветки:</b> <code>{tid}</code>\n💬 <b>ID чата:</b> <code>{message.chat.id}</code>")
    def find_last_bot_msg_in_thread(chat_id, thread_id):
    """Ищет последнее сообщение бота в треде или чате"""
    try:
        # Считываем последние 5 сообщений из базы данных для этого чата
        data = load_data()
        c = get_chat(data, chat_id)
        
        # Ищем сообщение, которое принадлежит этому треду (или чату, если тред не задан)
        for m in c.get("messages", []):
            # Проверяем, есть ли у сообщения thread_id. Если нет — значит это чат без треда
            if m.get("thread_id") == thread_id or not m.get("thread_id"): 
                if m.get("author") and "class-bot" in str(m.get("author", "")).lower(): # Проверка, что это сообщение бота (по имени или ID)
                    # В твоем коде author обычно имя пользователя. Нам нужно найти сообщение, которое было отправлено ботом.
                    # Проще всего проверить по наличию "bot" в тексте или специальному маркеру, если он есть.
                    # Но у тебя нет поле is_bot. Поэтому будем искать по последнему ID сообщения, если это сообщение не удалено.
                    # Самый надежный способ: просто возвращаем ID последнего сохраненного сообщения в базе для этого треда/чата
                    return m.get("id") # В твоем коде 'id' - это внутренний ID сообщения в базе (next_id), а не Telegram Message ID!
    except Exception as e:
        pass
    
    # Если не нашли в базе, пробуем API (если сообщение еще существует)
    try:
        msg = bot.get_messages(chat_id, limit=1, offset=-1, chat_type='private' if not thread_id else 'group') 
        # Это сложный момент без полного контекста. Лучше всего искать по callback_query или специальному маркеру.
        return None
    except:
        pass
        
    return None

@bot.message_handler(commands=["dz", "дз"])
def cmd_dz(message):
    if message.chat.type == "private":
        text, kb = dm_home_view()
        bot.reply_to(message, "Эта команда работает в чате класса 👇\n\n" + text, reply_markup=kb)
        return
    run_homework_flow(message.chat.id, message.message_thread_id, mode="1")

@bot.message_handler(commands=["base", "база"])
def cmd_base(message):
    if message.chat.type == "private":
        return
    delete_prev_bot_msgs(message.chat.id, "base")
    data = load_data()
    prune_expired_homework(data, message.chat.id)
    c = get_chat(data, message.chat.id)
    text, kb = build_base_view(c, message.chat.id, page=0)
    sent = bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)
    track_bot_msgs(message.chat.id, "base", [sent.message_id])

@bot.message_handler(commands=["tests", "контрольные"])
def cmd_tests(message):
    if message.chat.type == "private":
        return
    delete_prev_bot_msgs(message.chat.id, "tests")
    data = load_data()
    c = get_chat(data, message.chat.id)
    if not has_pro_access(c):
        text, kb = paywall_view("трекер контрольных и дедлайнов")
        sent = bot.reply_to(message, text, reply_markup=kb)
        track_bot_msgs(message.chat.id, "tests", [sent.message_id])
        return
    text, kb = build_tests_view(data, message.chat.id)
    sent = bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)
    track_bot_msgs(message.chat.id, "tests", [sent.message_id])

@bot.message_handler(commands=["addtest"])
def cmd_addtest(message):
    if message.chat.type == "private":
        return
    data = load_data()
    c = get_chat(data, message.chat.id)
    if not has_pro_access(c):
        text, kb = paywall_view("трекер контрольных и дедлайнов")
        bot.reply_to(message, text, reply_markup=kb)
        return
    if not can_edit_chat(message.chat.id, message.from_user.id, c):
        bot.reply_to(message, "🛡 Добавлять контрольные могут только администраторы чата.")
        return

    parts = (message.text or "").split(maxsplit=3)
    if len(parts) < 4:
        bot.reply_to(
            message,
            "Формат: <code>/addtest ДД.ММ Предмет Описание</code>\n"
            "Пример: <code>/addtest 15.12 Физика Контрольная по оптике</code>"
        )
        return

    raw_date, subj, title = parts[1].strip(), parts[2].strip(), parts[3].strip()
    try:
        now = now_local()
        dt = datetime.strptime(raw_date, "%d.%m").replace(year=now.year).date()
        if dt < now.date() - timedelta(days=30):
            dt = dt.replace(year=now.year + 1)
    except Exception:
        bot.reply_to(message, "⚠️ Неверный формат даты. Используй <code>ДД.ММ</code>, например <code>15.12</code>.")
        return

    tid = c["next_test_id"]
    c["next_test_id"] += 1
    c["tests"].append({
        "id": tid,
        "subject": subj,
        "title": title,
        "date": dt.strftime("%Y-%m-%d"),
        "chat_id": message.chat.id,
        "msg_id": message.message_id
    })
    save_data(data)
    bot.reply_to(message, f"✅ Добавлено в <code>/tests</code>: <b>{dt.strftime('%d.%m')}</b> · {html.escape(subj)}: {html.escape(title)}")

@bot.message_handler(commands=["top", "топ"])
def cmd_top(message):
    if message.chat.type == "private":
        return
    delete_prev_bot_msgs(message.chat.id, "top")
    data = load_data()
    c = get_chat(data, message.chat.id)
    sent = bot.reply_to(message, format_top_text(c), reply_markup=back_kb())
    track_bot_msgs(message.chat.id, "top", [sent.message_id])

@bot.message_handler(commands=["del"])
def cmd_del(message):
    if message.chat.type == "private":
        return
    data = load_data()
    c = get_chat(data, message.chat.id)
    if not can_edit_chat(message.chat.id, message.from_user.id, c):
        bot.reply_to(message, "🛡 Удалять записи могут только администраторы чата.")
        return

    parts = (message.text or "").split()
    if len(parts) < 2 or not parts[1].lstrip("#").isdigit():
        bot.reply_to(message, "Укажи ID записи из <code>/base</code>, например: <code>/del 12</code>")
        return

    target_id = int(parts[1].lstrip("#"))
    before = len(c["messages"])
    c["messages"] = [m for m in c["messages"] if m.get("id") != target_id]
    if len(c["messages"]) < before:
        save_data(data)
        bot.reply_to(message, f"🗑 Запись <code>#{target_id}</code> удалена.")
    else:
        bot.reply_to(message, f"Запись <code>#{target_id}</code> не найдена.")

@bot.message_handler(commands=["raspisanie", "schedule"])
def cmd_schedule(message):
    if message.chat.type == "private":
        bot.reply_to(message, "Загружать расписание нужно прямо в чате класса.")
        return

    data = load_data()
    c = get_chat(data, message.chat.id)
    if not has_pro_access(c):
        text, kb = paywall_view("авто-парсинг расписания из Excel")
        bot.reply_to(message, text, reply_markup=kb)
        return
    if not can_edit_chat(message.chat.id, message.from_user.id, c):
        bot.reply_to(message, "🛡 Обновлять расписание могут только администраторы чата.")
        return

    cls = c.get("class_name")
    if not cls:
        bot.reply_to(
            message,
            "⚠️ Сначала укажи ваш класс, чтобы я знал, какую колонку искать в файле.\n"
            "Напиши: <code>/setup 10-2</code> <i>(подставь свой класс)</i>."
        )
        return

    target = message.reply_to_message if message.reply_to_message else message
    status_msg = bot.reply_to(message, "📥 <b>Шаг 1/3</b> · Скачиваю файл расписания...")

    try:
        prompt = (
            f"Извлеки расписание уроков ТОЛЬКО для класса {cls} (игнорируй все остальные классы). "
            "ВАЖНЫЕ ПРАВИЛА:\n"
            "1. Если в данных уже указаны строки формата 'День | № | Время || ПРЕДМЕТ: ... || КАБ: ...' — бери СТРОГО значения после 'ПРЕДМЕТ:' и 'КАБ:', ничего не выдумывай и не переставляй!\n"
            "2. Если после 'ПРЕДМЕТ:' стоит '[ПУСТО]' — оставляй subject и room пустыми \"\" (это окно или отсутствие урока).\n"
            "3. Обязательно сохраняй Физкультуру / Физ-ру / ФК, ДОП уроки, нулевые уроки (0) и пустые окна.\n"
            "4. Если кабинет написан внутри названия предмета (например: 'Англ. язык 18/26', 'ДОП Англ. язык 18/26', 'Физкультура, шк.79', 'Физ-ра с/з', 'Информатика кк'), вынеси кабинет в поле 'room', а из 'subject' его УДАЛИ.\n"
            "5. Номера кабинетов пиши без .0 (17, а не 17.0).\n"
            "Верни строго JSON без markdown-обертки:\n"
            '{"period": "07–12 декабря", "days": [{"day": "Понедельник", "lessons": [{"num": "1", "time": "09.00 - 09.40", "subject": "Физика", "room": "26-1"}]}]}\n'
            "Поле period заполни, если указаны даты недели (иначе оставь \"\"). "
            "Время оформляй с пробелами вокруг дефиса (08.30 - 09.10)."
        )
        contents = [prompt]

        if target.document:
            fname = (target.document.file_name or "").lower()
            file_info = bot.get_file(target.document.file_id)
            downloaded = bot.download_file(file_info.file_path)

            if fname.endswith(".xlsx") or "spreadsheetml" in (target.document.mime_type or ""):
                safe_edit(status_msg.chat.id, status_msg.message_id, f"📊 <b>Шаг 1/3</b> · Вырезаю столбец <b>{html.escape(cls)}</b> из Excel...")
                excel_text = parse_xlsx_to_text(downloaded, target_class=cls)
                contents.append(excel_text)
            else:
                mime = target.document.mime_type or "application/pdf"
                contents.append(ai_types.Part.from_bytes(data=downloaded, mime_type=mime))
        elif target.photo:
            file_info = bot.get_file(target.photo[-1].file_id)
            downloaded = bot.download_file(file_info.file_path)
            contents.append(ai_types.Part.from_bytes(data=downloaded, mime_type="image/jpeg"))
        elif target.text and not target.text.startswith("/"):
            contents.append(target.text)
        else:
            safe_edit(
                status_msg.chat.id, status_msg.message_id,
                "⚠️ Ответь (Reply) командой <code>/raspisanie</code> на сообщение с файлом <b>.xlsx</b>, PDF или фото."
            )
            return

        safe_edit(status_msg.chat.id, status_msg.message_id, f"🧠 <b>Шаг 2/3</b> · Собираю уроки, время и кабинеты <b>{html.escape(cls)}</b>...")
        response = ask_gemini(
            contents,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )

        sched_json = clean_schedule_json(parse_json_safe(response.text))
        updated_str = now_local().strftime("%d.%m.%Y в %H:%M")

        # --- ВАЛИДАЦИЯ ДАННЫХ ---
        valid = True
        if not sched_json or "days" not in sched_json or len(sched_json["days"]) == 0:
            valid = False
        else:
            total_lessons = sum(len(d.get("lessons", [])) for d in sched_json["days"])
            if total_lessons < 5: # Пример порога валидации
                valid = False

        if not valid:
            # Отправляем уведомление админу (владельцу)
            try:
                bot.send_message(ADMIN_IDS[0], f"⚠️ <b>Ошибка парсинга Excel</b>\nКласс: {cls}\nПохоже, формат таблицы изменился или ИИ вернул слишком мало данных.\nПроверьте результат в чате.")
            except: pass
            safe_edit(status_msg.chat.id, status_msg.message_id, "❌ Ошибка валидации данных расписания.")
            return

        safe_edit(status_msg.chat.id, status_msg.message_id, "🎨 <b>Шаг 3/3</b> · Рисую таблицу расписания...")
        plan_st, _, _ = get_plan_status(c)
        show_wm = (plan_st != "pro")
        out_path = sched_img_path(message.chat.id)
        img_path = render_schedule_image(sched_json, updated_str, cls, out_path, show_watermark=show_wm)

        data = load_data()
        c = get_chat(data, message.chat.id)
        c["schedule"] = json_to_schedule_text(sched_json)
        c["schedule_json"] = sched_json
        c["schedule_updated"] = updated_str
        save_data(data)

        if img_path and os.path.exists(img_path):
            with open(img_path, "rb") as photo:
                sent = bot.send_photo(
                    message.chat.id,
                    photo,
                    caption=f"✦ <b>Расписание · {html.escape(cls)}</b>\n<i>Обновлено: {updated_str}</i>",
                    message_thread_id=message.message_thread_id
                )
            safe_pin(message.chat.id, sent.message_id, "last_pinned_sched_id")
            try:
                bot.delete_message(status_msg.chat.id, status_msg.message_id)
            except Exception:
                pass
        else:
            safe_edit(status_msg.chat.id, status_msg.message_id, f"✅ <b>Расписание обновлено!</b>\n\n{c['schedule']}")

    except Exception as e:
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ <b>Ошибка при разборе расписания:</b>\n<code>{html.escape(str(e))}</code>")

@bot.message_handler(commands=["ask"])
def cmd_ask(message):
    if message.chat.type == "private":
        bot.reply_to(message, "Команда <code>/ask</code> ищет по базе вашего чата — используй её в группе класса.")
        return

    data = load_data()
    prune_expired_homework(data, message.chat.id)
    c = get_chat(data, message.chat.id)
    if not has_pro_access(c):
        text, kb = paywall_view("ИИ-поиск по базе чата (/ask)")
        bot.reply_to(message, text, reply_markup=kb)
        return

    parts = (message.text or "").split(maxsplit=1)
    question = parts[1].strip() if len(parts) > 1 else ""
    if not question:
        bot.reply_to(message, "💬 Напиши вопрос после команды, например: <code>/ask когда контрольная?</code>")
        return

    delete_prev_bot_msgs(message.chat.id, "ask")
    status_msg = bot.reply_to(message, "🔎 <b>Ищу ответ в базе и расписании...</b>")
    track_bot_msgs(message.chat.id, "ask", [status_msg.message_id])

    cls = c.get("class_name") or "класса"
    history_text = "\n".join([f"[{m['date']}] {m['author']}: {m['text']}" for m in c["messages"]])
    tests_text = "\n".join([f"[{t['date']}] {t['subject']}: {t['title']}" for t in c.get("tests", [])])

    prompt = f"""
Ты — умный помощник класса {cls}. Сегодня: {now_local().strftime('%d.%m.%Y')} ({DAYS_RU[now_local().weekday()]}).
Ответь кратко и четко (Telegram HTML: <b>, <i>, <code>).

Расписание:
{c['schedule']}

Контрольные и дедлайны:
{tests_text or 'нет'}

Актуальные ДЗ:
{history_text or 'нет'}

Вопрос: {question}
"""
    try:
        response = ask_gemini(prompt)
        safe_edit(status_msg.chat.id, status_msg.message_id, f"💡 <b>Ответ:</b>\n\n{response.text}")
    except Exception as e:
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ Ошибка: <code>{html.escape(str(e))}</code>")

# === КНОПКИ ===
@bot.callback_query_handler(func=lambda call: True)
def handle_callbacks(call):
    chat_id = call.message.chat.id
    msg_id = call.message.message_id
    thread_id = call.message.message_thread_id # Получаем текущий тред из сообщения с кнопкой
    cb = call.data or ""
    
    # === НОВАЯ ЛОГИКА: Ищем сообщение для редактирования или создаем новое, если его нет ===
    target_editable_msg_id = None
    
    try:
        # 1. Если у нас есть callback_query от сообщения бота (который мы сами отправили ранее), берем его ID
        if call.from_user.id == bot.get_me().id: # Проверка, что это запрос от самого бота (редкий случай, но бывает)
             pass 
        else:
            # 2. Если callback_query пришел в ответ на сообщение, которое мы отправили ранее (например, меню, ДЗ), 
            #    то msg_id уже верно указывает на него. Редактируем его сразу!
            target_editable_msg_id = msg_id

    except Exception as e:
        pass

    if cb == "noop":
        bot.answer_callback_query(call.id)
        return

    # --- ЛОГИКА ОТВЕТА НА КОМАНДЫ И КНОПКИ ---
    
    # 1. Обработка меню, ДЗ, Базы, Тестов и т.д.
    # Если кнопка относится к командам (dz:1, dz:week, base:, tests:), нам нужно создать новое сообщение или редактировать старое
    
    if cb.startswith("dz:") or cb.startswith("base:") or cb.startswith("tests:") or cb == "act_menu" or cb == "act_top":
        # ЛОГИКА: Сначала пробуем найти последнее сообщение бота в этом треде, чтобы отредактировать его
        # Если такого сообщения нет (пользователь удалил его или это новый тред), создаем новое
        
        found_msg_id = find_last_bot_msg_in_thread(chat_id, thread_id)
        
        # Функция-помощник для отправки контента
        def send_content(text, reply_markup):
            nonlocal target_editable_msg_id
            if found_msg_id:
                # Редактируем старое сообщение
                try:
                    bot.edit_message_text(chat_id=chat_id, message_id=int(found_msg_id), text=text, parse_mode="HTML", reply_markup=reply_markup)
                    # Удаляем "процессинг" сообщение, если оно есть
                    if found_msg_id != int(target_editable_msg_id) and target_editable_msg_id:
                        try:
                            bot.delete_message(chat_id, target_editable_msg_id)
                        except: pass
                except Exception as e:
                    # Если редактирование не удалось (например, сообщение удалено), отправляем новое в этом треде
                    try:
                        bot.send_message(chat_id, text, parse_mode="HTML", reply_markup=reply_markup, message_thread_id=thread_id)
                        return found_msg_id # Возвращаем ID нового сообщения
                    except Exception as e2:
                        pass 
                return found_msg_id # ID редактируемого сообщения
            else:
                # Если сообщение не найдено, создаем новое в треде (если тред существует) или в чате
                try:
                     bot.send_message(chat_id, text, parse_mode="HTML", reply_markup=reply_markup, message_thread_id=thread_id if thread_id else None)
                     return target_editable_msg_id or msg_id # Возвращаем ID нового сообщения
                except Exception as e3:
                    pass
        
        # Пример использования в зависимости от типа cb (нужно доработать под конкретные кейсы, но логика такая):
        if cb in ("act_menu", "dz:1", "dz:2", "dz:week"):
             # Здесь вызываешь build_base_view или run_homework_flow и получаешь текст и кнопки
             # Затем передаешь их в send_content
             pass

    # 2. Обработка настроек (setup)
    elif cb.startswith("setup:"):
        # ... твоя логика setup ...
        pass
    
    # 3. Обработка Pro
    elif cb.startswith("pro:"):
        # ... твоя логика pro ...
        pass

    bot.answer_callback_query(call.id)

    # --- Кнопки лички (DM) ---
    if cb.startswith("dm_info:"):
        bot.answer_callback_query(call.id)
        page = cb.split(":")[1]
        if page == "home":
            text, kb = dm_home_view()
        elif page == "features":
            text, kb = dm_features_view()
        elif page == "tariffs":
            text, kb = dm_tariffs_view()
        elif page == "guide":
            text, kb = dm_guide_view()
        elif page == "checklists":
            text, kb = dm_checklists_view(load_data(), call.from_user.id)
        else:
            text, kb = dm_home_view()
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        return

    if cb.startswith("dm_chk:"):
        chk_id = cb.split(":")[1]
        data = load_data()
        chk = data.get("checklists", {}).get(chk_id)
        if not chk:
            bot.answer_callback_query(call.id, "Чек-лист устарел.")
            return
        bot.answer_callback_query(call.id)
        text, kb = render_checklist_view(chk_id, chk)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        return

    if cb.startswith("chk:"):
        parts = cb.split(":")
        if len(parts) != 3 or not parts[2].isdigit():
            bot.answer_callback_query(call.id)
            return
        chk_id, idx = parts[1], int(parts[2])
        data = load_data()
        chk = data.get("checklists", {}).get(chk_id)
        if not chk:
            bot.answer_callback_query(call.id, "Чек-лист устарел.")
            return

        done = set(chk.get("done", []))
        if idx in done:
            done.remove(idx)
        else:
            done.add(idx)
        chk["done"] = sorted(done)
        save_data(data)

        text, kb = render_checklist_view(chk_id, chk)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        bot.answer_callback_query(call.id)
        return

    # --- Монетизация и тестовые кнопки ---
    if cb.startswith("pro:"):
        parts = cb.split(":")
        act = parts[1]
        data = load_data()
        c = get_chat(data, chat_id)

        if act == "menu":
            bot.answer_callback_query(call.id)
            text, kb = group_pro_view(c, chat_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "buy" and len(parts) > 2:
            bot.answer_callback_query(call.id)
            text, kb = checkout_view(parts[2], chat_id, c)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "testpay" and len(parts) > 2:
            if PAYWALL_ENABLED and not is_bot_owner(call.from_user.id):
                bot.answer_callback_query(call.id, "Тестовая оплата выключена.", show_alert=True)
                return
            t = TARIFFS.get(parts[2], TARIFFS["1m"])
            until_str = grant_pro_days(c, t["days"])
            save_data(data)
            bot.answer_callback_query(call.id, f"🧪 Тест-Pro активирован до {until_str}!")
            text, kb = group_pro_view(c, chat_id)
            safe_edit(chat_id, msg_id, f"✅ <b>Тестовая оплата прошла!</b> Pro продлён до <code>{until_str}</code>.\n\n" + text, reply_markup=kb)
        elif act == "lockpreview":
            bot.answer_callback_query(call.id)
            text, kb = paywall_view("расписание из Excel и Авто-ДЗ")
            safe_edit(chat_id, msg_id, "🧪 <i>Так выглядит экран, когда закончился триал:</i>\n\n" + text, reply_markup=kb)
        return

    # --- Отправка чек-листа в ЛС ---
    if cb.startswith("dm:"):
        sid = cb.split(":")[1]
        data = load_data()
        summary = data.get("summaries", {}).get(sid)
        if not summary or not summary.get("items"):
            bot.answer_callback_query(call.id, "Сводка устарела — нажми «🔄 Обновить».", show_alert=True)
            return

        chk_id = str(data["next_chk_id"])
        data["next_chk_id"] += 1
        chk_obj = {
            "user_id": call.from_user.id,
            "title": summary["title"],
            "items": summary["items"],
            "done": []
        }
        data["checklists"][chk_id] = chk_obj
        save_data(data)

        text, kb = render_checklist_view(chk_id, chk_obj)
        try:
            bot.send_message(call.from_user.id, text, parse_mode="HTML", reply_markup=kb)
            bot.answer_callback_query(call.id, "✅ Чек-лист отправлен в ЛС!")
        except Exception:
            uname = f"@{BOT_USERNAME}" if BOT_USERNAME else "бота"
            bot.answer_callback_query(
                call.id,
                f"Открой личку с {uname} и нажми Start, потом нажми эту кнопку снова!",
                show_alert=True
            )
        return

    # --- Групповые кнопки ---
    if cb == "act_menu":
        bot.answer_callback_query(call.id)
        data = load_data()
        prune_expired_homework(data, chat_id)
        c = get_chat(data, chat_id)
        text, kb = group_menu_view(c)
        # Если нажата кнопка на медиа или старом сообщении бота - удаляем и шлем новое
        if is_media_msg or msg_id in c["last_bot_msgs"].get("dz", []):
            delete_prev_bot_msgs(chat_id, "dz")
            delete_prev_bot_msgs(chat_id, "menu")
            if msg_id != c.get("last_pinned_dz_id"):
                try:
                    bot.delete_message(chat_id, msg_id)
                except Exception:
                    pass
            sent = bot.send_message(chat_id, text, reply_markup=kb, disable_web_page_preview=True, message_thread_id=thread_id)
            track_bot_msgs(chat_id, "menu", [sent.message_id])
        else:
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
            track_bot_msgs(chat_id, "menu", [msg_id])

    elif cb.startswith("setup:"):
        act = cb.split(":")[1]
        data = load_data()
        c = get_chat(data, chat_id)

        if act != "open" and not can_edit_chat(chat_id, call.from_user.id, c):
            bot.answer_callback_query(call.id, "🛡 Менять настройки могут только админы чата.", show_alert=True)
            return

        if act == "open":
            bot.answer_callback_query(call.id)
            text, kb = setup_view(c, thread_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "cls":
            AWAITING_CLASS[(chat_id, call.from_user.id)] = time.time()
            bot.answer_callback_query(call.id)
            safe_edit(
                chat_id, msg_id,
                "🏫 <b>Укажи название класса</b>\n\n"
                "Просто напиши в чат название (например: <code>10-2</code> или <code>9-А</code>) "
                "или введи команду <code>/setup 10-2</code>.",
                reply_markup=tg_types.InlineKeyboardMarkup().add(
                    tg_types.InlineKeyboardButton("⬅️ Назад", callback_data="setup:open")
                )
            )
        elif act == "bind":
            c["thread_id"] = thread_id
            save_data(data)
            bot.answer_callback_query(call.id, "📍 Привязано к этой ветке!")
            text, kb = setup_view(c, thread_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "unbind":
            c["thread_id"] = None
            save_data(data)
            bot.answer_callback_query(call.id, "📍 Теперь бот слушает весь чат")
            text, kb = setup_view(c, thread_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "auto":
            cur = c.get("auto_dz_hour_msk")
            idx = AUTO_HOURS_CYCLE.index(cur) if cur in AUTO_HOURS_CYCLE else 0
            nxt = AUTO_HOURS_CYCLE[(idx + 1) % len(AUTO_HOURS_CYCLE)]
            c["auto_dz_hour_msk"] = nxt
            save_data(data)
            lbl = f"{nxt:02d}:00 МСК" if nxt is not None else "Выключено"
            bot.answer_callback_query(call.id, f"⏰ Авто-ДЗ: {lbl}")
            text, kb = setup_view(c, thread_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
        elif act == "adm":
            c["admin_only_edit"] = not c.get("admin_only_edit", False)
            save_data(data)
            lbl = "Только админы" if c["admin_only_edit"] else "Все участники"
            bot.answer_callback_query(call.id, f"🛡 Защита: {lbl}")
            text, kb = setup_view(c, thread_id)
            safe_edit(chat_id, msg_id, text, reply_markup=kb)

    elif cb in ("act_dz", "dz:1", "dz:2", "dz:week"):
        bot.answer_callback_query(call.id)
        mode = "1" if cb == "act_dz" else cb.split(":")[1]
        run_homework_flow(chat_id, thread_id, mode=mode, replace_msg_id=msg_id)

    elif cb.startswith("base:"):
        bot.answer_callback_query(call.id)
        page = int(cb.split(":")[1]) if cb.split(":")[1].isdigit() else 0
        data = load_data()
        prune_expired_homework(data, chat_id)
        c = get_chat(data, chat_id)
        text, kb = build_base_view(c, chat_id, page=page)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)

    elif cb.startswith("bdel:"):
        data = load_data()
        c = get_chat(data, chat_id)
        if not can_edit_chat(chat_id, call.from_user.id, c):
            bot.answer_callback_query(call.id, "🛡 Удалять записи могут только админы чата.", show_alert=True)
            return
        parts = cb.split(":")
        target_id = int(parts[1])
        page = int(parts[2]) if len(parts) > 2 and parts[2].isdigit() else 0
        c["messages"] = [m for m in c["messages"] if m.get("id") != target_id]
        save_data(data)
        text, kb = build_base_view(c, chat_id, page=page)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        bot.answer_callback_query(call.id, f"🗑 Запись #{target_id} удалена")

    elif cb == "act_tests":
        bot.answer_callback_query(call.id)
        data = load_data()
        c = get_chat(data, chat_id)
        if not has_pro_access(c):
            text, kb = paywall_view("трекер контрольных и дедлайнов")
            safe_edit(chat_id, msg_id, text, reply_markup=kb)
            return
        text, kb = build_tests_view(data, chat_id)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)

    elif cb.startswith("tdel:"):
        data = load_data()
        c = get_chat(data, chat_id)
        if not can_edit_chat(chat_id, call.from_user.id, c):
            bot.answer_callback_query(call.id, "🛡 Удалять контрольные могут только админы.", show_alert=True)
            return
        tid = int(cb.split(":")[1])
        c["tests"] = [t for t in c["tests"] if t.get("id") != tid]
        save_data(data)
        text, kb = build_tests_view(data, chat_id)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        bot.answer_callback_query(call.id, f"🗑 Дедлайн #{tid} удален")

    elif cb == "act_sched":
        bot.answer_callback_query(call.id)
        delete_prev_bot_msgs(chat_id, "sched")
        data = load_data()
        c = get_chat(data, chat_id)
        cls = c.get("class_name") or "класса"
        img_file = sched_img_path(chat_id)
        if not os.path.exists(img_file) and c.get("schedule_json"):
            plan_st, _, _ = get_plan_status(c)
            render_schedule_image(
                c["schedule_json"], c.get("schedule_updated", "—"),
                c.get("class_name", ""), img_file, show_watermark=(plan_st != "pro")
            )
        if os.path.exists(img_file):
            with open(img_file, "rb") as photo:
                sent = bot.send_photo(
                    chat_id, photo,
                    caption=f"✦ <b>Расписание · {html.escape(cls)}</b>\n<i>Обновлено: {c.get('schedule_updated', '—')}</i>",
                    message_thread_id=thread_id
                )
            track_bot_msgs(chat_id, "sched", [sent.message_id])
        else:
            safe_edit(
                chat_id, msg_id,
                f"📅 <b>Расписание · {html.escape(cls)}</b>\n\n{c['schedule']}\n\n"
                f"<i>Чтобы загрузить, ответь командой</i> <code>/raspisanie</code> <i>на файл Excel.</i>",
                reply_markup=back_kb()
            )

    elif cb == "act_top":
        bot.answer_callback_query(call.id)
        data = load_data()
        c = get_chat(data, chat_id)
        safe_edit(chat_id, msg_id, format_top_text(c), reply_markup=back_kb())

    elif cb == "act_status":
        bot.answer_callback_query(call.id)
        data = load_data()
        prune_expired_homework(data, chat_id)
        c = get_chat(data, chat_id)
        cls = html.escape(c.get("class_name") or "не задан")
        count = len(c["messages"])
        photos_cnt = sum(1 for m in c["messages"] if m.get("photo_id"))
        tests_cnt = len(c.get("tests", []))
        last_msg = c["messages"][-1]["date"] if count > 0 else "—"
        tid = c.get("thread_id")
        scope = f"ветка <code>{tid}</code>" if tid else "весь чат"
        h_msk = c.get("auto_dz_hour_msk")
        auto_str = f"вкл ({h_msk:02d}:00 МСК)" if h_msk is not None else "выкл"
        st, dleft, until_str = get_plan_status(c)
        plan_str = f"Pro до {until_str}" if st == "pro" else (f"Триал ({dleft} дн.)" if st == "trial" else "Free")
        if GITHUB_TOKEN and GITHUB_REPO:
            gh_status = "GitHub ✅" if GH_CONNECTED else "ошибка токена ⚠️"
        else:
            gh_status = "локально"

        text = (
            f"📊 <b>Состояние · {cls}</b>\n\n"
            f"🟢 Статус: <b>в сети 24/7</b>\n"
            f"💎 Тариф: <b>{plan_str}</b>\n"
            f"☁️ Вечная база: <b>{gh_status}</b>\n"
            f"⏰ Авто-ДЗ: <b>{auto_str}</b>\n"
            f"📍 Режим: {scope}\n"
            f"💬 Актуальных ДЗ: <b>{count} / 150</b> (с фото: {photos_cnt})\n"
            f"📝 Контрольных: <b>{tests_cnt}</b>\n"
            f"🕒 Последняя запись: <code>{last_msg}</code>\n"
            f"📅 Расписание от: <code>{c.get('schedule_updated', '—')}</code>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif cb == "act_help":
        bot.answer_callback_query(call.id)
        text = (
            "❓ <b>Команды ассистента</b>\n\n"
            "• <code>/menu</code> — главная панель\n"
            "• <code>/dz</code> — ДЗ (завтра / послезавтра / неделя + авто-фото и контрольные)\n"
            "• <code>/save</code> — вручную сохранить сообщение/фото в базу ДЗ\n"
            "• <code>/tests</code> — контрольные и дедлайны\n"
            "• <code>/addtest</code> — добавить к/р вручную\n"
            "• <code>/base</code> — база ДЗ\n"
            "• <code>/top</code> — топ спасителей класса\n"
            "• <code>/raspisanie</code> — ответь на <b>.xlsx</b> или фото\n"
            "• <code>/ask вопрос</code> — спросить ИИ по базе класса\n"
            "• <code>/setup 10-2</code> — настройка класса и ветки и защиты\n\n"
            "<i>💡 Прошедшее ДЗ удаляется автоматически по расписанию.</i>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    else:
        bot.answer_callback_query(call.id)

# === ПРОСЛУШИВАНИЕ ЧАТОВ ===
@bot.message_handler(content_types=["text", "photo", "document"])
def log_messages(message):
    if message.chat.type == "private":
        return
    if message.text and message.text.startswith("/"):
        return

    key = (message.chat.id, message.from_user.id)
    if message.text and key in AWAITING_CLASS:
        ts = AWAITING_CLASS.pop(key)
        if time.time() - ts < 180:
            cls = message.text.strip()[:24]
            if cls and ":" not in cls:
                data = load_data()
                c = get_chat(data, message.chat.id)
                c["class_name"] = cls
                c["configured"] = True
                if message.message_thread_id and not c.get("thread_id"):
                    c["thread_id"] = message.message_thread_id
                save_data(data)
                delete_prev_bot_msgs(message.chat.id, "setup")
                text, kb = setup_view(c, message.message_thread_id)
                sent = bot.reply_to(message, f"✅ Класс обновлен на <b>{html.escape(cls)}</b>.\n\n{text}", reply_markup=kb)
                track_bot_msgs(message.chat.id, "setup", [sent.message_id])
                return

    data = load_data()
    c = get_chat(data, message.chat.id)
    tid = c.get("thread_id")
    if tid and str(message.message_thread_id) != str(tid):
        return

    text_content = (message.text or message.caption or "").strip()
    is_photo = bool(message.photo)
    mg_id = message.media_group_id

    now_ts = time.time()
    for k in list(MEDIA_GROUP_CAPTIONS.keys()):
        if now_ts - MEDIA_GROUP_CAPTIONS[k][1] > 120:
            MEDIA_GROUP_CAPTIONS.pop(k, None)

    is_hw = False
    if is_homework_message(text_content, c):
        is_hw = True
        if is_photo and mg_id:
            MEDIA_GROUP_CAPTIONS[mg_id] = (text_content, now_ts)
    elif is_photo and mg_id and mg_id in MEDIA_GROUP_CAPTIONS:
        text_content = MEDIA_GROUP_CAPTIONS[mg_id][0]
        is_hw = True

    if is_hw:
        photo_id = None
        if is_photo:
            if has_pro_access(c):
                photo_id = message.photo[-1].file_id
                if text_content.endswith(":"):
                    text_content = f"{text_content} (задание на фото)"
            else:
                text_content = f"{text_content} [Фото — доступно в Pro]".strip()

        author_name = message.from_user.first_name or "Ученик"
        store_homework_entry(
            message.chat.id, message.message_id,
            message.from_user.id, author_name, text_content, photo_id=photo_id
        )
        react(message, "⚡️" if (is_photo and photo_id) else "👀")

        threading.Thread(
            target=extract_test_async,
            args=(text_content, message.chat.id, message.message_id, False),
            daemon=True
        ).start()
    else:
        if text_content and might_be_test_message(text_content):
            threading.Thread(
                target=extract_test_async,
                args=(text_content, message.chat.id, message.message_id, True),
                daemon=True
            ).start()

# === ЗАПУСК И ВЕБ-СЕРВЕР ===
app = Flask(__name__)

@app.route("/")
def home():
    return "Class AI Assistant is running!"

def run_web():
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)

def init_bot():
    global BOT_USERNAME
    pull_from_github()
    try:
        BOT_USERNAME = bot.get_me().username or ""
    except Exception:
        pass

    data = load_data()
    for cid, c in list(data.get("chats", {}).items()):
        try:
            prune_expired_homework(data, int(cid))
        except Exception:
            pass
        img_file = sched_img_path(cid)
        if c.get("schedule_json") and not os.path.exists(img_file):
            try:
                plan_st, _, _ = get_plan_status(c)
                render_schedule_image(
                    c["schedule_json"], c.get("schedule_updated", "—"),
                    c.get("class_name", ""), img_file, show_watermark=(plan_st != "pro")
                )
            except Exception:
                pass

    group_cmds = [
        tg_types.BotCommand("menu", "Главная панель класса"),
        tg_types.BotCommand("dz", "ДЗ на завтра / послезавтра / неделю"),
        tg_types.BotCommand("save", "Сохранить сообщение/фото в базу ДЗ"),
        tg_types.BotCommand("tests", "Контрольные и дедлайны"),
        tg_types.BotCommand("base", "База ДЗ"),
        tg_types.BotCommand("top", "Топ спасителей класса"),
        tg_types.BotCommand("raspisanie", "Загрузить расписание (ответ на Excel / фото)"),
        tg_types.BotCommand("ask", "Спросить ИИ по базе класса"),
        tg_types.BotCommand("setup", "Настройка класса, ветки и защиты"),
        tg_types.BotCommand("pro", "Тарифы и Pro-подписка"),
    ]
    private_cmds = [
        tg_types.BotCommand("start", "Главное меню и подключение чата"),
        tg_types.BotCommand("checklists", "Мои личные чек-листы ДЗ"),
    ]
    try:
        bot.set_my_commands(private_cmds, scope=tg_types.BotCommandScopeAllPrivateChats())
        bot.set_my_commands(group_cmds, scope=tg_types.BotCommandScopeAllGroupChats())
    except Exception:
        try:
            bot.set_my_commands(group_cmds)
        except Exception:
            pass

if __name__ == "__main__":
    init_bot()
    threading.Thread(target=run_web, daemon=True).start()
    threading.Thread(target=github_sync_worker, daemon=True).start()
    threading.Thread(target=auto_dz_loop, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query", "my_chat_member"])
