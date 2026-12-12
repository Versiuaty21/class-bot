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
    "физик", "физкульт", "физр", "физ-р", "хим", "биолог",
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

# Группы предметов для точной привязки ДЗ к урокам в расписании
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
            keys = sorted(data.get("checklists", {}).keys(), key=lambda x: int(x) if x.isdigit() else 0)[-100:]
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
            exp_dts.append(datetime(cand.year, cand.month, c
