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
    "контрольн", "к/р", " кр", "самост", "с/р", " ср",
    "зачет", "зачёт", "тест", "проверочн", "сочинен",
    "изложен", "диктант", "проект", "дедлайн", "сдать",
    "экзамен", "лабораторн", "доклад", "презентац"
)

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
        "last_menu_msg_id": None,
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
                    "last_auto_dz", "last_menu_msg_id", "last_pinned_dz_id", "last_pinned_sched_id"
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
    for m in c["messages"]:
        if "id" not in m:
            m["id"] = c["next_id"]
            c["next_id"] += 1
    return c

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
            bot.unpin_chat_message(chat_id, old_id
