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
        if GH
