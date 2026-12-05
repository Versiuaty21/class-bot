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
TARGET_THREAD_ID = os.environ.get("THREAD_ID")
ENV_CHAT_ID = os.environ.get("CHAT_ID")
GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN", "").strip()
GITHUB_REPO = os.environ.get("GITHUB_REPO", "").strip()  # например: Versiuaty21/class-bot-data
GITHUB_FILE = "data.json"

TZ = timezone(timedelta(hours=int(os.environ.get("TZ_OFFSET", 4))))
TZ_MSK = timezone(timedelta(hours=3))

bot = telebot.TeleBot(TG_TOKEN, parse_mode="HTML")
client = genai.Client(api_key=GEMINI_KEY)
MODEL = "gemini-3.5-flash-lite"
DATA_FILE = "data.json"
SCHED_IMG = "schedule.png"

DATA_LOCK = threading.RLock()
MEDIA_GROUP_CAPTIONS = {}
BOT_USERNAME = ""

GH_SYNC_EVENT = threading.Event()
GH_SHA = None
GH_CONNECTED = False

DAYS_RU = [
    "Понедельник", "Вторник", "Среда",
    "Четверг", "Пятница", "Суббота", "Воскресенье"
]

TEST_KEYWORDS = (
    "контрольн", "к/р", " кр", "самост", "с/р", " ср",
    "зачет", "зачёт", "тест", "проверочн", "сочинен",
    "изложен", "диктант", "проект", "дедлайн", "сдать",
    "экзамен", "лабораторн", "доклад", "презентац"
)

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
            print("GitHub DB file not found yet, will create on first save.")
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

# === БАЗА ДАННЫХ ===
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

        data.setdefault("schedule", "Расписание пока не загружено.")
        data.setdefault("schedule_json", None)
        data.setdefault("schedule_updated", "—")
        data.setdefault("messages", [])
        data.setdefault("stats", {})
        data.setdefault("tests", [])
        data.setdefault("summaries", {})
        data.setdefault("checklists", {})
        data.setdefault("next_id", 1)
        data.setdefault("next_test_id", 1)
        data.setdefault("next_sum_id", 1)
        data.setdefault("next_chk_id", 1)
        data.setdefault("chat_id", int(ENV_CHAT_ID) if ENV_CHAT_ID and ENV_CHAT_ID.lstrip("-").isdigit() else None)
        data.setdefault("last_auto_dz", "")
        data.setdefault("last_menu_msg_id", None)
        data.setdefault("last_pinned_dz_id", None)
        data.setdefault("last_pinned_sched_id", None)

        for m in data["messages"]:
            if "id" not in m:
                m["id"] = data["next_id"]
                data["next_id"] += 1

        return data

def save_data(data):
    with DATA_LOCK:
        data["messages"] = data["messages"][-150:]
        # Ограничиваем размер кэшей сводок и чек-листов
        if len(data.get("summaries", {})) > 25:
            keys = sorted(data["summaries"].keys(), key=lambda x: int(x) if x.isdigit() else 0)[-25:]
            data["summaries"] = {k: data["summaries"][k] for k in keys}
        if len(data.get("checklists", {})) > 50:
            keys = sorted(data["checklists"].keys(), key=lambda x: int(x) if x.isdigit() else 0)[-50:]
            data["checklists"] = {k: data["checklists"][k] for k in keys}

        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    if GITHUB_TOKEN and GITHUB_REPO:
        GH_SYNC_EVENT.set()

def remember_chat(message):
    if message.chat.type not in ("group", "supergroup"):
        return
    if TARGET_THREAD_ID and str(message.message_thread_id) != str(TARGET_THREAD_ID):
        return
    data = load_data()
    if data.get("chat_id") != message.chat.id:
        data["chat_id"] = message.chat.id
        save_data(data)

def make_msg_link(chat_id, msg_id):
    if not chat_id or not msg_id:
        return None
    cid = str(chat_id)
    if cid.startswith("-100"):
        return f"https://t.me/c/{cid[4:]}/{msg_id}"
    return None

def safe_pin(chat_id, msg_id, prev_key):
    data = load_data()
    old_id = data.get(prev_key)
    if old_id and old_id != msg_id:
        try:
            bot.unpin_chat_message(chat_id, old_id)
        except Exception:
            pass
    try:
        bot.pin_chat_message(chat_id, msg_id, disable_notification=True)
        data = load_data()
        data[prev_key] = msg_id
        save_data(data)
    except Exception:
        pass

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
            bold = reg

    return reg, bold

def load_font(path, size):
    try:
        return ImageFont.truetype(path, size) if path else ImageFont.load_default()
    except Exception:
        return ImageFont.load_default()

# === СМАЙЛЫ И ЦВЕТА ПРЕДМЕТОВ ===
def get_subject_emoji(subject):
    s = (subject or "").lower()
    if "русск" in s:
        return "✍️"
    if "литерат" in s:
        return "📖"
    if any(k in s for k in ("алгебр", "геометр", "вис", "вероятн", "математ")):
        return "📐"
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
    if any(k in s for k in ("физ", "фк", "спорт")):
        return "🏃"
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
    s = (subject or "").lower().strip()
    if not s or s in ("-", "—"):
        return "#FFFFFF"
    if any(k in s for k in ("алгебр", "геометр", "вис", "вероятн", "математ")):
        return "#F49AC1"
    if "физик" in s:
        return "#DFA33E"
    if any(k in s for k in ("физ", "фк", "спорт")):
        return "#B8E6C1"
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
    r"^(.*?)\s+\(?(?:каб\.?\s*)?(\d{1,3}(?:[-/]\d{1,3})*(?:\s*[,/]\s*\d{1,3}(?:[-/]\d{1,3})*)*|с/з|спорт\.?\s*зал|зал|кк)\.?\)?$",
    flags=re.IGNORECASE
)

def clean_schedule_json(schedule_json):
    for d in schedule_json.get("days", []):
        for les in d.get("lessons", []):
            subj = str(les.get("subject") or "").strip()
            room = str(les.get("room") or "").strip()
            if subj in ("-", "—", "None", "null"):
                subj = ""
            if room in ("-", "—", "None", "null"):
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

            les["subject"] = subj
            les["room"] = room
    return schedule_json

# === ГЕНЕРАЦИЯ РАСПИСАНИЯ (ВЕРТИКАЛЬНЫЙ ЦВЕТНОЙ СТИЛЬ) ===
def render_schedule_image(schedule_json, updated_str):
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

    day_heights = [max(1, len(d.get("lessons", []))) * row_h for d in days]
    height = header_h + sum(day_heights) + gap_y * max(0, len(days) - 1) + 28
    img = Image.new("RGB", (width, height), BG)
    draw = ImageDraw.Draw(img)

    title_txt = "Расписание уроков • 10-2"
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
                    sb = cd.textbbox((0, 0), subj, font=s_font)
                    while (sb[2] - sb[0]) > (subj_w - 22) and s_size > 13:
                        s_size -= 1
                        s_font = load_font(reg_path, s_size)
                        sb = cd.textbbox((0, 0), subj, font=s_font)
                    cd.text(
                        (x_subj + 12, ry + (row_h - (sb[3] - sb[1])) // 2 - sb[1]),
                        subj, font=s_font, fill=TEXT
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

    img.save(SCHED_IMG, format="PNG")
    return SCHED_IMG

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

# === ЧТЕНИЕ EXCEL С РАСКРЫТИЕМ ОБЪЕДИНЕННЫХ ЯЧЕЕК ===
def parse_xlsx_to_text(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    out = []
    for name in wb.sheetnames:
        ws = wb[name]
        max_r = ws.max_row or 0
        max_c = ws.max_column or 0
        if max_r == 0 or max_c == 0:
            continue

        grid = [
            [ws.cell(r, c).value for c in range(1, max_c + 1)]
            for r in range(1, max_r + 1)
        ]

        for m_range in ws.merged_cells.ranges:
            val = ws.cell(m_range.min_row, m_range.min_col).value
            if val is None:
                continue
            col_span = m_range.max_col - m_range.min_col + 1
            if col_span > 6 and m_range.min_row == m_range.max_row:
                continue
            for r in range(m_range.min_row, m_range.max_row + 1):
                for c in range(m_range.min_col, m_range.max_col + 1):
                    grid[r - 1][c - 1] = val

        out.append(f"=== ЛИСТ: {name} ===")
        for row in grid:
            vals = [str(c).strip().replace("\n", " ") if c is not None else "" for c in row]
            while vals and not vals[-1]:
                vals.pop()
            if any(vals):
                out.append(" | ".join(vals))
    return "\n".join(out)

# === ИНТЕРФЕЙС ===
def safe_edit(chat_id, msg_id, text, reply_markup=None):
    try:
        bot.edit_message_text(
            text, chat_id, msg_id,
            parse_mode="HTML",
            reply_markup=reply_markup,
            disable_web_page_preview=True
        )
    except Exception:
        try:
            bot.edit_message_text(
                text, chat_id, msg_id,
                parse_mode=None,
                reply_markup=reply_markup,
                disable_web_page_preview=True
            )
        except Exception:
            pass

def react(message, emoji):
    try:
        bot.set_message_reaction(
            message.chat.id, message.message_id,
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

def main_menu_kb():
    kb = tg_types.InlineKeyboardMarkup(row_width=2)
    kb.add(
        tg_types.InlineKeyboardButton("📚 ДЗ на завтра", callback_data="dz:1"),
        tg_types.InlineKeyboardButton("📅 Расписание", callback_data="act_sched")
    )
    kb.add(
        tg_types.InlineKeyboardButton("📝 Контрольные", callback_data="act_tests"),
        tg_types.InlineKeyboardButton("🗂 База ДЗ", callback_data="base:0")
    )
    kb.add(
        tg_types.InlineKeyboardButton("🏆 Топ класса", callback_data="act_top"),
        tg_types.InlineKeyboardButton("📊 Статус", callback_data="act_status")
    )
    kb.add(
        tg_types.InlineKeyboardButton("❓ Команды", callback_data="act_help")
    )
    return kb

def back_kb():
    kb = tg_types.InlineKeyboardMarkup()
    kb.add(tg_types.InlineKeyboardButton("⬅️ В главное меню", callback_data="act_menu"))
    return kb

def menu_text():
    now = now_local()
    return (
        f"⚡ <b>Ассистент класса 10-2</b>\n"
        f"<i>{DAYS_RU[now.weekday()]}, {now.strftime('%d.%m.%Y • %H:%M')}</i>\n\n"
        f"<blockquote>Запоминаю текст и фото с подписью <code>предмет:</code>, "
        f"отслеживаю контрольные и скидываю авто-сводку в 14:00 МСК.</blockquote>\n\n"
        f"Выбери действие ниже 👇"
    )

# === БАЗА ДЗ С КНОПКАМИ УДАЛЕНИЯ И СТРАНИЦАМИ ===
def build_base_view(data, page=0):
    msgs = list(reversed(data.get("messages", [])))
    if not msgs:
        return (
            "🗂 <b>База ДЗ пуста</b>\n\nПишите задания через двоеточие (<code>алгебра: №55</code>) или подписывайте так фото.",
            back_kb()
        )

    per_page = 5
    total_pages = max(1, (len(msgs) + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))
    chunk = msgs[page * per_page : (page + 1) * per_page]

    lines = [f"🗂 <b>База ДЗ</b> (стр. {page + 1}/{total_pages} • всего {len(msgs)}):\n"]
    del_btns = []
    for m in chunk:
        mid = m.get("id", "?")
        dt = m.get("date", "")
        author = html.escape(str(m.get("author", "Ученик")))
        photo_mark = " 📎" if m.get("photo_id") else ""
        link = make_msg_link(m.get("chat_id") or data.get("chat_id"), m.get("msg_id"))
        link_str = f' <a href="{link}">↗</a>' if link else ""
        preview = html.escape(str(m.get("text", "")).replace("\n", " "))
        if len(preview) > 90:
            preview = preview[:89] + "…"
        lines.append(f"<code>#{mid}</code>{photo_mark} <b>{author}</b> <i>({dt})</i>{link_str}\n└ {preview}")
        del_btns.append(tg_types.InlineKeyboardButton(f"🗑 #{mid}", callback_data=f"bdel:{mid}:{page}"))

    kb = tg_types.InlineKeyboardMarkup(row_width=5)
    if del_btns:
        kb.add(*del_btns)

    if total_pages > 1:
        nav = []
        if page > 0:
            nav.append(tg_types.InlineKeyboardButton("◀️ Назад", callback_data=f"base:{page - 1}"))
        nav.append(tg_types.InlineKeyboardButton(f"{page + 1}/{total_pages}", callback_data="noop"))
        if page < total_pages - 1:
            nav.append(tg_types.InlineKeyboardButton("Вперед ▶️", callback_data=f"base:{page + 1}"))
        kb.row(*nav)

    kb.row(tg_types.InlineKeyboardButton("⬅️ В главное меню", callback_data="act_menu"))
    return "\n".join(lines), kb

# === ТРЕКЕР КОНТРОЛЬНЫХ И ДЕДЛАЙНОВ ===
def build_tests_view(data):
    today = now_local().date()
    tests = data.get("tests", [])
    active = []
    changed = False
    for t in tests:
        try:
            d = datetime.strptime(t["date"], "%Y-%m-%d").date()
            if d < today:
                changed = True
                continue
            active.append((d, t))
        except Exception:
            changed = True

    if changed:
        data["tests"] = [t for _, t in active]
        save_data(data)

    if not active:
        text = (
            "📝 <b>Контрольные и дедлайны</b>\n\n"
            "Пока пусто — я сам добавляю сюда к/р и зачеты из сообщений с ДЗ.\n"
            "<i>Добавить вручную:</i> <code>/addtest 15.12 Физика Контрольная</code>"
        )
        return text, back_kb()

    active.sort(key=lambda x: x[0])
    lines = ["📝 <b>Ближайшие контрольные и дедлайны:</b>\n"]
    del_btns = []

    for d, t in active[:10]:
        delta = (d - today).days
        if delta == 0:
            badge = "🔥 Сегодня"
        elif delta == 1:
            badge = "⚠️ Завтра"
        else:
            badge = f"⏳ через {plural_days(delta)}"

        tid = t.get("id", "?")
        subj = html.escape(str(t.get("subject", "Предмет")))
        title = html.escape(str(t.get("title", "Работа")))
        emoji = get_subject_emoji(subj)
        day_short = DAYS_RU[d.weekday()][:2]
        link = make_msg_link(t.get("chat_id") or data.get("chat_id"), t.get("msg_id"))
        link_str = f' <a href="{link}">↗</a>' if link else ""
        lines.append(
            f"{emoji} <b>{d.strftime('%d.%m')} ({day_short})</b> — <b>{subj}:</b> {title}{link_str}\n"
            f"   └ <i>{badge}</i> <code>#{tid}</code>"
        )
        del_btns.append(tg_types.InlineKeyboardButton(f"🗑 #{tid}", callback_data=f"tdel:{tid}"))

    lines.append("\n<i>Добавить вручную:</i> <code>/addtest ДД.ММ Предмет Описание</code>")

    kb = tg_types.InlineKeyboardMarkup(row_width=5)
    if del_btns:
        kb.add(*del_btns[:10])
    kb.row(tg_types.InlineKeyboardButton("⬅️ В главное меню", callback_data="act_menu"))
    return "\n".join(lines), kb

def extract_test_async(text_content, chat_id, msg_id):
    low = text_content.lower()
    if not any(k in low for k in TEST_KEYWORDS):
        return
    try:
        data = load_data()
        now = now_local()
        prompt = f"""
Сегодня: {now.strftime('%Y-%m-%d')} ({DAYS_RU[now.weekday()]}).
Расписание класса:
{data['schedule']}

Сообщение с ДЗ:
{text_content}

Есть ли здесь упоминание контрольной, самостоятельной, теста, зачета, диктанта, сочинения или важного дедлайна со сдачей работы?
Если да — вычисли точную дату (YYYY-MM-DD) по расписанию или указанной дате.
Верни СТРОГО JSON без markdown:
{{"found": true, "subject": "Физика", "title": "Контрольная по механике", "date": "2026-12-10"}}
Если нет контрольной/дедлайна или дату невозможно определить — верни:
{{"found": false}}
"""
        resp = ask_gemini(
            prompt,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = parse_json_safe(resp.text)
        if not res.get("found"):
            return
        dt_str = str(res.get("date") or "").strip()
        d = datetime.strptime(dt_str, "%Y-%m-%d").date()
        if d < now.date():
            return

        subj = str(res.get("subject") or "").strip()
        title = str(res.get("title") or "").strip()
        if not subj or not title:
            return

        data = load_data()
        # Проверка на дубликат по предмету и дате
        for existing in data["tests"]:
            if existing.get("date") == dt_str and existing.get("subject", "").lower() == subj.lower():
                existing["title"] = title
                existing["msg_id"] = msg_id
                save_data(data)
                return

        data["tests"].append({
            "id": data["next_test_id"],
            "subject": subj,
            "title": title,
            "date": dt_str,
            "chat_id": chat_id,
            "msg_id": msg_id
        })
        data["next_test_id"] += 1
        save_data(data)
    except Exception as e:
        print(f"Test extract error: {e}")

# === ТОП КЛАССА ===
def format_top_text(data):
    stats = data.get("stats", {})
    if not stats:
        return "🏆 <b>Топ спасителей класса</b>\n\nПока никто не скидывал ДЗ — самое время стать первым!"

    ranked = sorted(stats.values(), key=lambda x: x.get("count", 0), reverse=True)[:15]
    medals = ["🥇", "🥈", "🥉"]
    lines = ["🏆 <b>Топ спасителей класса 10-2</b>\n"]
    for i, item in enumerate(ranked):
        badge = medals[i] if i < 3 else f"<b>{i + 1}.</b>"
        name = html.escape(str(item.get("name", "Ученик")))
        cnt = item.get("count", 0)
        lines.append(f"{badge} {name} — <b>{cnt}</b> ДЗ")

    lines.append("\n<i>Считается каждое сохраненное ДЗ с реакцией 👀 или ⚡️</i>")
    return "\n".join(lines)

# === ЛИЧНЫЙ ЧЕК-ЛИСТ В ЛС ===
def render_checklist_view(chk_id, chk):
    items = chk.get("items", [])
    done = set(chk.get("done", []))
    total = len(items)
    done_cnt = len(done)

    filled = round((done_cnt / total) * 8) if total else 0
    bar = "▓" * filled + "░" * (8 - filled)
    status_line = "🎉 <b>Всё выполнено!</b>" if total and done_cnt == total else f"Прогресс: <b>{done_cnt}/{total}</b> [{bar}]"

    lines = [f"✅ <b>Чек-лист • {html.escape(chk.get('title', 'ДЗ'))}</b>", status_line, ""]
    kb = tg_types.InlineKeyboardMarkup(row_width=2)
    btns = []

    for idx, it in enumerate(items):
        subj = html.escape(it.get("subject", "Предмет"))
        hw = html.escape(it.get("homework", ""))
        day_pref = f"<i>[{html.escape(it['day'])}]</i> " if it.get("day") else ""
        if idx in done:
            lines.append(f"✅ {day_pref}<s><b>{subj}:</b> {hw}</s>")
            btn_label = f"✅ {it.get('subject', 'Предмет')[:18]}"
        else:
            lines.append(f"⬜️ {day_pref}<b>{subj}:</b> {hw}")
            btn_label = f"⬜️ {it.get('subject', 'Предмет')[:18]}"
        btns.append(tg_types.InlineKeyboardButton(btn_label, callback_data=f"chk:{chk_id}:{idx}"))

    for i in range(0, len(btns), 2):
        kb.row(*btns[i : i + 2])

    return "\n".join(lines), kb

# === СБОРКА ДЗ (ЗАВТРА / ПОСЛЕЗАВТРА / НЕДЕЛЯ + ССЫЛКИ + ЧЕК-ЛИСТ) ===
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

def build_homework_summary(data, mode="1", is_auto=False):
    now = now_local()
    school_days = get_school_days_ahead(data["schedule"], now)
    today_str = f"{now.strftime('%d.%m.%Y')} ({DAYS_RU[now.weekday()]})"

    cutoff = (now - timedelta(days=14)).date()
    fresh_msgs = []
    for m in data["messages"]:
        iso = m.get("iso")
        if iso:
            try:
                if datetime.strptime(iso, "%Y-%m-%d").date() < cutoff:
                    continue
            except Exception:
                pass
        fresh_msgs.append(m)

    if not fresh_msgs:
        return None, None, "📭 <b>Свежих записей за последние 14 дней нет.</b>"

    msg_by_id = {str(m["id"]): m for m in fresh_msgs}
    history_lines = []
    for m in fresh_msgs:
        p_tag = " | ЕСТЬ ФОТО" if m.get("photo_id") else ""
        history_lines.append(f"[ID:{m['id']} | {m['date']}{p_tag}] {m['author']}: {m['text']}")
    history_text = "\n".join(history_lines)

    default_chat_id = data.get("chat_id")
    checklist_items = []
    checklist_title = ""

    if mode == "week":
        week_list_str = ", ".join([f"{d.strftime('%d.%m')} ({DAYS_RU[d.weekday()]})" for d in school_days])
        prompt = f"""
Ты — точный ИИ-ассистент класса 10-2.
Сегодня: {today_str}.
Собери актуальную домашку на ближайшую учебную неделю: {week_list_str}.

Актуальное расписание класса:
{data['schedule']}

Сохраненные сообщения с ДЗ:
{history_text}

ПРАВИЛА:
1. Разбей актуальное ДЗ по дням из списка выше (в порядке дат). Включай только те предметы, по которым ЕСТЬ актуальное ДЗ (пустые уроки без ДЗ в режиме недели не пиши).
2. Если между датой сообщения и целевым днем этот предмет УЖЕ проходил — ДЗ устарело, не включай его (кроме случаев с явно указанной будущей датой).
3. Пиши задание кратко, без смайликов. Для каждого задания укажи "source_id" — числовой ID исходного сообщения из [ID:...].
4. В "photo_ids" укажи список ID сообщений с «ЕСТЬ ФОТО», которые реально пригодились.

Верни СТРОГО JSON без markdown:
{{"days": [{{"label": "07.12 (Понедельник)", "items": [{{"subject": "Алгебра", "homework": "№254", "source_id": 12}}]}}], "photo_ids": [12]}}
"""
        response = ask_gemini(
            prompt,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = parse_json_safe(response.text)

        checklist_title = "ДЗ на неделю"
        lines = ["📚 <b>ДЗ на ближайшую неделю:</b>\n"]
        has_any = False
        for d_block in res.get("days", []):
            d_items = [it for it in d_block.get("items", []) if (it.get("homework") or "").strip()]
            if not d_items:
                continue
            has_any = True
            d_label = str(d_block.get("label") or "").strip()
            lines.append(f"📅 <b>{html.escape(d_label)}:</b>")
            for it in d_items:
                subj = str(it.get("subject") or "").strip()
                hw = str(it.get("homework") or "").strip()
                if not subj or not hw:
                    continue
                emoji = get_subject_emoji(subj)
                src = msg_by_id.get(str(it.get("source_id")))
                link = make_msg_link((src.get("chat_id") if src else None) or default_chat_id, src.get("msg_id") if src else None)
                link_str = f' <a href="{link}">↗</a>' if link else ""
                lines.append(f"{emoji} <b>{html.escape(subj)}:</b> {html.escape(hw)}{link_str}")
                checklist_items.append({"day": d_label.split()[0], "subject": subj, "homework": hw})
            lines.append("")

        if not has_any:
            lines.append("<i>Актуальных заданий на неделю пока не скидывали.</i>")

        raw_pids = res.get("photo_ids", [])

    else:
        target_day = school_days[0] if mode == "1" else school_days[1]
        target_str = f"{target_day.strftime('%d.%m.%Y')} ({DAYS_RU[target_day.weekday()]})"
        checklist_title = f"ДЗ на {target_day.strftime('%d.%m')} ({DAYS_RU[target_day.weekday()]})"

        prompt = f"""
Ты — точный ИИ-ассистент класса 10-2.
Сегодня: {today_str}.
Собираем домашку на: {target_str}.

Актуальное расписание класса:
{data['schedule']}

Сохраненные сообщения с ДЗ:
{history_text}

ПРАВИЛА:
1. Определи список уникальных уроков на {target_str} по порядку из расписания (сдвоенный предмет пиши один раз).
2. Проверяй дату каждого сообщения относительно расписания! Если между датой отправки ДЗ и днем {target_str} этот предмет УЖЕ ПРОХОДИЛ по расписанию (включая сегодня, если ДЗ скинули вчера или раньше) — это ДЗ УСТАРЕЛО, не добавляй его. Исключение: явно указана будущая дата или день недели.
3. Если предмет идет раз в неделю, ДЗ с прошлой недели после урока или с текущей недели — АКТУАЛЬНО.
4. Пиши задание кратко, без воды и без смайликов. Если по предмету ДЗ нет — оставляй "homework": "" и "source_id": null.
5. Для каждого предмета с ДЗ укажи "source_id" — числовой ID самого актуального сообщения из [ID:...].
6. В "notes" запиши только важные общие пометки (контрольная, сдать тетради) — если нет, оставь "".
7. В "photo_ids" укажи список числовых ID сообщений с «ЕСТЬ ФОТО», которые относятся к заданиям на {target_str}.

Верни СТРОГО JSON без markdown:
{{"items": [{{"subject": "Русский язык", "homework": "упр. 142", "source_id": 12}}], "notes": "", "photo_ids": [12]}}
"""
        response = ask_gemini(
            prompt,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = parse_json_safe(response.text)

        icon = "⏰" if is_auto else "📚"
        lines = [f"{icon} <b>ДЗ на {target_day.strftime('%d.%m')} ({DAYS_RU[target_day.weekday()]}):</b>\n"]

        items = res.get("items", [])
        if not items:
            lines.append("<i>На этот день уроков не найдено.</i>")
        else:
            for it in items:
                subj = str(it.get("subject") or "").strip()
                if not subj:
                    continue
                hw = str(it.get("homework") or "").strip()
                emoji = get_subject_emoji(subj)
                safe_subj = html.escape(subj)
                if hw and hw.lower() not in ("-", "—", "нет", "не задано", "не скидывали"):
                    src = msg_by_id.get(str(it.get("source_id")))
                    link = make_msg_link((src.get("chat_id") if src else None) or default_chat_id, src.get("msg_id") if src else None)
                    link_str = f' <a href="{link}">↗</a>' if link else ""
                    lines.append(f"{emoji} <b>{safe_subj}:</b> {html.escape(hw)}{link_str}")
                    checklist_items.append({"subject": subj, "homework": hw})
                else:
                    lines.append(f"{emoji} <b>{safe_subj}:</b> <i>не скидывали</i>")

        notes = str(res.get("notes") or "").strip()
        if notes:
            lines.append(f"\n<blockquote>❗️ {html.escape(notes)}</blockquote>")

        raw_pids = res.get("photo_ids", [])

    # Сохраняем сводку для личного чек-листа
    sum_id = None
    if checklist_items:
        data = load_data()
        sum_id = str(data["next_sum_id"])
        data["next_sum_id"] += 1
        data["summaries"][sum_id] = {
            "title": checklist_title,
            "items": checklist_items
        }
        save_data(data)

    valid_photo_msg_ids = {str(m["id"]) for m in fresh_msgs if m.get("photo_id")}
    photo_ids = [str(p) for p in raw_pids if str(p) in valid_photo_msg_ids]

    kb = tg_types.InlineKeyboardMarkup()
    # Переключатель дней
    kb.row(
        tg_types.InlineKeyboardButton("• Завтра" if mode == "1" else "Завтра", callback_data="dz:1"),
        tg_types.InlineKeyboardButton("• Послезавтра" if mode == "2" else "Послезавтра", callback_data="dz:2"),
        tg_types.InlineKeyboardButton("• Неделя" if mode == "week" else "Неделя", callback_data="dz:week"),
    )

    action_row = []
    if photo_ids:
        unique_ids = list(dict.fromkeys(photo_ids))[:10]
        action_row.append(
            tg_types.InlineKeyboardButton(f"📎 Фото ({len(unique_ids)})", callback_data="ph:" + ",".join(unique_ids))
        )
    if sum_id:
        action_row.append(
            tg_types.InlineKeyboardButton("✅ В личку", callback_data=f"dm:{sum_id}")
        )
    if action_row:
        kb.row(*action_row)

    kb.row(
        tg_types.InlineKeyboardButton("🔄 Обновить", callback_data=f"dz:{mode}"),
        tg_types.InlineKeyboardButton("⬅️ Меню", callback_data="act_menu")
    )
    return "\n".join(lines).strip(), kb, None

def run_homework_flow(chat_id, msg_id, mode="1"):
    data = load_data()
    if not data["messages"]:
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Архив пока пуст</b>\n\nПишите домашку через двоеточие (<code>алгебра: №123</code>) или подписывайте так фото.",
            reply_markup=back_kb()
        )
        return

    label = {"1": "на завтра", "2": "на послезавтра", "week": "на неделю"}.get(mode, "на завтра")
    safe_edit(chat_id, msg_id, f"🧠 <b>Собираю актуальное ДЗ {label}...</b>")

    try:
        full_text, kb, empty_msg = build_homework_summary(data, mode=mode, is_auto=False)
        if empty_msg:
            safe_edit(chat_id, msg_id, empty_msg, reply_markup=back_kb())
        else:
            safe_edit(chat_id, msg_id, full_text, reply_markup=kb)
    except Exception as e:
        safe_edit(chat_id, msg_id, f"❌ <b>Ошибка ИИ:</b>\n<code>{html.escape(str(e))}</code>", reply_markup=back_kb())

# === АВТО-СВОДКА КАЖДЫЙ ДЕНЬ В 14:00 МСК ===
def auto_dz_loop():
    while True:
        try:
            msk = now_msk()
            if msk.hour == 14 and msk.minute < 15:
                today_msk = msk.strftime("%Y-%m-%d")
                data = load_data()
                chat_id = data.get("chat_id")
                skip_sat = (msk.weekday() == 5 and "воскресенье" not in data["schedule"].lower())

                if chat_id and data.get("last_auto_dz") != today_msk and not skip_sat and data["messages"]:
                    full_text, kb, empty_msg = build_homework_summary(data, mode="1", is_auto=True)
                    if full_text:
                        thread_id = int(TARGET_THREAD_ID) if TARGET_THREAD_ID and str(TARGET_THREAD_ID).isdigit() else None
                        sent = bot.send_message(
                            int(chat_id),
                            full_text,
                            parse_mode="HTML",
                            reply_markup=kb,
                            disable_web_page_preview=True,
                            message_thread_id=thread_id
                        )
                        data = load_data()
                        data["last_auto_dz"] = today_msk
                        save_data(data)
                        safe_pin(int(chat_id), sent.message_id, "last_pinned_dz_id")
        except Exception as e:
            print(f"Auto-DZ error: {e}")
        time.sleep(30)

# === КОМАНДЫ ===
@bot.message_handler(commands=["start", "menu"])
def cmd_menu(message):
    if message.chat.type == "private":
        bot.reply_to(
            message,
            "✅ <b>Готово!</b> Теперь я смогу присылать тебе сюда личные чек-листы ДЗ.\n"
            "Просто нажимай кнопку <b>«✅ В личку»</b> под любой сводкой в чате класса."
        )
        return

    remember_chat(message)
    data = load_data()
    old_menu_id = data.get("last_menu_msg_id")
    if old_menu_id:
        try:
            bot.delete_message(message.chat.id, old_menu_id)
        except Exception:
            pass

    sent = bot.reply_to(message, menu_text(), reply_markup=main_menu_kb())
    data = load_data()
    data["last_menu_msg_id"] = sent.message_id
    save_data(data)

@bot.message_handler(commands=["id"])
def cmd_id(message):
    remember_chat(message)
    tid = message.message_thread_id
    bot.reply_to(message, f"🆔 <b>ID этой ветки:</b> <code>{tid}</code>\n💬 <b>ID чата:</b> <code>{message.chat.id}</code>")

@bot.message_handler(commands=["dz", "дз"])
def cmd_dz(message):
    remember_chat(message)
    status_msg = bot.reply_to(message, "⚡ <b>Запускаю сборку...</b>")
    run_homework_flow(status_msg.chat.id, status_msg.message_id, mode="1")

@bot.message_handler(commands=["base", "база"])
def cmd_base(message):
    remember_chat(message)
    data = load_data()
    text, kb = build_base_view(data, page=0)
    bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)

@bot.message_handler(commands=["tests", "контрольные"])
def cmd_tests(message):
    remember_chat(message)
    data = load_data()
    text, kb = build_tests_view(data)
    bot.reply_to(message, text, reply_markup=kb, disable_web_page_preview=True)

@bot.message_handler(commands=["addtest"])
def cmd_addtest(message):
    remember_chat(message)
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

    data = load_data()
    tid = data["next_test_id"]
    data["next_test_id"] += 1
    data["tests"].append({
        "id": tid,
        "subject": subj,
        "title": title,
        "date": dt.strftime("%Y-%m-%d"),
        "chat_id": message.chat.id,
        "msg_id": message.message_id
    })
    save_data(data)
    bot.reply_to(message, f"✅ Добавлено в <code>/tests</code>: <b>{dt.strftime('%d.%m')}</b> — {html.escape(subj)}: {html.escape(title)}")

@bot.message_handler(commands=["top", "топ"])
def cmd_top(message):
    remember_chat(message)
    data = load_data()
    bot.reply_to(message, format_top_text(data), reply_markup=back_kb())

@bot.message_handler(commands=["del"])
def cmd_del(message):
    remember_chat(message)
    parts = (message.text or "").split()
    if len(parts) < 2 or not parts[1].lstrip("#").isdigit():
        bot.reply_to(message, "Укажи ID записи из <code>/base</code>, например: <code>/del 12</code>")
        return

    target_id = int(parts[1].lstrip("#"))
    data = load_data()
    before = len(data["messages"])
    data["messages"] = [m for m in data["messages"] if m.get("id") != target_id]
    if len(data["messages"]) < before:
        save_data(data)
        bot.reply_to(message, f"🗑 Запись <code>#{target_id}</code> удалена из базы.")
    else:
        bot.reply_to(message, f"Запись <code>#{target_id}</code> не найдена.")

@bot.message_handler(commands=["raspisanie", "schedule"])
def cmd_schedule(message):
    remember_chat(message)
    target = message.reply_to_message if message.reply_to_message else message
    status_msg = bot.reply_to(message, "📥 <b>Шаг 1/3:</b> Скачиваю файл расписания...")

    try:
        prompt = (
            "Извлеки расписание уроков ТОЛЬКО для класса 10-2 (игнорируй все остальные классы). "
            "ВАЖНЫЕ ПРАВИЛА:\n"
            "1. Ничего не пропускай! Обязательно включай Физкультуру / Физ-ру / ФК (даже если она идет со спортзалом с/з или объединена с другим классом), нулевые уроки (0) и пустые окна между уроками (для окна оставляй subject и room пустыми \"\").\n"
            "2. Если кабинет написан прямо внутри названия предмета (например: 'Англ. язык 26', 'ДОП Англ. язык 26', 'Английский язык 26/14', 'Физ-ра с/з', 'Информатика кк'), ОБЯЗАТЕЛЬНО вынеси кабинет в поле 'room', а из 'subject' его УДАЛИ! Пример: 'Англ. язык 26' -> subject: 'Англ. язык', room: '26'.\n"
            "3. Если в ячейке кабинета продублирован предмет из-за объединения ячеек, в 'room' пиши только номер кабинета (или с/з, кк).\n"
            "Верни строго JSON без markdown-обертки в таком формате:\n"
            '{"period": "23–28 ноября", "days": [{"day": "Понедельник", "lessons": [{"num": "1", "time": "09.00 - 09.40", "subject": "Физика", "room": "26-1"}]}]}\n'
            "Поле period заполни, если в файле указаны даты недели (иначе оставь \"\"). "
            "Время оформляй с пробелами вокруг дефиса (например 08.30 - 09.10)."
        )
        contents = [prompt]

        if target.document:
            fname = (target.document.file_name or "").lower()
            file_info = bot.get_file(target.document.file_id)
            downloaded = bot.download_file(file_info.file_path)

            if fname.endswith(".xlsx") or "spreadsheetml" in (target.document.mime_type or ""):
                safe_edit(status_msg.chat.id, status_msg.message_id, "📊 <b>Шаг 1/3:</b> Читаю Excel-таблицу...")
                excel_text = parse_xlsx_to_text(downloaded)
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

        safe_edit(status_msg.chat.id, status_msg.message_id, "🧠 <b>Шаг 2/3:</b> Ищу класс 10-2, время и кабинеты...")
        response = ask_gemini(
            contents,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )

        sched_json = clean_schedule_json(parse_json_safe(response.text))
        updated_str = now_local().strftime("%d.%m.%Y в %H:%M")

        safe_edit(status_msg.chat.id, status_msg.message_id, "🎨 <b>Шаг 3/3:</b> Рисую расписание...")
        img_path = render_schedule_image(sched_json, updated_str)

        data = load_data()
        data["schedule"] = json_to_schedule_text(sched_json)
        data["schedule_json"] = sched_json
        data["schedule_updated"] = updated_str
        save_data(data)

        if img_path and os.path.exists(img_path):
            with open(img_path, "rb") as photo:
                sent = bot.send_photo(
                    message.chat.id,
                    photo,
                    caption=f"✅ <b>Расписание 10-2 обновлено!</b>\n<i>{updated_str}</i>",
                    message_thread_id=message.message_thread_id
                )
            safe_pin(message.chat.id, sent.message_id, "last_pinned_sched_id")
            try:
                bot.delete_message(status_msg.chat.id, status_msg.message_id)
            except Exception:
                pass
        else:
            safe_edit(status_msg.chat.id, status_msg.message_id, f"✅ <b>Расписание обновлено!</b>\n\n{data['schedule']}")

    except Exception as e:
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ <b>Ошибка при разборе расписания:</b>\n<code>{html.escape(str(e))}</code>")

@bot.message_handler(commands=["ask"])
def cmd_ask(message):
    remember_chat(message)
    parts = (message.text or "").split(maxsplit=1)
    question = parts[1].strip() if len(parts) > 1 else ""
    if not question:
        bot.reply_to(message, "💬 Напиши вопрос после команды, например: <code>/ask когда контрольная?</code>")
        return

    status_msg = bot.reply_to(message, "🔎 <b>Ищу ответ в базе и расписании...</b>")
    data = load_data()
    history_text = "\n".join([f"[{m['date']}] {m['author']}: {m['text']}" for m in data["messages"]])

    prompt = f"""
Ты — умный помощник класса 10-2. Сегодня: {now_local().strftime('%d.%m.%Y')} ({DAYS_RU[now_local().weekday()]}).
Ответь кратко и четко (Telegram HTML: <b>, <i>, <code>).

Расписание:
{data['schedule']}

История ДЗ:
{history_text}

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
    thread_id = call.message.message_thread_id
    cb = call.data or ""

    if cb == "noop":
        bot.answer_callback_query(call.id)
        return

    if cb == "act_menu":
        bot.answer_callback_query(call.id)
        safe_edit(chat_id, msg_id, menu_text(), reply_markup=main_menu_kb())

    elif cb in ("act_dz", "dz:1", "dz:2", "dz:week"):
        bot.answer_callback_query(call.id)
        mode = "1" if cb == "act_dz" else cb.split(":")[1]
        run_homework_flow(chat_id, msg_id, mode=mode)

    elif cb.startswith("dm:"):
        sid = cb.split(":")[1]
        data = load_data()
        summary = data.get("summaries", {}).get(sid)
        if not summary or not summary.get("items"):
            bot.answer_callback_query(call.id, "Сводка устарела — нажми «🔄 Обновить».", show_alert=True)
            return

        chk_id = str(data["next_chk_id"])
        data["next_chk_id"] += 1
        chk_obj = {
            "title": summary["title"],
            "items": summary["items"],
            "done": []
        }
        data["checklists"][chk_id] = chk_obj
        save_data(data)

        text, kb = render_checklist_view(chk_id, chk_obj)
        try:
            bot.send_message(call.from_user.id, text, parse_mode="HTML", reply_markup=kb)
            bot.answer_callback_query(call.id, "✅ Чек-лист отправлен тебе в ЛС!")
        except Exception:
            uname = f"@{BOT_USERNAME}" if BOT_USERNAME else "бота"
            bot.answer_callback_query(
                call.id,
                f"Сначала открой личку с {uname} и нажми Start, потом нажми эту кнопку снова!",
                show_alert=True
            )

    elif cb.startswith("chk:"):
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

    elif cb.startswith("base:"):
        bot.answer_callback_query(call.id)
        page = int(cb.split(":")[1]) if cb.split(":")[1].isdigit() else 0
        data = load_data()
        text, kb = build_base_view(data, page=page)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)

    elif cb.startswith("bdel:"):
        parts = cb.split(":")
        target_id = int(parts[1])
        page = int(parts[2]) if len(parts) > 2 and parts[2].isdigit() else 0
        data = load_data()
        data["messages"] = [m for m in data["messages"] if m.get("id") != target_id]
        save_data(data)
        text, kb = build_base_view(data, page=page)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        bot.answer_callback_query(call.id, f"🗑 Запись #{target_id} удалена")

    elif cb == "act_tests":
        bot.answer_callback_query(call.id)
        data = load_data()
        text, kb = build_tests_view(data)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)

    elif cb.startswith("tdel:"):
        tid = int(cb.split(":")[1])
        data = load_data()
        data["tests"] = [t for t in data["tests"] if t.get("id") != tid]
        save_data(data)
        text, kb = build_tests_view(data)
        safe_edit(chat_id, msg_id, text, reply_markup=kb)
        bot.answer_callback_query(call.id, f"🗑 Дедлайн #{tid} удален")

    elif cb.startswith("ph:"):
        bot.answer_callback_query(call.id)
        id_list = [x for x in cb[3:].split(",") if x.isdigit()]
        data = load_data()
        msg_map = {str(m["id"]): m for m in data["messages"] if m.get("photo_id")}
        selected = [msg_map[i] for i in id_list if i in msg_map]

        if not selected:
            bot.send_message(chat_id, "⚠️ Фото уже не найдены в базе.", message_thread_id=thread_id)
            return

        try:
            if len(selected) == 1:
                m = selected[0]
                cap = f"📎 Фото к ДЗ <code>#{m['id']}</code> от <b>{html.escape(m['author'])}</b> ({m['date']})"
                bot.send_photo(chat_id, m["photo_id"], caption=cap, message_thread_id=thread_id)
            else:
                media = []
                for idx, m in enumerate(selected[:10]):
                    cap = f"📎 Фото к ДЗ ({len(selected[:10])} шт.)" if idx == 0 else None
                    media.append(tg_types.InputMediaPhoto(m["photo_id"], caption=cap, parse_mode="HTML"))
                bot.send_media_group(chat_id, media, message_thread_id=thread_id)
        except Exception as e:
            bot.send_message(chat_id, f"❌ Не удалось отправить фото: <code>{html.escape(str(e))}</code>", message_thread_id=thread_id)

    elif cb == "act_sched":
        bot.answer_callback_query(call.id)
        data = load_data()
        if not os.path.exists(SCHED_IMG) and data.get("schedule_json"):
            render_schedule_image(data["schedule_json"], data.get("schedule_updated", "—"))
        if os.path.exists(SCHED_IMG):
            with open(SCHED_IMG, "rb") as photo:
                bot.send_photo(
                    chat_id, photo,
                    caption=f"📅 <b>Актуальное расписание 10-2</b>\n<i>Обновлено: {data.get('schedule_updated', '—')}</i>",
                    message_thread_id=thread_id
                )
        else:
            safe_edit(
                chat_id, msg_id,
                f"📅 <b>Актуальное расписание</b>\n<i>Обновлено: {data.get('schedule_updated', '—')}</i>\n\n{data['schedule']}",
                reply_markup=back_kb()
            )

    elif cb == "act_top":
        bot.answer_callback_query(call.id)
        data = load_data()
        safe_edit(chat_id, msg_id, format_top_text(data), reply_markup=back_kb())

    elif cb == "act_status":
        bot.answer_callback_query(call.id)
        data = load_data()
        count = len(data["messages"])
        photos_cnt = sum(1 for m in data["messages"] if m.get("photo_id"))
        tests_cnt = len(data.get("tests", []))
        last_msg = data["messages"][-1]["date"] if count > 0 else "—"
        filter_status = f"Ветка <code>{TARGET_THREAD_ID}</code>" if TARGET_THREAD_ID else "Все ветки"
        auto_status = "Вкл (14:00 МСК)" if data.get("chat_id") else "Жду /menu в ветке"
        if GITHUB_TOKEN and GITHUB_REPO:
            gh_status = "Вкл (GitHub ✅)" if GH_CONNECTED else "Ошибка токена/репо ⚠️"
        else:
            gh_status = "Локально (нужен GITHUB_TOKEN)"

        text = (
            f"📊 <b>Состояние бота</b>\n\n"
            f"🟢 Статус: <b>В сети 24/7</b>\n"
            f"☁️ Вечная база: <b>{gh_status}</b>\n"
            f"⏰ Авто-сводка: <b>{auto_status}</b>\n"
            f"🎯 Отслеживание: {filter_status}\n"
            f"💬 Записей ДЗ: <b>{count} / 150</b> (с фото: {photos_cnt})\n"
            f"📝 Контрольных в трекере: <b>{tests_cnt}</b>\n"
            f"🕒 Последняя запись: <code>{last_msg}</code>\n"
            f"📅 Расписание от: <code>{data.get('schedule_updated', '—')}</code>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif cb == "act_help":
        bot.answer_callback_query(call.id)
        text = (
            "❓ <b>Команды бота</b>\n\n"
            "• <code>/menu</code> — панель с кнопками\n"
            "• <code>/dz</code> — ДЗ (завтра / послезавтра / неделя + чек-лист в ЛС)\n"
            "• <code>/tests</code> — трекер контрольных и дедлайнов\n"
            "• <code>/addtest</code> — добавить к/р вручную\n"
            "• <code>/base</code> — база ДЗ с удалением кнопками\n"
            "• <code>/top</code> — топ спасителей класса\n"
            "• <code>/raspisanie</code> — ответь на <b>.xlsx</b> или фото\n"
            "• <code>/ask вопрос</code> — спросить ИИ по базе\n\n"
            "<i>💡 Чтобы я запомнил текст или фото, пиши предмет с двоеточием (<code>алгебра:</code>).</i>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    else:
        bot.answer_callback_query(call.id)

# === ПРОСЛУШИВАНИЕ ВЕТКИ (ТОЛЬКО ТЕКСТ И ФОТО С ДВОЕТОЧИЕМ) ===
@bot.message_handler(content_types=["text", "photo"])
def log_messages(message):
    if message.chat.type == "private":
        return
    if TARGET_THREAD_ID and str(message.message_thread_id) != str(TARGET_THREAD_ID):
        return
    if message.text and message.text.startswith("/"):
        return

    remember_chat(message)

    text_content = (message.text or message.caption or "").strip()
    is_photo = bool(message.photo)
    mg_id = message.media_group_id

    now_ts = time.time()
    for k in list(MEDIA_GROUP_CAPTIONS.keys()):
        if now_ts - MEDIA_GROUP_CAPTIONS[k][1] > 120:
            MEDIA_GROUP_CAPTIONS.pop(k, None)

    if ":" in text_content:
        if is_photo and mg_id:
            MEDIA_GROUP_CAPTIONS[mg_id] = (text_content, now_ts)
    else:
        if is_photo and mg_id and mg_id in MEDIA_GROUP_CAPTIONS:
            text_content = MEDIA_GROUP_CAPTIONS[mg_id][0]
        else:
            return

    photo_id = None
    if is_photo:
        photo_id = message.photo[-1].file_id
        try:
            file_info = bot.get_file(photo_id)
            downloaded = bot.download_file(file_info.file_path)
            resp = ask_gemini([
                "Кратко и точно перепиши домашнее задание с этого фото (предмет, номера, страницы, суть). Без воды.",
                ai_types.Part.from_bytes(data=downloaded, mime_type="image/jpeg")
            ])
            text_content = f"{text_content} [С фото: {resp.text}]".strip()
        except Exception:
            text_content = f"{text_content} [Прикреплено фото]".strip()

    if not text_content:
        return

    now = now_local()
    data = load_data()
    author_name = message.from_user.first_name or "Ученик"
    uid = str(message.from_user.id)

    data["messages"].append({
        "id": data["next_id"],
        "date": f"{now.strftime('%d.%m')} ({DAYS_RU[now.weekday()][:2]}) {now.strftime('%H:%M')}",
        "iso": now.strftime("%Y-%m-%d"),
        "author": author_name,
        "text": text_content,
        "photo_id": photo_id,
        "chat_id": message.chat.id,
        "msg_id": message.message_id
    })
    data["next_id"] += 1

    user_stat = data["stats"].get(uid, {"name": author_name, "count": 0})
    user_stat["name"] = author_name
    user_stat["count"] += 1
    data["stats"][uid] = user_stat

    save_data(data)
    react(message, "⚡️" if is_photo else "👀")

    # В фоне проверяем, нет ли в сообщении контрольной или дедлайна
    threading.Thread(
        target=extract_test_async,
        args=(text_content, message.chat.id, message.message_id),
        daemon=True
    ).start()

# === ЗАПУСК И ВЕБ-СЕРВЕР ===
app = Flask(__name__)

@app.route("/")
def home():
    return "Class 10-2 AI Bot is running!"

def run_web():
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)

def init_bot():
    global BOT_USERNAME
    pull_from_github()
    data = load_data()
    if data.get("schedule_json") and not os.path.exists(SCHED_IMG):
        try:
            render_schedule_image(data["schedule_json"], data.get("schedule_updated", "—"))
        except Exception:
            pass
    try:
        BOT_USERNAME = bot.get_me().username or ""
    except Exception:
        pass
    try:
        bot.set_my_commands([
            tg_types.BotCommand("menu", "Главное меню с кнопками"),
            tg_types.BotCommand("dz", "Собрать ДЗ (завтра / послезавтра / неделя)"),
            tg_types.BotCommand("tests", "Контрольные и дедлайны"),
            tg_types.BotCommand("base", "База ДЗ с удалением кнопками"),
            tg_types.BotCommand("top", "Топ спасителей класса"),
            tg_types.BotCommand("ask", "Спросить ИИ по базе ДЗ"),
            tg_types.BotCommand("raspisanie", "Обновить расписание (в ответ на .xlsx / фото)"),
            tg_types.BotCommand("addtest", "Добавить контрольную вручную"),
        ])
    except Exception:
        pass

if __name__ == "__main__":
    init_bot()
    threading.Thread(target=run_web, daemon=True).start()
    threading.Thread(target=github_sync_worker, daemon=True).start()
    threading.Thread(target=auto_dz_loop, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query"])
