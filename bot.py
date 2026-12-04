import os
import io
import re
import html
import json
import time
import urllib.request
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
TZ = timezone(timedelta(hours=int(os.environ.get("TZ_OFFSET", 4))))

bot = telebot.TeleBot(TG_TOKEN, parse_mode="HTML")
client = genai.Client(api_key=GEMINI_KEY)
MODEL = "gemini-3.5-flash-lite"
DATA_FILE = "data.json"
SCHED_IMG = "schedule.png"

DAYS_RU = [
    "Понедельник", "Вторник", "Среда",
    "Четверг", "Пятница", "Суббота", "Воскресенье"
]

def now_local():
    return datetime.now(TZ)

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

# === БАЗА ДАННЫХ ===
def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        data = {}

    data.setdefault("schedule", "Расписание пока не загружено.")
    data.setdefault("schedule_updated", "—")
    data.setdefault("messages", [])
    data.setdefault("stats", {})
    data.setdefault("next_id", 1)

    for m in data["messages"]:
        if "id" not in m:
            m["id"] = data["next_id"]
            data["next_id"] += 1

    return data

def save_data(data):
    data["messages"] = data["messages"][-150:]
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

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

# === ЦВЕТА ПРЕДМЕТОВ ===
def get_subject_color(subject):
    s = (subject or "").lower().strip()
    if not s or s in ("-", "—"):
        return "#FFFFFF"
    if any(k in s for k in ("алгебр", "геометр", "вис", "вероятн", "математ")):
        return "#F49AC1"  # розовый
    if "физик" in s:
        return "#DFA33E"  # янтарно-золотой
    if any(k in s for k in ("физ", "фк", "спорт")):
        return "#B8E6C1"  # светло-зеленый (физра)
    if any(k in s for k in ("истор", "обществ")):
        return "#85ACEB"  # синий
    if any(k in s for k in ("русск", "литерат")):
        return "#F8C49E"  # персиковый
    if any(k in s for k in ("обзр", "обж", "биолог")):
        return "#8DE29B"  # мятно-зеленый
    if "информат" in s:
        return "#D096E8"  # сиреневый
    if "хим" in s:
        return "#9CA9B5"  # серо-стальной
    if any(k in s for k in ("географ", "страновед")):
        return "#9FD6F2"  # голубой
    if any(k in s for k in ("англ", "иностр")):
        return "#D9DBDE"  # светло-серый
    if any(k in s for k in ("горизонт", "россия")):
        return "#FCF39E"  # нежно-желтый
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

            # Если в поле кабинета по ошибке скопировалось название предмета с номером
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

    day_heights = []
    for d in days:
        lessons = d.get("lessons", [])
        rows = max(1, len(lessons))
        day_heights.append(rows * row_h)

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

        # Заполняем объединенные ячейки, чтобы не пропадали физра и общие уроки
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
        bot.edit_message_text(text, chat_id, msg_id, parse_mode="HTML", reply_markup=reply_markup)
    except Exception:
        try:
            bot.edit_message_text(text, chat_id, msg_id, parse_mode=None, reply_markup=reply_markup)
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

def main_menu_kb():
    kb = tg_types.InlineKeyboardMarkup(row_width=2)
    kb.add(
        tg_types.InlineKeyboardButton("📚 ДЗ на завтра", callback_data="act_dz"),
        tg_types.InlineKeyboardButton("📅 Расписание", callback_data="act_sched")
    )
    kb.add(
        tg_types.InlineKeyboardButton("🗂 База ДЗ", callback_data="act_base"),
        tg_types.InlineKeyboardButton("🏆 Топ класса", callback_data="act_top")
    )
    kb.add(
        tg_types.InlineKeyboardButton("📊 Статус", callback_data="act_status"),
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
        f"<blockquote>Запоминаю ДЗ в формате <code>предмет: задание</code> и фото, "
        f"прикрепляю оригиналы картинок к сводке и веду топ класса.</blockquote>\n\n"
        f"Выбери действие ниже 👇"
    )

def format_base_text(data):
    msgs = data.get("messages", [])
    if not msgs:
        return "🗂 <b>База ДЗ пуста</b>\n\nПишите задания через двоеточие (<code>алгебра: №55</code>) или кидайте фото."

    recent = msgs[-15:]
    lines = [f"🗂 <b>База ДЗ</b> (последние {len(recent)} из {len(msgs)}):\n"]
    for m in reversed(recent):
        mid = m.get("id", "?")
        dt = m.get("date", "")
        author = html.escape(str(m.get("author", "Ученик")))
        photo_mark = " 📎" if m.get("photo_id") else ""
        preview = html.escape(str(m.get("text", "")).replace("\n", " "))
        if len(preview) > 95:
            preview = preview[:94] + "…"
        lines.append(f"<code>#{mid}</code>{photo_mark} <b>{author}</b> <i>({dt})</i>\n└ {preview}")

    lines.append("\n<i>Удалить лишнюю запись:</i> <code>/del номер</code>")
    return "\n".join(lines)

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

# === СБОРКА ДЗ С ФОТО И ФИЛЬТРОМ УСТАРЕВШЕГО ===
def run_homework_flow(chat_id, msg_id):
    data = load_data()
    if not data["messages"]:
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Архив пока пуст</b>\n\nПишите домашку через двоеточие (например: <code>алгебра: №123</code>) — я поставлю 👀 и запомню.",
            reply_markup=back_kb()
        )
        return

    safe_edit(chat_id, msg_id, "📂 <b>Шаг 1/3:</b> Фильтрую свежие записи из базы...")
    time.sleep(0.25)

    now = now_local()
    target_day = now + timedelta(days=1)
    if target_day.weekday() == 6 and "воскресенье" not in data["schedule"].lower():
        target_day = target_day + timedelta(days=1)

    today_str = f"{now.strftime('%d.%m.%Y')} ({DAYS_RU[now.weekday()]})"
    target_str = f"{target_day.strftime('%d.%m.%Y')} ({DAYS_RU[target_day.weekday()]})"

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
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Свежих записей за последние 14 дней нет.</b>",
            reply_markup=back_kb()
        )
        return

    safe_edit(chat_id, msg_id, f"📅 <b>Шаг 2/3:</b> Сверяюсь с расписанием на <b>{DAYS_RU[target_day.weekday()].lower()}</b>...")
    time.sleep(0.25)
    safe_edit(chat_id, msg_id, "🧠 <b>Шаг 3/3:</b> Отсеиваю устаревшее ДЗ и собираю сводку...")

    history_lines = []
    for m in fresh_msgs:
        p_tag = " | ЕСТЬ ФОТО" if m.get("photo_id") else ""
        history_lines.append(f"[ID:{m['id']} | {m['date']}{p_tag}] {m['author']}: {m['text']}")
    history_text = "\n".join(history_lines)

    prompt = f"""
Ты — лаконичный и точный ИИ-ассистент класса 10-2.
Сегодня: {today_str}.
Собираем домашку на: {target_str}.

Актуальное расписание класса:
{data['schedule']}

Сохраненные сообщения с ДЗ:
{history_text}

ПРАВИЛА АКТУАЛЬНОСТИ (СТРОГО СОБЛЮДАЙ):
1. Определи список уроков на {target_str}.
2. Проверяй дату каждого сообщения относительно расписания! Если между датой отправки ДЗ и днем {target_str} этот предмет УЖЕ ПРОХОДИЛ по расписанию (включая сегодня, если ДЗ скинули вчера или раньше) — это ДЗ УСТАРЕЛО, НЕ добавляй его.
   Исключение: в сообщении явно написана будущая дата или день недели (например, «на пятницу», «к 15.12»).
3. Если предмет идет раз в неделю (например, только по пятницам), то ДЗ, скинутое в прошлую пятницу после урока или в любой день текущей недели — АКТУАЛЬНО на ближайшую пятницу.
4. Если по предмету несколько актуальных сообщений — бери самое свежее (или объедини, если дополняют друг друга в один день).
5. Полностью игнорируй случайный флуд.

ФОРМАТ ОТВЕТА:
- Используй ТОЛЬКО Telegram HTML (<b>, <i>, <code>, <blockquote>). Никакого Markdown (** или #) и одиночных < >.
- Каждый урок:
  🔹 <b>Предмет</b> — задание
  Если актуального ДЗ нет:
  ▫️ <b>Предмет</b> — <i>не скидывали</i>
- В самом конце, отдельной последней строкой, выпиши ID сообщений с пометкой «ЕСТЬ ФОТО», которые реально пригодились в этой сводке, в точном формате:
  PHOTOS: 12, 15
  Если подходящих фото нет, напиши:
  PHOTOS: none
"""
    try:
        response = ask_gemini(prompt)
        raw_text = response.text.strip()

        photo_ids = []
        match = re.search(r"PHOTOS:\s*([^\n]+)", raw_text, flags=re.IGNORECASE)
        if match:
            found_nums = re.findall(r"\d+", match.group(1))
            valid_photo_msg_ids = {str(m["id"]) for m in fresh_msgs if m.get("photo_id")}
            photo_ids = [n for n in found_nums if n in valid_photo_msg_ids]
            raw_text = re.sub(r"\n?PHOTOS:[^\n]*", "", raw_text, flags=re.IGNORECASE).strip()

        header = f"📚 <b>Домашка на {DAYS_RU[target_day.weekday()]} ({target_day.strftime('%d.%m')})</b>\n\n"
        kb = tg_types.InlineKeyboardMarkup()
        if photo_ids:
            unique_ids = list(dict.fromkeys(photo_ids))[:10]
            kb.add(
                tg_types.InlineKeyboardButton(
                    f"📎 Фото к ДЗ ({len(unique_ids)})",
                    callback_data="ph:" + ",".join(unique_ids)
                )
            )
        kb.add(
            tg_types.InlineKeyboardButton("🔄 Обновить", callback_data="act_dz"),
            tg_types.InlineKeyboardButton("⬅️ Меню", callback_data="act_menu")
        )
        safe_edit(chat_id, msg_id, header + raw_text, reply_markup=kb)
    except Exception as e:
        safe_edit(chat_id, msg_id, f"❌ <b>Ошибка ИИ:</b>\n<code>{html.escape(str(e))}</code>", reply_markup=back_kb())

# === КОМАНДЫ ===
@bot.message_handler(commands=["start", "menu"])
def cmd_menu(message):
    bot.reply_to(message, menu_text(), reply_markup=main_menu_kb())

@bot.message_handler(commands=["id"])
def cmd_id(message):
    tid = message.message_thread_id
    bot.reply_to(message, f"🆔 <b>ID этой ветки:</b> <code>{tid}</code>")

@bot.message_handler(commands=["dz", "дз"])
def cmd_dz(message):
    status_msg = bot.reply_to(message, "⚡ <b>Запускаю сборку...</b>")
    run_homework_flow(status_msg.chat.id, status_msg.message_id)

@bot.message_handler(commands=["base", "база"])
def cmd_base(message):
    data = load_data()
    bot.reply_to(message, format_base_text(data), reply_markup=back_kb())

@bot.message_handler(commands=["top", "топ"])
def cmd_top(message):
    data = load_data()
    bot.reply_to(message, format_top_text(data), reply_markup=back_kb())

@bot.message_handler(commands=["del"])
def cmd_del(message):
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

        sched_json = clean_schedule_json(json.loads(response.text))
        updated_str = now_local().strftime("%d.%m.%Y в %H:%M")

        safe_edit(status_msg.chat.id, status_msg.message_id, "🎨 <b>Шаг 3/3:</b> Рисую расписание...")
        img_path = render_schedule_image(sched_json, updated_str)

        data = load_data()
        data["schedule"] = json_to_schedule_text(sched_json)
        data["schedule_updated"] = updated_str
        save_data(data)

        if img_path and os.path.exists(img_path):
            with open(img_path, "rb") as photo:
                bot.send_photo(
                    message.chat.id,
                    photo,
                    caption=f"✅ <b>Расписание 10-2 обновлено!</b>\n<i>{updated_str}</i>",
                    message_thread_id=message.message_thread_id
                )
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
    bot.answer_callback_query(call.id)
    chat_id = call.message.chat.id
    msg_id = call.message.message_id
    thread_id = call.message.message_thread_id

    if call.data == "act_menu":
        safe_edit(chat_id, msg_id, menu_text(), reply_markup=main_menu_kb())

    elif call.data == "act_dz":
        run_homework_flow(chat_id, msg_id)

    elif call.data.startswith("ph:"):
        id_list = [x for x in call.data[3:].split(",") if x.isdigit()]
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
                    cap = (
                        f"📎 Фото к ДЗ на завтра ({len(selected[:10])} шт.)"
                        if idx == 0 else None
                    )
                    media.append(tg_types.InputMediaPhoto(m["photo_id"], caption=cap, parse_mode="HTML"))
                bot.send_media_group(chat_id, media, message_thread_id=thread_id)
        except Exception as e:
            bot.send_message(chat_id, f"❌ Не удалось отправить фото: <code>{html.escape(str(e))}</code>", message_thread_id=thread_id)

    elif call.data == "act_sched":
        data = load_data()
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

    elif call.data == "act_base":
        data = load_data()
        safe_edit(chat_id, msg_id, format_base_text(data), reply_markup=back_kb())

    elif call.data == "act_top":
        data = load_data()
        safe_edit(chat_id, msg_id, format_top_text(data), reply_markup=back_kb())

    elif call.data == "act_status":
        data = load_data()
        count = len(data["messages"])
        photos_cnt = sum(1 for m in data["messages"] if m.get("photo_id"))
        last_msg = data["messages"][-1]["date"] if count > 0 else "—"
        filter_status = f"Ветка <code>{TARGET_THREAD_ID}</code>" if TARGET_THREAD_ID else "Все ветки"
        text = (
            f"📊 <b>Состояние бота</b>\n\n"
            f"🟢 Статус: <b>В сети 24/7</b>\n"
            f"🎯 Отслеживание: {filter_status}\n"
            f"💬 Записей ДЗ: <b>{count} / 150</b> (с фото: {photos_cnt})\n"
            f"🕒 Последняя запись: <code>{last_msg}</code>\n"
            f"📅 Расписание от: <code>{data.get('schedule_updated', '—')}</code>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif call.data == "act_help":
        text = (
            "❓ <b>Команды бота</b>\n\n"
            "• <code>/menu</code> — панель с кнопками\n"
            "• <code>/dz</code> — собрать ДЗ на завтра (+ кнопка с фото)\n"
            "• <code>/base</code> — посмотреть базу ДЗ\n"
            "• <code>/del номер</code> — удалить запись из базы\n"
            "• <code>/top</code> — топ спасителей класса\n"
            "• <code>/raspisanie</code> — ответь на <b>.xlsx</b> или фото\n"
            "• <code>/ask вопрос</code> — спросить ИИ по базе\n\n"
            "<i>💡 Пиши ДЗ через двоеточие (<code>алгебра: №55</code>). "
            "👀 — текст | ⚡️ — фото</i>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

# === ПРОСЛУШИВАНИЕ ВЕТКИ (ТОЛЬКО ДЗ С ДВОЕТОЧИЕМ И ФОТО) ===
@bot.message_handler(content_types=["text", "photo"])
def log_messages(message):
    if TARGET_THREAD_ID and str(message.message_thread_id) != str(TARGET_THREAD_ID):
        return
    if message.text and message.text.startswith("/"):
        return

    text_content = (message.text or message.caption or "").strip()
    is_photo = bool(message.photo)

    if not is_photo and ":" not in text_content:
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
        "photo_id": photo_id
    })
    data["next_id"] += 1

    user_stat = data["stats"].get(uid, {"name": author_name, "count": 0})
    user_stat["name"] = author_name
    user_stat["count"] += 1
    data["stats"][uid] = user_stat

    save_data(data)
    react(message, "⚡️" if is_photo else "👀")

# === ЗАПУСК И ВЕБ-СЕРВЕР ===
app = Flask(__name__)

@app.route("/")
def home():
    return "Class 10-2 AI Bot is running!"

def run_web():
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)

def setup_commands():
    try:
        bot.set_my_commands([
            tg_types.BotCommand("menu", "Главное меню с кнопками"),
            tg_types.BotCommand("dz", "Собрать ДЗ на завтра"),
            tg_types.BotCommand("base", "Посмотреть базу ДЗ"),
            tg_types.BotCommand("top", "Топ спасителей класса"),
            tg_types.BotCommand("ask", "Спросить ИИ по базе ДЗ"),
            tg_types.BotCommand("raspisanie", "Обновить расписание (в ответ на .xlsx / фото)"),
            tg_types.BotCommand("del", "Удалить запись из базы (/del номер)"),
        ])
    except Exception:
        pass

if __name__ == "__main__":
    setup_commands()
    threading.Thread(target=run_web, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query"])
