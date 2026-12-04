import os
import io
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
            return json.load(f)
    return {
        "schedule": "Расписание пока не загружено.",
        "schedule_updated": "—",
        "messages": []
    }

def save_data(data):
    data["messages"] = data["messages"][-150:]
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

# === ШРИФТЫ С КИРИЛЛИЦЕЙ ===
def get_fonts():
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

    def load(path, size):
        try:
            return ImageFont.truetype(path, size) if path else ImageFont.load_default()
        except Exception:
            return ImageFont.load_default()

    return {
        "title": load(bold, 30),
        "subtitle": load(reg, 17),
        "day": load(bold, 20),
        "th": load(bold, 16),
        "cell": load(reg, 17),
        "cell_bold": load(bold, 17),
    }

# === ГЕНЕРАЦИЯ ТАБЛИЦЫ РАСПИСАНИЯ (СТИЛЬ EXCEL) ===
def render_schedule_image(schedule_json, updated_str):
    days = schedule_json.get("days", [])
    if not days:
        return None

    fonts = get_fonts()

    BG = "#FFFFFF"
    BORDER = "#CBD5E1"
    BORDER_DARK = "#94A3B8"
    DAY_BG = "#E2E8F0"
    TH_BG = "#F1F5F9"
    ROW_ALT = "#F8FAFC"
    TEXT = "#0F172A"
    TEXT_MUTED = "#475569"

    col_w = [48, 135, 340, 87]
    table_w = sum(col_w)

    cols = 2 if len(days) > 1 else 1
    gap_x = 28
    gap_y = 24
    pad = 32
    header_h = 92
    day_h = 38
    th_h = 32
    row_h = 34

    width = pad * 2 + table_w * cols + gap_x * (cols - 1)

    col_heights = [0] * cols
    placements = []
    for d in days:
        lessons = d.get("lessons", [])
        h = day_h + th_h + max(1, len(lessons)) * row_h
        col_idx = col_heights.index(min(col_heights))
        placements.append((col_idx, col_heights[col_idx], h, d))
        col_heights[col_idx] += h + gap_y

    height = header_h + max(col_heights) + pad
    img = Image.new("RGB", (width, height), BG)
    draw = ImageDraw.Draw(img)

    draw.text((pad, 24), "Расписание уроков — 10-2", font=fonts["title"], fill=TEXT)
    draw.text((pad, 62), f"Обновлено: {updated_str}", font=fonts["subtitle"], fill=TEXT_MUTED)

    headers = ["№", "Время", "Предмет", "Каб."]

    for col_idx, y_off, tbl_h, d in placements:
        x0 = pad + col_idx * (table_w + gap_x)
        y0 = header_h + y_off

        draw.rectangle([x0, y0, x0 + table_w, y0 + day_h], fill=DAY_BG, outline=BORDER_DARK, width=1)
        draw.text((x0 + 12, y0 + 8), str(d.get("day", "День")).upper(), font=fonts["day"], fill=TEXT)

        y_th = y0 + day_h
        cx = x0
        for w, title in zip(col_w, headers):
            draw.rectangle([cx, y_th, cx + w, y_th + th_h], fill=TH_BG, outline=BORDER, width=1)
            bbox = draw.textbbox((0, 0), title, font=fonts["th"])
            tw = bbox[2] - bbox[0]
            tx = cx + (w - tw) // 2 if title in ("№", "Каб.", "Время") else cx + 10
            draw.text((tx, y_th + 7), title, font=fonts["th"], fill=TEXT_MUTED)
            cx += w

        lessons = d.get("lessons", [])
        if not lessons:
            y_r = y_th + th_h
            draw.rectangle([x0, y_r, x0 + table_w, y_r + row_h], fill=BG, outline=BORDER, width=1)
            draw.text((x0 + 12, y_r + 8), "Уроков нет", font=fonts["cell"], fill=TEXT_MUTED)
        else:
            for i, les in enumerate(lessons):
                y_r = y_th + th_h + i * row_h
                row_bg = ROW_ALT if i % 2 == 1 else BG

                num = str(les.get("num", i + 1)).strip()
                t_str = str(les.get("time", "")).strip()
                subj = str(les.get("subject", "—")).strip()
                room = str(les.get("room", "")).strip()
                if room in ("-", "—", "None", "null"):
                    room = ""
                if len(subj) > 33:
                    subj = subj[:32] + "…"

                vals = [num, t_str, subj, room]
                cx = x0
                for j, (w, val) in enumerate(zip(col_w, vals)):
                    draw.rectangle([cx, y_r, cx + w, y_r + row_h], fill=row_bg, outline=BORDER, width=1)
                    fnt = fonts["cell_bold"] if j in (0, 3) else fonts["cell"]
                    color = TEXT_MUTED if j == 1 else TEXT
                    if val:
                        bbox = draw.textbbox((0, 0), val, font=fnt)
                        tw = bbox[2] - bbox[0]
                        tx = cx + (w - tw) // 2 if j in (0, 1, 3) else cx + 10
                        draw.text((tx, y_r + 7), val, font=fnt, fill=color)
                    cx += w

        draw.rectangle([x0, y0, x0 + table_w, y0 + tbl_h], outline=BORDER_DARK, width=2)

    img.save(SCHED_IMG, format="PNG")
    return SCHED_IMG

def json_to_schedule_text(schedule_json):
    lines = []
    for d in schedule_json.get("days", []):
        lines.append(f"📅 <b>{d.get('day', '')}</b>")
        for i, les in enumerate(d.get("lessons", []), 1):
            num = les.get("num", i)
            subj = les.get("subject", "—")
            t_str = f" ({les['time']})" if les.get("time") else ""
            room = f" — каб. {les['room']}" if les.get("room") else ""
            lines.append(f"{num}. {subj}{t_str}{room}")
        lines.append("")
    return "\n".join(lines).strip()

def parse_xlsx_to_text(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    out = []
    for name in wb.sheetnames:
        ws = wb[name]
        out.append(f"=== ЛИСТ: {name} ===")
        for row in ws.iter_rows(values_only=True):
            vals = [str(c).strip() if c is not None else "" for c in row]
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
        tg_types.InlineKeyboardButton("📊 Статус базы", callback_data="act_status"),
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
        f"<blockquote>Запоминаю только ДЗ в формате <code>предмет: задание</code> и фото, "
        f"игнорирую флуд и делаю таблицу расписания из Excel.</blockquote>\n\n"
        f"Выбери действие ниже 👇"
    )

# === СБОРКА ДЗ ===
def run_homework_flow(chat_id, msg_id):
    data = load_data()
    if not data["messages"]:
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Архив пока пуст</b>\n\nПишите домашку через двоеточие (например: <code>алгебра: №123</code>) — я поставлю 👀 и запомню.",
            reply_markup=back_kb()
        )
        return

    safe_edit(chat_id, msg_id, "📂 <b>Шаг 1/3:</b> Открываю архив домашки...")
    time.sleep(0.3)

    now = now_local()
    tomorrow = now + timedelta(days=1)
    today_str = f"{now.strftime('%d.%m.%Y')} ({DAYS_RU[now.weekday()]})"
    tomorrow_str = f"{tomorrow.strftime('%d.%m.%Y')} ({DAYS_RU[tomorrow.weekday()]})"

    safe_edit(chat_id, msg_id, f"📅 <b>Шаг 2/3:</b> Сверяюсь с расписанием на <b>{DAYS_RU[tomorrow.weekday()].lower()}</b>...")
    time.sleep(0.3)
    safe_edit(chat_id, msg_id, "🧠 <b>Шаг 3/3:</b> Нейросеть собирает домашку...\n<i>Секунду...</i>")

    history_text = "\n".join([f"[{m['date']}] {m['author']}: {m['text']}" for m in data["messages"]])

    prompt = f"""
Ты — лаконичный ИИ-ассистент класса 10-2.
Сегодня: {today_str}. Завтра: {tomorrow_str}.

Актуальное расписание класса:
{data['schedule']}

Сохраненные сообщения с ДЗ (формат "предмет: задание" и фото):
{history_text}

Задача:
1. Определи уроки на завтра (если завтра выходной — бери ближайший учебный день и укажи его).
2. Найди самую свежую домашку по каждому предмету. Полностью игнорируй случайный флуд, если он попал в базу.
3. Оформи в Telegram HTML (ТОЛЬКО <b>, <i>, <code>, <blockquote>, без Markdown и без одиночных < >).
4. Формат:
   🔹 <b>Предмет</b> — задание
   Если нет ДЗ:
   ▫️ <b>Предмет</b> — <i>не скидывали</i>
5. Если есть важные пометки (контрольная, сдать тетради) — добавь строкой в конце.
"""
    try:
        response = ask_gemini(prompt)
        header = f"📚 <b>Домашка на {DAYS_RU[tomorrow.weekday()]} ({tomorrow.strftime('%d.%m')})</b>\n\n"
        kb = tg_types.InlineKeyboardMarkup()
        kb.add(
            tg_types.InlineKeyboardButton("🔄 Обновить", callback_data="act_dz"),
            tg_types.InlineKeyboardButton("⬅️ Меню", callback_data="act_menu")
        )
        safe_edit(chat_id, msg_id, header + response.text, reply_markup=kb)
    except Exception as e:
        safe_edit(chat_id, msg_id, f"❌ <b>Ошибка ИИ:</b>\n<code>{e}</code>", reply_markup=back_kb())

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

@bot.message_handler(commands=["raspisanie", "schedule"])
def cmd_schedule(message):
    target = message.reply_to_message if message.reply_to_message else message
    status_msg = bot.reply_to(message, "📥 <b>Шаг 1/3:</b> Скачиваю файл расписания...")

    try:
        prompt = (
            "Извлеки расписание уроков ТОЛЬКО для класса 10-2 (игнорируй все остальные классы). "
            "Верни строго JSON без markdown-обертки в таком формате:\n"
            '{"days": [{"day": "Понедельник", "lessons": [{"num": "1", "time": "08:30-09:15", "subject": "Алгебра", "room": "305"}]}]}\n'
            "Если времени или кабинета нет — оставляй пустую строку \"\"."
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

        sched_json = json.loads(response.text)
        updated_str = now_local().strftime("%d.%m.%Y в %H:%M")

        safe_edit(status_msg.chat.id, status_msg.message_id, "📊 <b>Шаг 3/3:</b> Рисую таблицу расписания...")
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
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ <b>Ошибка при разборе расписания:</b>\n<code>{e}</code>")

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
Ты — умный помощник класса 10-2. Сегодня: {now_local().strftime('%d.%m.%Y')}.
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
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ Ошибка: <code>{e}</code>")

# === КНОПКИ ===
@bot.callback_query_handler(func=lambda call: True)
def handle_callbacks(call):
    bot.answer_callback_query(call.id)
    chat_id = call.message.chat.id
    msg_id = call.message.message_id

    if call.data == "act_menu":
        safe_edit(chat_id, msg_id, menu_text(), reply_markup=main_menu_kb())

    elif call.data == "act_dz":
        run_homework_flow(chat_id, msg_id)

    elif call.data == "act_sched":
        data = load_data()
        if os.path.exists(SCHED_IMG):
            with open(SCHED_IMG, "rb") as photo:
                bot.send_photo(
                    chat_id, photo,
                    caption=f"📅 <b>Актуальное расписание 10-2</b>\n<i>Обновлено: {data.get('schedule_updated', '—')}</i>",
                    message_thread_id=call.message.message_thread_id
                )
        else:
            safe_edit(
                chat_id, msg_id,
                f"📅 <b>Актуальное расписание</b>\n<i>Обновлено: {data.get('schedule_updated', '—')}</i>\n\n{data['schedule']}",
                reply_markup=back_kb()
            )

    elif call.data == "act_status":
        data = load_data()
        count = len(data["messages"])
        last_msg = data["messages"][-1]["date"] if count > 0 else "—"
        filter_status = f"Ветка <code>{TARGET_THREAD_ID}</code>" if TARGET_THREAD_ID else "Все ветки"
        text = (
            f"📊 <b>Состояние бота</b>\n\n"
            f"🟢 Статус: <b>В сети 24/7</b>\n"
            f"🎯 Отслеживание: {filter_status}\n"
            f"💬 Записей ДЗ в памяти: <b>{count} / 150</b>\n"
            f"🕒 Последняя запись: <code>{last_msg}</code>\n"
            f"📅 Расписание от: <code>{data.get('schedule_updated', '—')}</code>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif call.data == "act_help":
        text = (
            "❓ <b>Что я умею</b>\n\n"
            "• <code>/menu</code> — панель с кнопками\n"
            "• <code>/dz</code> — собрать домашку на завтра\n"
            "• <code>/raspisanie</code> — ответь на <b>.xlsx</b> или фото, чтобы получить таблицу расписания 10-2\n"
            "• <code>/ask вопрос</code> — найти что угодно в базе\n"
            "• <code>/id</code> — ID текущей ветки\n\n"
            "<i>💡 Чтобы я запомнил ДЗ, пиши через двоеточие (например: <code>алгебра: №55</code>). "
            "👀 — запомнил текст | ⚡️ — распознал фото</i>"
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

    if is_photo:
        try:
            file_info = bot.get_file(message.photo[-1].file_id)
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

    data = load_data()
    data["messages"].append({
        "date": now_local().strftime("%d.%m %H:%M"),
        "author": message.from_user.first_name or "Ученик",
        "text": text_content
    })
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
            tg_types.BotCommand("ask", "Спросить ИИ по базе ДЗ"),
            tg_types.BotCommand("raspisanie", "Обновить расписание (в ответ на .xlsx / фото)"),
            tg_types.BotCommand("id", "Узнать ID ветки"),
        ])
    except Exception:
        pass

if __name__ == "__main__":
    setup_commands()
    threading.Thread(target=run_web, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query"])
