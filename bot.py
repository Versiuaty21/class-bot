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
        "title": load(bold, 38),
        "subtitle": load(reg, 20),
        "day": load(bold, 24),
        "subj": load(bold, 19),
        "meta": load(reg, 16),
        "room": load(bold, 16),
    }

# === ГЕНЕРАЦИЯ КАРТИНКИ РАСПИСАНИЯ (СВЕТЛАЯ ТЕМА) ===
def render_schedule_image(schedule_json, updated_str):
    days = schedule_json.get("days", [])
    if not days:
        return None

    fonts = get_fonts()

    BG = "#F3F6FA"
    CARD_BG = "#FFFFFF"
    BORDER = "#E2E8F0"
    TEXT_DARK = "#0F172A"
    TEXT_MUTED = "#64748B"
    ACCENT = "#2563EB"
    PILL_BG = "#EFF6FF"
    PILL_TEXT = "#1D4ED8"
    LINE = "#F1F5F9"

    cols = 2 if len(days) > 1 else 1
    card_w = 560
    gap = 28
    pad_x = 40
    header_h = 125
    row_h = 54
    card_head_h = 58
    card_pad_b = 18

    width = pad_x * 2 + card_w * cols + gap * (cols - 1)

    col_heights = [0] * cols
    placements = []
    for d in days:
        lessons = d.get("lessons", [])
        h = card_head_h + max(1, len(lessons)) * row_h + card_pad_b
        col_idx = col_heights.index(min(col_heights))
        placements.append((col_idx, col_heights[col_idx], h, d))
        col_heights[col_idx] += h + gap

    height = header_h + max(col_heights) + 30
    img = Image.new("RGB", (width, height), BG)
    draw = ImageDraw.Draw(img)

    draw.text((pad_x, 32), "Расписание • 10-2", font=fonts["title"], fill=TEXT_DARK)
    draw.text((pad_x, 82), f"Обновлено: {updated_str}", font=fonts["subtitle"], fill=TEXT_MUTED)

    for col_idx, y_off, card_h, d in placements:
        x = pad_x + col_idx * (card_w + gap)
        y = header_h + y_off

        draw.rounded_rectangle(
            [x, y, x + card_w, y + card_h],
            radius=18, fill=CARD_BG, outline=BORDER, width=2
        )

        day_title = d.get("day", "День")
        draw.text((x + 24, y + 16), day_title, font=fonts["day"], fill=ACCENT)
        draw.line([(x + 20, y + card_head_h - 4), (x + card_w - 20, y + card_head_h - 4)], fill=LINE, width=2)

        lessons = d.get("lessons", [])
        if not lessons:
            draw.text((x + 24, y + card_head_h + 14), "Уроков нет", font=fonts["meta"], fill=TEXT_MUTED)
            continue

        for i, les in enumerate(lessons):
            ry = y + card_head_h + i * row_h
            num = str(les.get("num", i + 1)).strip()
            subj = str(les.get("subject", "—")).strip()
            t_str = str(les.get("time", "")).strip()
            room = str(les.get("room", "")).strip()

            if len(subj) > 32:
                subj = subj[:31] + "…"

            draw.text((x + 24, ry + 8), f"{num}.", font=fonts["subj"], fill=TEXT_MUTED)
            draw.text((x + 58, ry + 8), subj, font=fonts["subj"], fill=TEXT_DARK)

            if t_str:
                draw.text((x + 58, ry + 32), t_str, font=fonts["meta"], fill=TEXT_MUTED)

            if room and room not in ("-", "—", "None", "null"):
                room_label = f"каб. {room}" if room.isdigit() else room
                bbox = draw.textbbox((0, 0), room_label, font=fonts["room"])
                rw = bbox[2] - bbox[0]
                pw = rw + 22
                px = x + card_w - 24 - pw
                py = ry + 13
                draw.rounded_rectangle([px, py, px + pw, py + 28], radius=8, fill=PILL_BG)
                draw.text((px + 11, py + 5), room_label, font=fonts["room"], fill=PILL_TEXT)

            if i < len(lessons) - 1:
                draw.line([(x + 24, ry + row_h - 1), (x + card_w - 24, ry + row_h - 1)], fill=LINE, width=1)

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
        f"<blockquote>Я читаю ветку с домашкой, распознаю фото тетрадей и доски, "
        f"а из школьного Excel сам делаю картинку с расписанием 10-2.</blockquote>\n\n"
        f"Выбери действие ниже 👇"
    )

# === СБОРКА ДЗ ===
def run_homework_flow(chat_id, msg_id):
    data = load_data()
    if not data["messages"]:
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Архив пока пуст</b>\n\nКак только кто-то скинет домашку в ветку — я поставлю реакцию 👀 и запомню её.",
            reply_markup=back_kb()
        )
        return

    safe_edit(chat_id, msg_id, "📂 <b>Шаг 1/3:</b> Открываю архив сообщений...")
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
Ты — лаконичный и стильный ИИ-ассистент класса 10-2.
Сегодня: {today_str}. Завтра: {tomorrow_str}.

Актуальное расписание класса:
{data['schedule']}

Сообщения из ветки «Домашка и расписание»:
{history_text}

Задача:
1. Определи уроки на завтра (если завтра выходной — бери ближайший учебный день и укажи его).
2. Найди самую свежую домашку по каждому предмету.
3. Оформи в Telegram HTML (ТОЛЬКО <b>, <i>, <code>, <blockquote>, без Markdown и без одиночных < >).
4. Формат:
   🔹 <b>Предмет</b> — задание
   Если нет ДЗ:
   ▫️ <b>Предмет</b> — <i>не скидывали</i>
5. Если есть важные пометки (контрольная, сдать тетради) — добавь строкой в конце.
"""
    try:
        response = client.models.generate_content(model=MODEL, contents=prompt)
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
        response = client.models.generate_content(
            model=MODEL,
            contents=contents,
            config=ai_types.GenerateContentConfig(response_mime_type="application/json")
        )

        sched_json = json.loads(response.text)
        updated_str = now_local().strftime("%d.%m.%Y в %H:%M")

        safe_edit(status_msg.chat.id, status_msg.message_id, "🎨 <b>Шаг 3/3:</b> Рисую светлую карточку расписания...")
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
    question = message.text.replace("/ask", "", 1).strip()
    if not question:
        bot.reply_to(message, "💬 Напиши вопрос после команды, например: <code>/ask когда контрольная?</code>")
        return

    status_msg = bot.reply_to(message, "🔎 <b>Ищу ответ в истории ветки и расписании...</b>")
    data = load_data()
    history_text = "\n".join([f"[{m['date']}] {m['author']}: {m['text']}" for m in data["messages"]])

    prompt = f"""
Ты — умный помощник класса 10-2. Сегодня: {now_local().strftime('%d.%m.%Y')}.
Ответь кратко и четко (Telegram HTML: <b>, <i>, <code>).

Расписание:
{data['schedule']}

История сообщений:
{history_text}

Вопрос: {question}
"""
    try:
        response = client.models.generate_content(model=MODEL, contents=prompt)
        safe_edit(status_msg.chat.id, status_msg.message_id, f"💡 <b>Ответ по чату:</b>\n\n{response.text}")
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
            f"💬 Сообщений в памяти: <b>{count} / 150</b>\n"
            f"🕒 Последняя запись: <code>{last_msg}</code>\n"
            f"📅 Расписание от: <code>{data.get('schedule_updated', '—')}</code>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif call.data == "act_help":
        text = (
            "❓ <b>Что я умею</b>\n\n"
            "• <code>/menu</code> — панель с кнопками\n"
            "• <code>/dz</code> — собрать домашку на завтра\n"
            "• <code>/raspisanie</code> — ответь на <b>.xlsx</b> или фото, чтобы получить картинку расписания 10-2\n"
            "• <code>/ask вопрос</code> — найти что угодно в чате\n"
            "• <code>/id</code> — ID текущей ветки\n\n"
            "<i>👀 — запомнил текст | ⚡️ — распознал фото</i>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

# === ПРОСЛУШИВАНИЕ ВЕТКИ ===
@bot.message_handler(content_types=["text", "photo"])
def log_messages(message):
    if TARGET_THREAD_ID and str(message.message_thread_id) != str(TARGET_THREAD_ID):
        return
    if message.text and message.text.startswith("/"):
        return

    text_content = message.text or message.caption or ""
    is_photo = False

    if message.photo:
        is_photo = True
        try:
            file_info = bot.get_file(message.photo[-1].file_id)
            downloaded = bot.download_file(file_info.file_path)
            resp = client.models.generate_content(
                model=MODEL,
                contents=[
                    "Кратко и точно перепиши домашнее задание с этого фото (предмет, номера, страницы, суть). Без воды.",
                    ai_types.Part.from_bytes(data=downloaded, mime_type="image/jpeg")
                ]
            )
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
            tg_types.BotCommand("ask", "Спросить ИИ по истории чата"),
            tg_types.BotCommand("raspisanie", "Обновить расписание (в ответ на .xlsx / фото)"),
            tg_types.BotCommand("id", "Узнать ID ветки"),
        ])
    except Exception:
        pass

if __name__ == "__main__":
    setup_commands()
    threading.Thread(target=run_web, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query"])
