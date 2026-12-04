import os
import json
import time
import threading
from datetime import datetime, timedelta, timezone
from flask import Flask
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
MODEL = "gemini-2.5-flash"
DATA_FILE = "data.json"

DAYS_RU = [
    "Понедельник", "Вторник", "Среда",
    "Четверг", "Пятница", "Суббота", "Воскресенье"
]

def now_local():
    return datetime.now(TZ)

# === РАБОТА С БАЗОЙ ===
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

# === ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ИНТЕРФЕЙСА ===
def safe_edit(chat_id, msg_id, text, reply_markup=None):
    try:
        bot.edit_message_text(
            text, chat_id, msg_id,
            parse_mode="HTML", reply_markup=reply_markup
        )
    except Exception:
        # Если в ответе ИИ попались некорректные HTML-теги — выводим чистым текстом
        try:
            bot.edit_message_text(
                text, chat_id, msg_id,
                parse_mode=None, reply_markup=reply_markup
            )
        except Exception:
            pass

def react(message, emoji):
    try:
        bot.set_message_reaction(
            message.chat.id,
            message.message_id,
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
    day_name = DAYS_RU[now.weekday()]
    return (
        f"⚡ <b>Ассистент класса 10-2</b>\n"
        f"<i>{day_name}, {now.strftime('%d.%m.%Y • %H:%M')}</i>\n\n"
        f"<blockquote>Я молча читаю ветку с домашкой, распознаю текст с фото доски/тетрадей "
        f"и собираю всё в одну аккуратную сводку.</blockquote>\n\n"
        f"Выбери действие ниже 👇"
    )

# === ГЕНЕРАЦИЯ ДЗ ===
def run_homework_flow(chat_id, msg_id):
    data = load_data()
    if not data["messages"]:
        safe_edit(
            chat_id, msg_id,
            "📭 <b>Архив пока пуст</b>\n\nЯ еще не успел сохранить сообщения с домашкой. "
            "Как только кто-то напишет задание в ветку — я поставлю реакцию 👀 и запомню его.",
            reply_markup=back_kb()
        )
        return

    safe_edit(chat_id, msg_id, "📂 <b>Шаг 1/3:</b> Загружаю последние сообщения из архива...")
    time.sleep(0.4)

    now = now_local()
    tomorrow = now + timedelta(days=1)
    today_str = f"{now.strftime('%d.%m.%Y')} ({DAYS_RU[now.weekday()]})"
    tomorrow_str = f"{tomorrow.strftime('%d.%m.%Y')} ({DAYS_RU[tomorrow.weekday()]})"

    safe_edit(
        chat_id, msg_id,
        f"📅 <b>Шаг 2/3:</b> Сверяюсь с расписанием на <b>{DAYS_RU[tomorrow.weekday()].lower()}</b>..."
    )
    time.sleep(0.4)

    safe_edit(
        chat_id, msg_id,
        "🧠 <b>Шаг 3/3:</b> Нейросеть отсеивает флуд и собирает домашку...\n"
        "<i>Обычно это занимает 3–5 секунд.</i>"
    )

    history_text = "\n".join(
        [f"[{m['date']}] {m['author']}: {m['text']}" for m in data["messages"]]
    )

    prompt = f"""
Ты — стильный, лаконичный и умный ИИ-ассистент класса 10-2.
Сегодня: {today_str}.
Завтра: {tomorrow_str}.

Актуальное расписание класса:
{data['schedule']}

Последние сообщения из ветки «Домашка и расписание»:
{history_text}

Твоя задача:
1. Определи, какие уроки будут завтра (если завтра выходной или уроков нет по расписанию — бери ближайший учебный день и укажи его в заголовке).
2. Найди самую свежую и актуальную домашку по каждому из этих предметов.
3. Оформи ответ красиво в Telegram HTML. Используй ТОЛЬКО теги <b>, <i>, <code>, <blockquote>. Никакого Markdown (** или #) и никаких одиночных символов < или > (в математике заменяй на ≤, ≥, «меньше»).
4. Формат каждого предмета:
   🔹 <b>Предмет</b> — суть задания
   Если ничего не задавали / не скидывали:
   ▫️ <b>Предмет</b> — <i>не скидывали</i>
5. В конце добавь короткую строку-комментарий, если в чате были важные пометки (контрольная, сдать тетради, принести что-то). Если нет — ничего лишнего не пиши.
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
    bot.reply_to(
        message,
        f"🆔 <b>ID этой ветки:</b> <code>{tid}</code>\n"
        f"<i>Скопируй это число в переменную THREAD_ID на Render.</i>"
    )

@bot.message_handler(commands=["dz", "дз"])
def cmd_dz(message):
    status_msg = bot.reply_to(message, "⚡ <b>Запускаю сборку...</b>")
    run_homework_flow(status_msg.chat.id, status_msg.message_id)

@bot.message_handler(commands=["raspisanie", "schedule"])
def cmd_schedule(message):
    target = message.reply_to_message if message.reply_to_message else message
    status_msg = bot.reply_to(message, "📥 <b>Шаг 1/2:</b> Скачиваю файл расписания...")

    try:
        contents = [
            "Извлеки из этого файла/фото/текста расписание уроков для класса 10-2. "
            "Оформи его очень красиво и компактно в Telegram HTML (используй только <b> и <i>). "
            "Разбей по дням недели с эмодзи. Если в файле несколько классов — бери ТОЛЬКО 10-2."
        ]

        if target.photo:
            file_info = bot.get_file(target.photo[-1].file_id)
            downloaded = bot.download_file(file_info.file_path)
            contents.append(ai_types.Part.from_bytes(data=downloaded, mime_type="image/jpeg"))
        elif target.document:
            file_info = bot.get_file(target.document.file_id)
            downloaded = bot.download_file(file_info.file_path)
            mime = target.document.mime_type or "application/pdf"
            contents.append(ai_types.Part.from_bytes(data=downloaded, mime_type=mime))
        elif target.text and not target.text.startswith("/"):
            contents.append(target.text)
        else:
            safe_edit(
                status_msg.chat.id, status_msg.message_id,
                "⚠️ <b>Как обновить расписание:</b>\n"
                "Ответь (Reply) командой <code>/raspisanie</code> на сообщение с фоткой, PDF или текстом расписания."
            )
            return

        safe_edit(
            status_msg.chat.id, status_msg.message_id,
            "🧠 <b>Шаг 2/2:</b> Нейросеть читает расписание и ищет 10-2..."
        )
        response = client.models.generate_content(model=MODEL, contents=contents)

        data = load_data()
        data["schedule"] = response.text
        data["schedule_updated"] = now_local().strftime("%d.%m.%Y в %H:%M")
        save_data(data)

        safe_edit(
            status_msg.chat.id, status_msg.message_id,
            f"✅ <b>Расписание успешно обновлено!</b>\n\n{response.text}",
            reply_markup=back_kb()
        )
    except Exception as e:
        safe_edit(
            status_msg.chat.id, status_msg.message_id,
            f"❌ <b>Не удалось прочитать файл:</b>\n<code>{e}</code>"
        )

@bot.message_handler(commands=["ask"])
def cmd_ask(message):
    question = message.text.replace("/ask", "", 1).strip()
    if not question:
        bot.reply_to(
            message,
            "💬 <b>Напиши вопрос после команды</b>\n"
            "Например: <code>/ask когда контрольная по алгебре?</code>"
        )
        return

    status_msg = bot.reply_to(message, "🔎 <b>Ищу ответ в истории ветки и расписании...</b>")
    data = load_data()
    history_text = "\n".join(
        [f"[{m['date']}] {m['author']}: {m['text']}" for m in data["messages"]]
    )

    prompt = f"""
Ты — умный помощник класса 10-2. Сегодня: {now_local().strftime('%d.%m.%Y')}.
Ответь на вопрос ученика максимально четко и кратко, опираясь на расписание и переписку.
Используй только Telegram HTML (<b>, <i>, <code>).

Расписание:
{data['schedule']}

История сообщений:
{history_text}

Вопрос ученика: {question}
"""
    try:
        response = client.models.generate_content(model=MODEL, contents=prompt)
        safe_edit(
            status_msg.chat.id, status_msg.message_id,
            f"💡 <b>Ответ по чату:</b>\n\n{response.text}"
        )
    except Exception as e:
        safe_edit(status_msg.chat.id, status_msg.message_id, f"❌ Ошибка: <code>{e}</code>")

# === ОБРАБОТКА КНОПОК ===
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
        text = (
            f"📅 <b>Актуальное расписание</b>\n"
            f"<i>Обновлено: {data.get('schedule_updated', '—')}</i>\n\n"
            f"{data['schedule']}"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

    elif call.data == "act_status":
        data = load_data()
        count = len(data["messages"])
        last_msg = data["messages"][-1]["date"] if count > 0 else "—"
        filter_status = f"Ветка <code>{TARGET_THREAD_ID}</code>" if TARGET_THREAD_ID else "Все ветки (ID не задан)"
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
            "• <code>/menu</code> — открыть панель с кнопками\n"
            "• <code>/dz</code> — собрать домашку на завтра\n"
            "• <code>/raspisanie</code> — ответь этой командой на фото/файл, чтобы обновить расписание\n"
            "• <code>/ask вопрос</code> — найти что угодно в сообщениях ветки\n"
            "• <code>/id</code> — узнать ID текущей ветки\n\n"
            "<i>💡 Реакция 👀 на твоем сообщении значит, что я сохранил текст. "
            "Реакция ⚡️ — я распознал текст с твоей фотки.</i>"
        )
        safe_edit(chat_id, msg_id, text, reply_markup=back_kb())

# === ФОНОВОЕ ПРОСЛУШИВАНИЕ ВЕТКИ ===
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

    # Ставим аккуратную реакцию, чтобы было видно, что бот всё записал
    react(message, "⚡️" if is_photo else "👀")

# === ЗАПУСК И МИНИ-СЕРВЕР ДЛЯ RENDER ===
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
            tg_types.BotCommand("raspisanie", "Обновить расписание (в ответ на файл/фото)"),
            tg_types.BotCommand("id", "Узнать ID ветки"),
        ])
    except Exception:
        pass

if __name__ == "__main__":
    setup_commands()
    threading.Thread(target=run_web, daemon=True).start()
    bot.infinity_polling(allowed_updates=["message", "callback_query"])
