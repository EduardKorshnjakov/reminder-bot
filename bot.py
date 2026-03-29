import os
import json
import logging
from datetime import datetime
from telegram import Update
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    filters, ContextTypes
)
from apscheduler.schedulers.background import BackgroundScheduler
import openpyxl
import pytz
import urllib.request

# ──────────────────────────────────────────────
# Конфігурація — заміни на своє
# ──────────────────────────────────────────────
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_TOKEN", "ВАШ_ТОКЕН_ВІД_BOTFATHER")
TIMEZONE       = "Europe/Kyiv"

REMINDERS_FILE = "reminders.json"
UPLOADS_DIR    = "uploads"

os.makedirs(UPLOADS_DIR, exist_ok=True)

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(message)s",
    level=logging.INFO
)
log = logging.getLogger(__name__)


# ──────────────────────────────────────────────
# Зберігання нагадувань (JSON файл)
# Структура: { "chat_id": [ {"date": "17.04.2026", "text": "..."}, ... ] }
# ──────────────────────────────────────────────
def load_reminders() -> dict:
    if os.path.exists(REMINDERS_FILE):
        with open(REMINDERS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_reminders(data: dict):
    with open(REMINDERS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ──────────────────────────────────────────────
# Парсинг Excel
# Колонка A — дата, Колонка B — текст
# ──────────────────────────────────────────────
def parse_excel(path: str) -> list[dict]:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    reminders = []

    for row in ws.iter_rows(min_row=1, values_only=True):
        date_val = row[0]
        text_val = row[1] if len(row) > 1 else None

        if date_val is None:
            continue

        # Excel може зберегти дату як datetime-об'єкт
        if isinstance(date_val, datetime):
            date_str = date_val.strftime("%d.%m.%Y")
        else:
            date_str = str(date_val).strip()

        # Пропускаємо заголовок (якщо перший символ не цифра)
        if not date_str or not date_str[0].isdigit():
            continue

        # Приймаємо різні формати дат
        parsed = False
        for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                dt = datetime.strptime(date_str, fmt)
                date_str = dt.strftime("%d.%m.%Y")
                parsed = True
                break
            except ValueError:
                continue

        if not parsed:
            log.warning("Не вдалося розпарсити дату: %s — пропускаємо", date_str)
            continue

        text = str(text_val).strip() if text_val else "(без тексту)"
        reminders.append({"date": date_str, "text": text})

    return reminders


# ──────────────────────────────────────────────
# Планувальник — перевіряє щогодини
# ──────────────────────────────────────────────
def check_and_send_reminders(app):
    tz = pytz.timezone(TIMEZONE)
    today = datetime.now(tz).strftime("%d.%m.%Y")
    log.info("Перевіряю нагадування на %s", today)

    data = load_reminders()
    updated = False

    for chat_id, items in data.items():
        to_send = [r for r in items if r["date"] == today]

        for reminder in to_send:
            msg = f"🔔 Нагадування на сьогодні ({today}):\n\n{reminder['text']}"
            try:
                import asyncio
                asyncio.run(app.bot.send_message(chat_id=int(chat_id), text=msg))
                log.info("Надіслано нагадування: chat=%s | %s", chat_id, reminder["text"])
            except Exception as e:
                log.error("Помилка надсилання для %s: %s", chat_id, e)

        # Видаляємо відправлені
        remaining = [r for r in items if r["date"] != today]
        if len(remaining) != len(items):
            data[chat_id] = remaining
            updated = True

    if updated:
        save_reminders(data)


# ──────────────────────────────────────────────
# Команди бота
# ──────────────────────────────────────────────
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Привіт! Я бот-нагадувальник.\n\n"
        "📎 Надішли мені Excel-файл (.xlsx) з нагадуваннями.\n\n"
        "Формат таблиці:\n"
        "  Колонка A — дата  (наприклад: 17.04.2026)\n"
        "  Колонка B — текст (наприклад: треба покакать)\n\n"
        "У потрібний день я нагадаю! 🎯\n\n"
        "Команди:\n"
        "/list  — переглянути нагадування\n"
        "/clear — видалити всі нагадування"
    )


async def cmd_list(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    data = load_reminders()
    items = data.get(chat_id, [])

    if not items:
        await update.message.reply_text("📭 У тебе немає активних нагадувань.")
        return

    def sort_key(r):
        try:
            return datetime.strptime(r["date"], "%d.%m.%Y")
        except ValueError:
            return datetime.max

    items_sorted = sorted(items, key=sort_key)
    lines = [f"📋 Твої нагадування ({len(items_sorted)}):\n"]
    for r in items_sorted:
        lines.append(f"📅 {r['date']} — {r['text']}")

    await update.message.reply_text("\n".join(lines))


async def cmd_clear(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    data = load_reminders()
    count = len(data.get(chat_id, []))
    data[chat_id] = []
    save_reminders(data)
    await update.message.reply_text(f"🗑️ Видалено {count} нагадувань.")


# ──────────────────────────────────────────────
# Обробка файлу (.xlsx)
# ──────────────────────────────────────────────
async def handle_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    doc = update.message.document

    if not doc.file_name.lower().endswith(".xlsx"):
        await update.message.reply_text(
            "❌ Підтримуються тільки файли .xlsx\n"
            "Спробуй ще раз!"
        )
        return

    await update.message.reply_text("⏳ Завантажую файл...")

    # Скачуємо файл
    save_path = os.path.join(UPLOADS_DIR, f"{chat_id}_{doc.file_name}")
    try:
        file = await ctx.bot.get_file(doc.file_id)
        await file.download_to_drive(save_path)
    except Exception as e:
        log.error("Помилка завантаження: %s", e)
        await update.message.reply_text("❌ Не вдалося завантажити файл. Спробуй ще раз.")
        return

    # Парсимо
    try:
        reminders = parse_excel(save_path)
    except Exception as e:
        log.error("Помилка парсингу: %s", e)
        await update.message.reply_text(f"❌ Помилка читання файлу:\n{e}")
        return
    finally:
        if os.path.exists(save_path):
            os.remove(save_path)

    if not reminders:
        await update.message.reply_text(
            "⚠️ У файлі не знайдено жодного нагадування.\n"
            "Перевір формат: Колонка A = дата, Колонка B = текст."
        )
        return

    # Зберігаємо
    data = load_reminders()
    existing = data.get(chat_id, [])
    existing.extend(reminders)
    data[chat_id] = existing
    save_reminders(data)

    # Показуємо превью
    preview = "\n".join(
        f"  📅 {r['date']} — {r['text']}" for r in reminders[:5]
    )
    if len(reminders) > 5:
        preview += f"\n  ...і ще {len(reminders) - 5}"

    await update.message.reply_text(
        f"✅ Завантажено {len(reminders)} нагадувань!\n\n{preview}"
    )


# ──────────────────────────────────────────────
# Запуск
# ──────────────────────────────────────────────
def main():
    app = Application.builder().token(TELEGRAM_TOKEN).build()

    # Команди
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("list",  cmd_list))
    app.add_handler(CommandHandler("clear", cmd_clear))

    # Файли
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))

    # Планувальник
    scheduler = BackgroundScheduler(timezone=TIMEZONE)
    scheduler.add_job(
        check_and_send_reminders,
        "cron",
        hour="*",
        minute=0,
        args=[app]
    )
    scheduler.start()
    log.info("Планувальник запущено — перевірка щогодини")

    # Запуск бота (polling — не потрібен сервер з HTTPS!)
    log.info("Бот запущено!")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
