import sqlite3
from datetime import datetime, timedelta
from collections import defaultdict

import openpyxl
from openpyxl.styles import Side, Border, Font, PatternFill
from openpyxl.utils import get_column_letter

from telegram import Update, ReplyKeyboardMarkup, KeyboardButton, InputFile, ReplyKeyboardRemove
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# ================== Настройки ==================
from config import TOKEN

# ================== FSM ==================
WAITING_FOR_EXPENSE, WAITING_FOR_CATEGORY, WAITING_FOR_FILE, CONFIRM_DELETE_LAST, CONFIRM_CLEAR_ALL, SELECT_PERIOD, WAITING_FOR_CUSTOM_PERIOD = range(7)

# ================== Клавиатуры ==================
main_menu = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="➕ Добавить запись"), KeyboardButton(text="📊 Выгрузить данные")],
        [KeyboardButton(text="⚙️ Дополнительно")],
    ],
    resize_keyboard=True
)

extra_menu = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🗑 Удалить последнюю"), KeyboardButton(text="🗑❌ Удалить всю базу")],
        [KeyboardButton(text="📥 Загрузить Excel"), KeyboardButton(text="📄 Скачать шаблон")],
        [KeyboardButton(text="⬅️ Назад")]
    ],
    resize_keyboard=True
)

categories_kb = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="Основное")],
        [KeyboardButton(text="Хотелки")],
        [KeyboardButton(text="Инвестиции")]
    ],
    resize_keyboard=True
)

cancel_kb = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton("❌ Отмена")]],
    resize_keyboard=True
)


period_kb = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="Сегодня"), KeyboardButton(text="Неделя"), KeyboardButton(text="Месяц")],
        [KeyboardButton(text="Всё время"), KeyboardButton(text="Произвольный период")],
        [KeyboardButton(text="⬅️ Назад")]
    ],
    resize_keyboard=True
)

confirm_kb = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="✅ Да"), KeyboardButton(text="❌ Нет")]
    ],
    resize_keyboard=True,
    one_time_keyboard=True
)

# ================== Работа с базой ==================
def init_db():
    conn = sqlite3.connect("expenses.db")
    cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        date TEXT,
        item TEXT,
        amount REAL,
        category TEXT
    )
    """)
    conn.commit()
    conn.close()

def save_expense(user_id, date, item, amount, category):
    conn = sqlite3.connect("expenses.db")
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO expenses (user_id, date, item, amount, category) VALUES (?, ?, ?, ?, ?)",
        (user_id, date, item, amount, category)
    )
    conn.commit()
    conn.close()

def delete_last(user_id):
    conn = sqlite3.connect("expenses.db")
    cur = conn.cursor()
    cur.execute("DELETE FROM expenses WHERE id=(SELECT MAX(id) FROM expenses WHERE user_id=?)", (user_id,))
    conn.commit()
    conn.close()

def clear_all(user_id):
    conn = sqlite3.connect("expenses.db")
    cur = conn.cursor()
    cur.execute("DELETE FROM expenses WHERE user_id=?", (user_id,))
    conn.commit()
    conn.close()

def get_expenses(user_id, start_date=None, end_date=None):
    conn = sqlite3.connect("expenses.db")
    cur = conn.cursor()
    if start_date and end_date:
        cur.execute("SELECT * FROM expenses WHERE user_id=? AND date BETWEEN ? AND ?", (user_id, start_date, end_date))
    else:
        cur.execute("SELECT * FROM expenses WHERE user_id=?", (user_id,))
    rows = cur.fetchall()
    conn.close()
    return rows

# ================== Работа с Excel ==================
def create_template(filename="template.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Шаблон"
    categories = ["Основное", "Хотелки", "Инвестиции"]
    col_start = {"Основное": 1, "Хотелки": 6, "Инвестиции": 11}
    headers = ["Дата", "Товар", "Сумма", "Категория"]
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    for cat in categories:
        start_col = col_start[cat]
        ws.cell(row=1, column=start_col, value=cat).fill = header_fill
        for i, h in enumerate(headers):
            ws.cell(row=2, column=start_col + i, value=h).fill = header_fill
            widths = [12, 20, 10, 15]
            for j, w in enumerate(widths):
                ws.column_dimensions[get_column_letter(start_col + j)].width = w
    wb.save(filename)
    return filename

def export_to_excel_three_branches_colored(data, filename="report.xlsx"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Траты"

    categories = ["Основное", "Хотелки", "Инвестиции"]
    col_start = {"Основное": 1, "Хотелки": 6, "Инвестиции": 11}

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    for cat in categories:
        start_col = col_start[cat]
        ws.cell(row=1, column=start_col, value=cat).fill = header_fill
        headers = ["Дата", "Товар", "Сумма", "Категория"]
        for i, h in enumerate(headers):
            ws.cell(row=2, column=start_col + i, value=h).fill = header_fill
        widths = [12, 20, 10, 15]
        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + i)].width = w

    grouped = {cat: defaultdict(list) for cat in categories}
    for _, _, date, item, amount, category in data:
        if category in categories:
            grouped[category][date].append((item, amount, category))

    thick = Side(border_style="thick", color="000000")
    thin = Side(border_style="thin", color="000000")

    category_totals = {}
    max_row_used = 3

    for cat in categories:
        start_col = col_start[cat]
        row_num = 3
        total_amount = 0

        for date, items in sorted(grouped[cat].items()):
            start_row = row_num
            for item, amount, cat_name in items:
                ws.cell(row=row_num, column=start_col, value=date)
                ws.cell(row=row_num, column=start_col + 1, value=item)
                ws.cell(row=row_num, column=start_col + 2, value=amount)
                ws.cell(row=row_num, column=start_col + 3, value=cat_name)
                total_amount += amount
                row_num += 1

            end_row = row_num - 1
            for r in range(start_row, end_row + 1):
                for c in range(start_col, start_col + 4):
                    ws.cell(row=r, column=c).border = Border(
                        top=thick if r == start_row else thin,
                        bottom=thick if r == end_row else thin,
                        left=thick if c == start_col else thin,
                        right=thick if c == start_col + 3 else thin
                    )
            ws.cell(row=start_row, column=start_col).font = Font(bold=True)

        ws.cell(row=row_num, column=start_col + 1, value="ИТОГО")
        ws.cell(row=row_num, column=start_col + 2, value=total_amount).font = Font(bold=True)
        category_totals[cat] = total_amount
        max_row_used = max(max_row_used, row_num)

    total_col = max(col_start.values()) + 6
    ws.cell(row=1, column=total_col, value="Общий итог").fill = header_fill
    ws.column_dimensions[get_column_letter(total_col)].width = 15

    total_sum = sum(category_totals.values())
    ws.cell(row=2, column=total_col, value="Сумма").fill = header_fill
    ws.cell(row=max_row_used, column=total_col, value=total_sum).font = Font(bold=True)

    wb.save(filename)
    return filename

# ================== Хендлеры ==================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    init_db()
    await update.message.reply_text(
        "Привет! 😎\nЯ помогу понять, куда уходит твой кеш:\n"
        "➕ Записывай расходы\n"
        "📊 И смотри отчёт\n"
        ,
        reply_markup=main_menu
    )



# --- Добавление ---
async def add_expense_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
    "Введи сумму и название товара через пробел\nНапример: 350 Хлеб",
    reply_markup=cancel_kb
)

    return WAITING_FOR_EXPENSE

async def process_expense(update: Update, context: ContextTypes.DEFAULT_TYPE):
    parts = update.message.text.strip().split(maxsplit=1)
    if len(parts) < 2:
        await update.message.reply_text("⚠ Формат: сумма товар\nНапример: 350 Хлеб")
        return WAITING_FOR_EXPENSE
    try:
        amount = float(parts[0])
        item = parts[1]
    except ValueError:
        await update.message.reply_text("⚠ Первая часть должна быть числом (сумма)")
        return WAITING_FOR_EXPENSE

    context.user_data["amount"] = amount
    context.user_data["item"] = item
    await update.message.reply_text("Выберите категорию:", reply_markup=categories_kb)
    return WAITING_FOR_CATEGORY

async def process_category(update: Update, context: ContextTypes.DEFAULT_TYPE):
    category = update.message.text.strip()
    if category not in ["Основное", "Хотелки", "Инвестиции"]:
        await update.message.reply_text("⚠ Выбери категорию с кнопок ниже", reply_markup=categories_kb)
        return WAITING_FOR_CATEGORY

    amount = context.user_data["amount"]
    item = context.user_data["item"]
    date = datetime.now().strftime("%d.%m.%Y")
    save_expense(update.message.from_user.id, date, item, amount, category)
    await update.message.reply_text(f"✅ Запись добавлена:\n{date} | {item} | {amount} | {category}", reply_markup=main_menu)
    context.user_data.clear()
    return ConversationHandler.END

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Действие отменено.", reply_markup=main_menu)
    context.user_data.clear()
    return ConversationHandler.END


# --- Удаление ---
async def delete_last_msg(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Вы уверены, что хотите удалить последнюю запись?", reply_markup=confirm_kb)
    return CONFIRM_DELETE_LAST

async def confirm_delete_last(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "✅ Да":
        delete_last(update.message.from_user.id)
        await update.message.reply_text("Последняя запись удалена.", reply_markup=main_menu)
    else:
        await update.message.reply_text("Отмена.", reply_markup=main_menu)
    return ConversationHandler.END

async def clear_all_msg(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Вы уверены, что хотите удалить всю базу?", reply_markup=confirm_kb)
    return CONFIRM_CLEAR_ALL

async def confirm_clear_all(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.text == "✅ Да":
        clear_all(update.message.from_user.id)
        await update.message.reply_text("База очищена.", reply_markup=main_menu)
    else:
        await update.message.reply_text("Отмена.", reply_markup=main_menu)
    return ConversationHandler.END

# --- Экспорт ---
async def export_excel_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Выберите период для выгрузки:", reply_markup=period_kb)
    return SELECT_PERIOD

async def export_excel_period(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.message.from_user.id
    choice = update.message.text
    today = datetime.now()
    start, end = None, None

    # Обработка отмены и возврата
    if choice == "❌ Отмена" or choice == "⬅️ Назад":
        await update.message.reply_text("Возврат в главное меню.", reply_markup=main_menu)
        return ConversationHandler.END

    if choice == "Сегодня":
        start = end = today.strftime("%d.%m.%Y")
    elif choice == "Неделя":
        start = (today - timedelta(days=7)).strftime("%d.%m.%Y")
        end = today.strftime("%d.%m.%Y")
    elif choice == "Месяц":
        start = (today - timedelta(days=30)).strftime("%d.%m.%Y")
        end = today.strftime("%d.%m.%Y")
    elif choice == "Всё время":
        pass
    elif choice == "Произвольный период":
        await update.message.reply_text(
            "Введите период в формате: ДАТА_НАЧАЛА ДАТА_КОНЦА\nПример: 01.09.2025 10.09.2025",
            reply_markup=cancel_kb
        )
        return WAITING_FOR_CUSTOM_PERIOD
    else:
        await update.message.reply_text("⚠ Выберите период из меню.", reply_markup=period_kb)
        return SELECT_PERIOD

    # Получаем данные
    data = get_expenses(user_id, start, end) if start else get_expenses(user_id)
    if not data:
        await update.message.reply_text("Нет данных для выгрузки.", reply_markup=main_menu)
        return ConversationHandler.END

    # Создаем Excel
    file_path = "report.xlsx"
    export_to_excel_three_branches_colored(data, file_path)

    # Отправляем файл
    with open(file_path, "rb") as f:
        await update.message.reply_document(InputFile(f, filename="report.xlsx"), reply_markup=main_menu)
    return ConversationHandler.END



async def process_custom_period(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.message.from_user.id
    text = update.message.text.strip()
    parts = text.split()
    if len(parts) != 2:
        await update.message.reply_text("⚠ Формат некорректен. Введите в виде: ДАТА_НАЧАЛА ДАТА_КОНЦА\nПример: 01.09.2025 10.09.2025")
        return WAITING_FOR_CUSTOM_PERIOD

    start_str, end_str = parts
    try:
        datetime.strptime(start_str, "%d.%m.%Y")
        datetime.strptime(end_str, "%d.%m.%Y")
    except ValueError:
        await update.message.reply_text("⚠ Формат даты некорректен. Используйте дд.мм.гггг")
        return WAITING_FOR_CUSTOM_PERIOD

    data = get_expenses(user_id, start_str, end_str)
    if not data:
        await update.message.reply_text("Нет данных для выбранного периода.", reply_markup=main_menu)
        return ConversationHandler.END

    file_path = "report.xlsx"
    export_to_excel_three_branches_colored(data, file_path)
    with open(file_path, "rb") as f:
        await update.message.reply_document(InputFile(f, filename="report.xlsx"), reply_markup=main_menu)
    return ConversationHandler.END

# --- Остальное ---
async def template(update: Update, context: ContextTypes.DEFAULT_TYPE):
    file_path = "template.xlsx"
    create_template(file_path)
    with open(file_path, "rb") as f:
        await update.message.reply_document(InputFile(f, filename="template.xlsx"))

async def extra(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Дополнительные функции:", reply_markup=extra_menu)

async def back_to_main(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Главное меню:", reply_markup=main_menu)

# ================== Конвертация Excel в базу ==================
async def upload_excel_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📥 Отправьте мне Excel-файл для загрузки в формате:\n"
    "Дата | Товар | Сумма | Категория\n"
    "(Нажмите '📄 Скачать шаблон', заполните его и отправьте мне)"
    )
    return WAITING_FOR_FILE

async def process_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message.document:
        await update.message.reply_text("⚠ Пожалуйста, отправьте файл Excel.")
        return WAITING_FOR_FILE

    file = await update.message.document.get_file()
    temp_file = "uploaded.xlsx"
    await file.download_to_drive(temp_file)

    wb = openpyxl.load_workbook(temp_file)
    ws = wb.active

    count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 4:
            continue
        date, item, amount, category = row[:4]
        if not all([date, item, amount, category]):
            continue
        try:
            amount = float(amount)
        except:
            continue
        if category not in ["Основное", "Хотелки", "Инвестиции"]:
            continue
        save_expense(update.message.from_user.id, date, item, amount, category)
        count += 1

    await update.message.reply_text(f"✅ Импортировано {count} записей.", reply_markup=main_menu)
    return ConversationHandler.END

# ================== Запуск ==================
def main():
    init_db()
    app = Application.builder().token(TOKEN).build()

    # --- Добавление записи ---
    expense_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & filters.Regex("^➕ Добавить запись$"), add_expense_start)],
        states={
            WAITING_FOR_EXPENSE: [
                MessageHandler(filters.Regex("^❌ Отмена$"), cancel),
                MessageHandler(filters.TEXT & ~filters.COMMAND, process_expense)
            ],
            WAITING_FOR_CATEGORY: [
                MessageHandler(filters.Regex("^❌ Отмена$"), cancel),
                MessageHandler(filters.TEXT & ~filters.COMMAND, process_category)
            ],
        },
        fallbacks=[]
    )

    # --- Загрузка Excel ---
    excel_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & filters.Regex("^📥 Загрузить Excel$"), upload_excel_start)],
        states={
            WAITING_FOR_FILE: [
                MessageHandler(filters.Regex("^❌ Отмена$"), cancel),
                MessageHandler(filters.Document.ALL, process_excel)
            ],
        },
        fallbacks=[]
    )

    # --- Удаление последней записи ---
    delete_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & filters.Regex("^🗑 Удалить последнюю$"), delete_last_msg)],
        states={
            CONFIRM_DELETE_LAST: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_delete_last)],
        },
        fallbacks=[],
    )

    # --- Очистка базы ---
    clear_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & filters.Regex("^🗑❌ Удалить всю базу$"), clear_all_msg)],
        states={
            CONFIRM_CLEAR_ALL: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_clear_all)],
        },
        fallbacks=[],
    )

    # --- Выгрузка Excel ---
    export_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.TEXT & filters.Regex("^📊 Выгрузить данные$"), export_excel_start)],
        states={
            SELECT_PERIOD: [MessageHandler(filters.TEXT & ~filters.COMMAND, export_excel_period)],
            WAITING_FOR_CUSTOM_PERIOD: [
                MessageHandler(filters.Regex("^❌ Отмена$"), cancel),
                MessageHandler(filters.TEXT & ~filters.COMMAND, process_custom_period)
            ],
        },
        fallbacks=[]
    )

    # --- Добавляем все обработчики ---
    app.add_handler(CommandHandler("start", start))
    app.add_handler(expense_conv)
    app.add_handler(excel_conv)
    app.add_handler(delete_conv)
    app.add_handler(clear_conv)
    app.add_handler(export_conv)
    app.add_handler(MessageHandler(filters.TEXT & filters.Regex("^📄 Скачать шаблон$"), template))
    app.add_handler(MessageHandler(filters.TEXT & filters.Regex("^⚙️ Дополнительно$"), extra))
    app.add_handler(MessageHandler(filters.TEXT & filters.Regex("^⬅️ Назад$"), back_to_main))

    app.run_polling()


if __name__ == "__main__":
    main()
