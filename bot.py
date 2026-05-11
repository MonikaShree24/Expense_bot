from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes
from openpyxl import Workbook, load_workbook
import matplotlib.pyplot as plt
import os
from datetime import datetime

# 🔑 ADD YOUR TOKEN
import os
TOKEN = os.getenv("8510794525:AAFrMp6gFvA4RvCpYO6VMvBgkoOGuoG0YtI")


FILE = "expenses.xlsx"

# ---------- INIT ----------
def init_file():
    if not os.path.exists(FILE):
        wb = Workbook()
        ws = wb.active
        ws.append(["Date", "Type", "Amount", "Category"])
        wb.save(FILE)

# ---------- SAVE ----------
def save_expense(txn_type, amount, category):
    wb = load_workbook(FILE)
    ws = wb.active
    ws.append([
        datetime.now().strftime("%Y-%m-%d"),
        txn_type,
        float(amount),
        category
    ])
    wb.save(FILE)

# ---------- SUMMARY ----------
def get_summary():
    wb = load_workbook(FILE)
    ws = wb.active

    debit, credit = 0, 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        _, txn_type, amount, _ = row
        if txn_type == "debit":
            debit += amount
        elif txn_type == "credit":
            credit += amount

    return debit, credit

# ---------- CATEGORY ----------
def get_category_summary():
    wb = load_workbook(FILE)
    ws = wb.active

    summary = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        _, txn_type, amount, category = row
        if txn_type == "debit":
            summary[category] = summary.get(category, 0) + amount

    return summary

# ---------- MONTH ----------
def get_monthly_summary():
    wb = load_workbook(FILE)
    ws = wb.active

    debit, credit = 0, 0
    now = datetime.now()

    for row in ws.iter_rows(min_row=2, values_only=True):
        date_str, txn_type, amount, _ = row
        date = datetime.strptime(date_str, "%Y-%m-%d")

        if date.month == now.month and date.year == now.year:
            if txn_type == "debit":
                debit += amount
            elif txn_type == "credit":
                credit += amount

    return debit, credit

# ---------- CHART ----------
def create_chart():
    debit, credit = get_summary()

    labels = ["Debit", "Credit"]
    values = [debit, credit]

    plt.figure()
    plt.pie(values, labels=labels, autopct='%1.1f%%')
    plt.title("Debit vs Credit")

    file = "chart.png"
    plt.savefig(file)
    plt.close()

    return file

# ---------- DELETE ----------
def delete_entry(entry_no):
    wb = load_workbook(FILE)
    ws = wb.active

    row = entry_no + 1
    if row > ws.max_row or entry_no <= 0:
        return False

    ws.delete_rows(row)
    wb.save(FILE)
    return True

# ---------- CLEAR ----------
def clear_data():
    wb = load_workbook(FILE)
    ws = wb.active
    ws.delete_rows(2, ws.max_row)
    wb.save(FILE)

# ---------- UNDO ----------
def delete_last():
    wb = load_workbook(FILE)
    ws = wb.active

    if ws.max_row > 1:
        ws.delete_rows(ws.max_row)
        wb.save(FILE)

# ---------- COMMANDS ----------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Use:\n"
        "debit 200 food\n"
        "credit 5000 salary\n\n"
        "Commands:\n"
        "/summary\n/category\n/month\n/chart\n"
        "/list\n/delete <no>\n/undo\n/clear"
    )

async def summary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    debit, credit = get_summary()
    balance = credit - debit

    await update.message.reply_text(
        f"📊 Summary\n\n💸 Debit: ₹{debit}\n💰 Credit: ₹{credit}\n📊 Balance: ₹{balance}"
    )

async def category(update: Update, context: ContextTypes.DEFAULT_TYPE):
    data = get_category_summary()
    msg = "📂 Category (Debit only):\n"
    for k, v in data.items():
        msg += f"{k}: ₹{v}\n"
    await update.message.reply_text(msg)

async def month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    debit, credit = get_monthly_summary()
    balance = credit - debit

    await update.message.reply_text(
        f"📅 Monthly\n\n💸 Debit: ₹{debit}\n💰 Credit: ₹{credit}\n📊 Balance: ₹{balance}"
    )

async def chart(update: Update, context: ContextTypes.DEFAULT_TYPE):
    file = create_chart()
    await update.message.reply_photo(photo=open(file, 'rb'))

async def list_entries(update: Update, context: ContextTypes.DEFAULT_TYPE):
    wb = load_workbook(FILE)
    ws = wb.active

    msg = "📋 Entries:\n"
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
        date, txn_type, amount, category = row
        msg += f"{i}. {txn_type} ₹{amount} ({category})\n"

    await update.message.reply_text(msg)

async def delete(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        entry_no = int(context.args[0])
        if delete_entry(entry_no):
            await update.message.reply_text(f"🗑️ Entry {entry_no} deleted")
        else:
            await update.message.reply_text("❌ Invalid number")
    except:
        await update.message.reply_text("❌ Use: /delete 2")

async def undo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    delete_last()
    await update.message.reply_text("↩️ Last entry deleted")

async def clear(update: Update, context: ContextTypes.DEFAULT_TYPE):
    clear_data()
    await update.message.reply_text("🗑️ All data cleared")

# ---------- SAFE MESSAGE HANDLER ----------
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        parts = update.message.text.split()

        if len(parts) < 3:
            raise ValueError

        txn_type = parts[0].lower()
        amount = parts[1]
        category = " ".join(parts[2:])  # supports multi-word

        if txn_type not in ["debit", "credit"]:
            raise ValueError

        save_expense(txn_type, amount, category)

        await update.message.reply_text(
            f"✅ Saved {txn_type} ₹{amount} ({category})"
        )

    except Exception as e:
        print("Error:", e)
        await update.message.reply_text("❌ Use: debit 200 food")

# ---------- MAIN ----------
init_file()

app = ApplicationBuilder().token(TOKEN).build()

app.add_handler(CommandHandler("start", start))
app.add_handler(CommandHandler("summary", summary))
app.add_handler(CommandHandler("category", category))
app.add_handler(CommandHandler("month", month))
app.add_handler(CommandHandler("chart", chart))
app.add_handler(CommandHandler("list", list_entries))
app.add_handler(CommandHandler("delete", delete))
app.add_handler(CommandHandler("undo", undo))
app.add_handler(CommandHandler("clear", clear))
app.add_handler(MessageHandler(filters.TEXT, handle_message))

print("🤖 Bot running...")
app.run_polling()