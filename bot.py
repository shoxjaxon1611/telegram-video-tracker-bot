# bot.py
# Professional Telegram Video Tracker
# Python 3.14 + python-telegram-bot 22.7

import sqlite3
import re
from datetime import datetime
from openpyxl import Workbook
from telegram import (
    Update, ReplyKeyboardMarkup,
    InlineKeyboardButton, InlineKeyboardMarkup
)
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)

import os

TOKEN = os.getenv("8792963671:AAEw7DI7z2qIDi2wK9g3EQt79V2lc7eW3uk")
OWNER_ID = 5616163876
DEFAULT_PRICE = 130000

PROJECTS = [
    "Rolex soat",
    "Keratin",
    "Markaz",
    "Umid Lighting",
    "Dilnoza tikuvchi"
]

DB = sqlite3.connect("tracker.db", check_same_thread=False)
CUR = DB.cursor()

CUR.execute("""
CREATE TABLE IF NOT EXISTS videos(
id INTEGER PRIMARY KEY AUTOINCREMENT,
project TEXT,
filename TEXT,
file_unique_id TEXT,
price INTEGER,
created_at TEXT
)
""")
DB.commit()


def fmt(n):
    return f"{n:,}".replace(",", " ")

def owner(update):
    return update.effective_user.id == OWNER_ID

def dashboard():
    return ReplyKeyboardMarkup([
        ["📈 Oylik hisobot"],
        ["📜 Oxirgi 20 ta", "📥 Excel"],
        ["📁 Rolex soat", "📁 Keratin"],
        ["📁 Markaz", "📁 Umid Lighting"],
        ["📁 Dilnoza tikuvchi"],
    ], resize_keyboard=True)

def price_from_caption(caption):
    if not caption:
        return DEFAULT_PRICE
    nums = re.findall(r"\d+", caption.replace(" ", ""))
    return int(nums[0]) if nums else DEFAULT_PRICE

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not owner(update):
        return
    await update.message.reply_text(
        "📊 VIDEO TRACKER PRO",
        reply_markup=dashboard()
    )

def monthly_stats():
    month = datetime.now().strftime("%Y-%m")
    CUR.execute("""
    SELECT project,COUNT(*),COALESCE(SUM(price),0)
    FROM videos
    WHERE substr(created_at,1,7)=?
    GROUP BY project
    """,(month,))
    return month,CUR.fetchall()

async def monthly_report(update, context):
    month, rows = monthly_stats()

    text = f"📊 HISOBOT PANELI\n\n🗓 Oy: {month}\n\n"
    total_v = total_s = 0
    top_name = ""
    top_sum = 0

    for p,c,s in rows:
        total_v += c
        total_s += s
        if s > top_sum:
            top_sum = s
            top_name = p

        text += (
            f"📁 {p}\n"
            f"🎬 Video: {c} ta\n"
            f"💰 Tushum: {fmt(s)}\n\n"
        )

    text += (
        f"🏆 TOP LOYIHA\n{top_name}\n\n"
        f"🎬 Jami video: {total_v}\n"
        f"💵 Jami tushum: {fmt(total_s)}"
    )
    await update.message.reply_text(text)

async def history(update, context):
    CUR.execute("""
    SELECT project,filename,price,created_at
    FROM videos ORDER BY id DESC LIMIT 20
    """)
    rows = CUR.fetchall()

    text = "📜 Oxirgi 20 ta\n\n"
    for p,f,pr,d in rows:
        text += f"📁 {p}\n🎥 {f}\n💰 {fmt(pr)}\n🕒 {d}\n\n"

    await update.message.reply_text(text[:4000])

async def project_info(update, context, project):
    CUR.execute("""
    SELECT COUNT(*),COALESCE(SUM(price),0)
    FROM videos WHERE project=?
    """,(project,))
    count,total = CUR.fetchone()

    CUR.execute("""
    SELECT filename,price,created_at
    FROM videos
    WHERE project=?
    ORDER BY id DESC
    LIMIT 10
    """,(project,))

    text = (
        f"📁 {project}\n\n"
        f"🎬 Video soni: {count}\n"
        f"💰 Jami tushum: {fmt(total)}\n\n"
        f"🕒 Oxirgi 10 ta video\n\n"
    )

    for f,p,d in CUR.fetchall():
        text += f"🎥 {f}\n💰 {fmt(p)}\n🕒 {d}\n\n"

    await update.message.reply_text(text[:4000])

async def excel_report(update, context):
    wb = Workbook()

    dash = wb.active
    dash.title = "Dashboard"
    dash.append(["Loyiha","Video soni","Jami tushum"])

    total_v = total_s = 0

    for project in PROJECTS:
        CUR.execute("""
        SELECT COUNT(*),COALESCE(SUM(price),0)
        FROM videos WHERE project=?
        """,(project,))
        c,s = CUR.fetchone()
        dash.append([project,c,s])
        total_v += c
        total_s += s

    dash.append(["JAMI",total_v,total_s])

    for project in PROJECTS:
        ws = wb.create_sheet(project)
        ws.append(["Fayl","Narx","Sana"])

        CUR.execute("""
        SELECT filename,price,created_at
        FROM videos WHERE project=?
        ORDER BY id DESC
        """,(project,))

        for row in CUR.fetchall():
            ws.append(row)

    file = "hisobot.xlsx"
    wb.save(file)

    with open(file,"rb") as f:
        await update.message.reply_document(f)

async def video_received(update, context):
    if not owner(update):
        return

    if update.message.video:
        media = update.message.video
        filename = media.file_name or f"{media.file_unique_id}.mp4"
        unique_id = media.file_unique_id
    else:
        media = update.message.document
        filename = media.file_name
        unique_id = media.file_unique_id

    CUR.execute(
        "SELECT id FROM videos WHERE file_unique_id=? LIMIT 1",
        (unique_id,)
    )

    if CUR.fetchone():
        await update.message.reply_text(
            "⚠️ Bu video oldin saqlangan."
        )
        return

    context.user_data["filename"] = filename
    context.user_data["file_unique_id"] = unique_id
    context.user_data["price"] = price_from_caption(
        update.message.caption
    )

    kb = [[InlineKeyboardButton(
        x, callback_data=f"save:{x}")]
        for x in PROJECTS]

    await update.message.reply_text(
        f"🎥 {filename}\n"
        f"💰 {fmt(context.user_data['price'])}\n\n"
        "Loyihani tanlang",
        reply_markup=InlineKeyboardMarkup(kb)
    )

async def callback(update, context):
    q = update.callback_query
    await q.answer()

    if q.data.startswith("save:"):
        project = q.data.split(":",1)[1]

        CUR.execute("""
        INSERT INTO videos(
        project,filename,file_unique_id,
        price,created_at
        )
        VALUES(?,?,?,?,?)
        """,(
            project,
            context.user_data["filename"],
            context.user_data["file_unique_id"],
            context.user_data["price"],
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))
        DB.commit()

        await q.edit_message_text(
            f"✅ Saqlandi\n\n📁 {project}"
        )

async def text_buttons(update, context):
    txt = update.message.text

    if txt == "📈 Oylik hisobot":
        return await monthly_report(update, context)

    if txt == "📜 Oxirgi 20 ta":
        return await history(update, context)

    if txt == "📥 Excel":
        return await excel_report(update, context)

    if txt.startswith("📁 "):
        return await project_info(
            update,
            context,
            txt.replace("📁 ","")
        )

def main():
    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("oy", monthly_report))
    app.add_handler(CommandHandler("tarix", history))
    app.add_handler(CommandHandler("excel", excel_report))

    app.add_handler(MessageHandler(
        filters.TEXT & ~filters.COMMAND,
        text_buttons
    ))

    app.add_handler(MessageHandler(
        filters.VIDEO | filters.Document.ALL,
        video_received
    ))

    app.add_handler(CallbackQueryHandler(callback))

    app.run_polling()

if __name__ == "__main__":
    main()
