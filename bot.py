import telebot
from telebot.types import ReplyKeyboardMarkup, KeyboardButton
from datetime import datetime
import gspread
from google.oauth2.service_account import Credentials
import schedule
import time
import threading

# ─── الإعدادات ───────────────────────────────────────────────────────────────
BOT_TOKEN = "8628066766:AAF63X31v3U8zC9AWD8u5XFB7dg_P1M0VPE"
SHEET_ID = "1cmbeVBV2muxuRWy--HGXfx05UB_CaF-14xfdCI0n0xE"
CREDENTIALS_FILE = "credentials.json"

# ─── الاتصال بجوجل شيتس ──────────────────────────────────────────────────────
SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
gc = gspread.authorize(creds)
sh = gc.open_by_key(SHEET_ID)
ws = sh.sheet1

# ─── شيت المكلفين ────────────────────────────────────────────────────────────
def get_assignees_sheet():
    try:
        return sh.worksheet("المكلفون")
    except:
        sheet = sh.add_worksheet(title="المكلفون", rows=100, cols=3)
        sheet.append_row(["اسم المكلف", "Telegram ID", "تاريخ التسجيل"])
        sheet.format("A1:C1", {
            "backgroundColor": {"red": 0.12, "green": 0.31, "blue": 0.47},
            "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
            "horizontalAlignment": "CENTER"
        })
        return sheet

# ─── الأعمدة ─────────────────────────────────────────────────────────────────
COLUMNS = ["المعرّف", "اسم العميل", "اسم المكلف", "وصف المهمة", "حالة المهمة", "الإجراء المطلوب", "تاريخ الإدخال", "تاريخ إنجاز المهمة"]
COMPLETED_STATUSES = ["مكتمل", "مكتملة", "منجزة"]

def init_sheet():
    existing = ws.row_values(1)
    if existing != COLUMNS:
        ws.clear()
        ws.append_row(COLUMNS)
        ws.format("A1:H1", {
            "backgroundColor": {"red": 0.12, "green": 0.31, "blue": 0.47},
            "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
            "horizontalAlignment": "CENTER"
        })
    get_assignees_sheet()

CREATE_QUESTIONS = [
    ("اسم العميل",         "✏️ أدخل <b>اسم العميل</b>:"),
    ("اسم المكلف",         "✏️ أدخل <b>اسم المكلف</b>:"),
    ("وصف المهمة",         "✏️ أدخل <b>وصف المهمة</b>:"),
    ("حالة المهمة",        "✏️ أدخل <b>حالة المهمة</b>:\n(مثال: جديدة / قيد التنفيذ / مكتملة / معلّقة)"),
    ("الإجراء المطلوب",   "✏️ أدخل <b>الإجراء المطلوب</b>:"),
    ("تاريخ إنجاز المهمة","📅 أدخل <b>تاريخ إنجاز المهمة</b>:\n(مثال: 2025-12-31)"),
]

UPDATABLE_FIELDS = ["اسم العميل", "اسم المكلف", "وصف المهمة", "حالة المهمة", "الإجراء المطلوب", "تاريخ إنجاز المهمة"]

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")
user_sessions = {}

# ─── دوال الشيت ───────────────────────────────────────────────────────────────
def get_next_id():
    all_rows = ws.get_all_values()
    return len(all_rows)

def add_task(data):
    task_id = get_next_id()
    row = [
        task_id,
        data.get("اسم العميل", ""),
        data.get("اسم المكلف", ""),
        data.get("وصف المهمة", ""),
        data.get("حالة المهمة", ""),
        data.get("الإجراء المطلوب", ""),
        datetime.now().strftime("%Y-%m-%d %H:%M"),
        data.get("تاريخ إنجاز المهمة", ""),
    ]
    ws.append_row(row)
    return task_id

def get_task(task_id):
    all_rows = ws.get_all_values()
    for row in all_rows[1:]:
        if row and str(row[0]) == str(task_id):
            return dict(zip(COLUMNS, row))
    return None

def update_task(task_id, field, value):
    if field not in COLUMNS:
        return False
    col_index = COLUMNS.index(field) + 1
    all_rows = ws.get_all_values()
    for i, row in enumerate(all_rows[1:], start=2):
        if row and str(row[0]) == str(task_id):
            ws.update_cell(i, col_index, value)
            return True
    return False

def get_tasks_by_assignee(name):
    all_rows = ws.get_all_values()
    results = []
    for row in all_rows[1:]:
        if row and len(row) >= 3 and row[2].strip() == name.strip():
            results.append(dict(zip(COLUMNS, row)))
    return results

def register_assignee(name, telegram_id):
    sheet = get_assignees_sheet()
    all_rows = sheet.get_all_values()
    # تحديث إذا موجود مسبقاً
    for i, row in enumerate(all_rows[1:], start=2):
        if row and str(row[0]).strip() == name.strip():
            sheet.update_cell(i, 2, str(telegram_id))
            return
    # إضافة جديد
    sheet.append_row([name, str(telegram_id), datetime.now().strftime("%Y-%m-%d %H:%M")])

def get_all_assignees():
    sheet = get_assignees_sheet()
    all_rows = sheet.get_all_values()
    assignees = {}
    for row in all_rows[1:]:
        if row and len(row) >= 2 and row[0] and row[1]:
            assignees[row[0].strip()] = row[1].strip()
    return assignees  # { "اسم المكلف": "telegram_id" }

# ─── التذكيرات ────────────────────────────────────────────────────────────────
def send_reminders():
    print("⏰ جاري فحص المهام المتأخرة...")
    today = datetime.now().date()
    all_rows = ws.get_all_values()
    assignees = get_all_assignees()

    for row in all_rows[1:]:
        if not row or len(row) < 8:
            continue
        task = dict(zip(COLUMNS, row))
        status = task.get("حالة المهمة", "").strip()
        due_date_str = task.get("تاريخ إنجاز المهمة", "").strip()
        assignee_name = task.get("اسم المكلف", "").strip()

        # تخطي المهام المكتملة
        if status in COMPLETED_STATUSES:
            continue

        # تخطي المهام بدون تاريخ
        if not due_date_str:
            continue

        # التحقق من التاريخ
        try:
            due_date = datetime.strptime(due_date_str, "%Y-%m-%d").date()
        except:
            try:
                due_date = datetime.strptime(due_date_str, "%Y-%m-%d %H:%M").date()
            except:
                continue

        if due_date < today:
            days_overdue = (today - due_date).days
            telegram_id = assignees.get(assignee_name)
            if telegram_id:
                try:
                    bot.send_message(
                        int(telegram_id),
                        f"⚠️ <b>تنبيه! مهمة متأخرة</b>\n\n"
                        f"🆔 رقم المهمة: <b>{task.get('المعرّف', '')}</b>\n"
                        f"👤 العميل: <b>{task.get('اسم العميل', '')}</b>\n"
                        f"📝 وصف المهمة: <b>{task.get('وصف المهمة', '')}</b>\n"
                        f"📌 الحالة: <b>{status}</b>\n"
                        f"📅 تاريخ الإنجاز المطلوب: <b>{due_date_str}</b>\n"
                        f"⏳ متأخرة بـ <b>{days_overdue}</b> يوم"
                    )
                    print(f"✅ تم إرسال تذكير لـ {assignee_name}")
                except Exception as e:
                    print(f"❌ فشل إرسال تذكير لـ {assignee_name}: {e}")
            else:
                print(f"⚠️ {assignee_name} غير مسجل في البوت")

def schedule_reminders():
    schedule.every().day.at("09:00").do(send_reminders)
    while True:
        schedule.run_pending()
        time.sleep(60)

# ─── لوحات المفاتيح ───────────────────────────────────────────────────────────
def main_kb():
    kb = ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    kb.add(KeyboardButton("➕ إنشاء مهمة"), KeyboardButton("✏️ تحديث مهمة"))
    kb.add(KeyboardButton("📋 مهامي"), KeyboardButton("✅ تسجيل اسمي"))
    return kb

def cancel_kb():
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add(KeyboardButton("❌ إلغاء"))
    return kb

def fields_kb():
    kb = ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    for f in UPDATABLE_FIELDS:
        kb.add(KeyboardButton(f))
    kb.add(KeyboardButton("❌ إلغاء"))
    return kb

def task_summary(data):
    lines = ["📋 <b>تفاصيل المهمة:</b>\n"]
    for col in COLUMNS:
        val = data.get(col, "—") or "—"
        lines.append(f"• <b>{col}:</b> {val}")
    return "\n".join(lines)

# ─── المعالجات ────────────────────────────────────────────────────────────────
@bot.message_handler(commands=["start", "help"])
def handle_start(message):
    user_sessions.pop(message.from_user.id, None)
    bot.send_message(message.chat.id,
        "👋 <b>أهلاً! أنا بوت إدارة المهام.</b>\n\nاختر ما تريد فعله:",
        reply_markup=main_kb())

@bot.message_handler(func=lambda m: m.text == "❌ إلغاء")
def handle_cancel(message):
    user_sessions.pop(message.from_user.id, None)
    bot.send_message(message.chat.id, "✅ تم الإلغاء.", reply_markup=main_kb())

@bot.message_handler(func=lambda m: m.text == "➕ إنشاء مهمة")
def start_create(message):
    uid = message.from_user.id
    user_sessions[uid] = {"mode": "create", "step": 0, "data": {}}
    bot.send_message(message.chat.id, CREATE_QUESTIONS[0][1], reply_markup=cancel_kb())

@bot.message_handler(func=lambda m: m.text == "✏️ تحديث مهمة")
def start_update(message):
    uid = message.from_user.id
    user_sessions[uid] = {"mode": "update", "step": "ask_id", "data": {}}
    bot.send_message(message.chat.id,
        "🔢 أدخل <b>رقم المهمة (ID)</b> التي تريد تحديثها:",
        reply_markup=cancel_kb())

@bot.message_handler(func=lambda m: m.text == "📋 مهامي")
def start_my_tasks(message):
    uid = message.from_user.id
    user_sessions[uid] = {"mode": "my_tasks", "step": "ask_name", "data": {}}
    bot.send_message(message.chat.id,
        "👤 أدخل <b>اسم المكلف</b> للبحث عن مهامه:",
        reply_markup=cancel_kb())

@bot.message_handler(func=lambda m: m.text == "✅ تسجيل اسمي")
def start_register(message):
    uid = message.from_user.id
    user_sessions[uid] = {"mode": "register", "step": "ask_name", "data": {}}
    bot.send_message(message.chat.id,
        "👤 أدخل <b>اسمك</b> كما هو مسجل في جدول المهام تماماً:",
        reply_markup=cancel_kb())

@bot.message_handler(func=lambda m: True, content_types=["text"])
def handle_message(message):
    uid = message.from_user.id
    text = message.text.strip()
    session = user_sessions.get(uid)

    if not session:
        bot.send_message(message.chat.id, "اضغط /start للبدء.", reply_markup=main_kb())
        return

    # ── وضع الإنشاء ──
    if session["mode"] == "create":
        step = session["step"]
        field, _ = CREATE_QUESTIONS[step]
        session["data"][field] = text
        session["step"] += 1

        if session["step"] < len(CREATE_QUESTIONS):
            bot.send_message(message.chat.id, CREATE_QUESTIONS[session["step"]][1], reply_markup=cancel_kb())
        else:
            task_id = add_task(session["data"])
            full_data = {
                **session["data"],
                "المعرّف": task_id,
                "تاريخ الإدخال": datetime.now().strftime("%Y-%m-%d %H:%M")
            }
            user_sessions.pop(uid, None)
            bot.send_message(message.chat.id,
                f"✅ <b>تم إنشاء المهمة بنجاح!</b>\n🆔 رقم المهمة: <b>{task_id}</b>\n\n{task_summary(full_data)}",
                reply_markup=main_kb())

    # ── وضع التحديث ──
    elif session["mode"] == "update":
        step = session["step"]

        if step == "ask_id":
            if not text.isdigit():
                bot.send_message(message.chat.id, "⚠️ أدخل رقماً صحيحاً فقط.", reply_markup=cancel_kb())
                return
            task = get_task(int(text))
            if not task:
                bot.send_message(message.chat.id,
                    f"❌ لا توجد مهمة برقم <b>{text}</b>. تحقق وحاول مجدداً.",
                    reply_markup=cancel_kb())
                return
            session["data"]["task_id"] = int(text)
            session["data"]["task"] = task
            session["step"] = "ask_field"
            bot.send_message(message.chat.id,
                f"📌 المهمة الموجودة:\n\n{task_summary(task)}\n\n<b>ماذا تريد تحديثه؟</b>",
                reply_markup=fields_kb())

        elif step == "ask_field":
            if text not in UPDATABLE_FIELDS:
                bot.send_message(message.chat.id, "⚠️ اختر حقلاً من القائمة.", reply_markup=fields_kb())
                return
            session["data"]["field"] = text
            session["step"] = "ask_value"
            current = session["data"]["task"].get(text, "—") or "—"
            bot.send_message(message.chat.id,
                f"القيمة الحالية لـ <b>{text}</b>: <i>{current}</i>\n\n✏️ أدخل القيمة الجديدة:",
                reply_markup=cancel_kb())

        elif step == "ask_value":
            field = session["data"]["field"]
            task_id = session["data"]["task_id"]
            success = update_task(task_id, field, text)
            user_sessions.pop(uid, None)
            if success:
                bot.send_message(message.chat.id,
                    f"✅ <b>تم التحديث بنجاح!</b>\n\n🆔 رقم المهمة: <b>{task_id}</b>\n"
                    f"📝 الحقل: <b>{field}</b>\n🔄 القيمة الجديدة: <b>{text}</b>",
                    reply_markup=main_kb())
            else:
                bot.send_message(message.chat.id, "❌ حدث خطأ أثناء التحديث.", reply_markup=main_kb())

    # ── وضع مهامي ──
    elif session["mode"] == "my_tasks":
        if session["step"] == "ask_name":
            tasks = get_tasks_by_assignee(text)
            user_sessions.pop(uid, None)
            if not tasks:
                bot.send_message(message.chat.id,
                    f"❌ لا توجد مهام مسجلة باسم <b>{text}</b>.",
                    reply_markup=main_kb())
                return
            bot.send_message(message.chat.id,
                f"📋 <b>مهام {text} ({len(tasks)} مهمة):</b>",
                reply_markup=main_kb())
            for task in tasks:
                bot.send_message(message.chat.id, task_summary(task))

    # ── وضع التسجيل ──
    elif session["mode"] == "register":
        if session["step"] == "ask_name":
            name = text
            telegram_id = uid
            register_assignee(name, telegram_id)
            user_sessions.pop(uid, None)
            bot.send_message(message.chat.id,
                f"✅ <b>تم تسجيلك بنجاح!</b>\n\n"
                f"👤 الاسم: <b>{name}</b>\n"
                f"🔔 ستصلك تذكيرات تلقائية عند تأخر أي مهمة مسندة إليك.",
                reply_markup=main_kb())

# ─── التشغيل ──────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    init_sheet()
    # تشغيل التذكيرات في خيط منفصل
    reminder_thread = threading.Thread(target=schedule_reminders, daemon=True)
    reminder_thread.start()
    print("✅ البوت يعمل...")
    bot.infinity_polling(timeout=30, long_polling_timeout=20)