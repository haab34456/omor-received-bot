import os
import json
import asyncio
from datetime import datetime, time, timedelta
from zoneinfo import ZoneInfo
import io
import html

from telegram import (
    Update,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    ReplyKeyboardMarkup,
    KeyboardButton,
    CopyTextButton,
)
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)
import openpyxl
from openpyxl.styles import PatternFill, Font
from playwright.sync_api import sync_playwright

# ================= CONFIG =================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

with open(os.path.join(BASE_DIR, "config.txt"), "r", encoding="utf-8") as f:
    BOT_TOKEN = f.read().strip()

DEFAULT_CHANNEL = "@OMORTECH"
DEFAULT_ADMIN_ID = 7815818738

DEFAULT_TARGET_CHAT_IDS = [
    6945991387,
    7815818738,
]

DB_FILE = os.path.join(BASE_DIR, "bot_data.json")
TZ = ZoneInfo("Asia/Dhaka")
DB_LOCK = asyncio.Lock()


# ================= HELPER FUNCTIONS =================

def resolve_user_details(uid, name=None, username=None):
    uid_str = str(uid)
    reg = DATA.get("registered_users", {}).get(uid_str, {})
    final_name = name or reg.get("name")
    final_username = username if username is not None else reg.get("username", "")

    if not final_name:
        for d_val in DATA.get("days", {}).values():
            mem = d_val.get("members", {}).get(uid_str)
            if mem and mem.get("name"):
                final_name = mem["name"]
                if not final_username and mem.get("username"):
                    final_username = mem["username"]
                break

    if not final_name:
        final_name = f"User_{uid_str}"

    clean_un = str(final_username).strip().lstrip("@") if final_username else ""
    return uid_str, str(final_name), clean_un


def format_user_identity(uid, name=None, username=None, link=True, include_uid=True):
    uid_str, final_name, clean_un = resolve_user_details(uid, name, username)
    escaped_name = html.escape(final_name)
    name_part = f"<a href='tg://user?id={uid_str}'>{escaped_name}</a>" if link else escaped_name
    un_display = f"@{html.escape(clean_un)}" if clean_un else "নেই"

    if include_uid:
        return (
            f"👤 <b>Name:</b> {name_part}\n"
            f"🆔 <b>User ID:</b> <code>{uid_str}</code>\n"
            f"🔹 <b>Username:</b> {un_display}"
        )
    else:
        return (
            f"👤 <b>Name:</b> {name_part}\n"
            f"🔹 <b>Username:</b> {un_display}"
        )


def register_user_info(user):
    if not user:
        return
    uid_str = str(user.id)
    reg = DATA.setdefault("registered_users", {})
    existing = reg.get(uid_str, {})
    reg[uid_str] = {
        "name": user.full_name or existing.get("name") or f"User_{uid_str}",
        "username": user.username or existing.get("username", ""),
        "last_seen": today(),
    }


def extract_uids_from_text(text):
    if not text:
        return []
    return [line.strip() for line in text.splitlines() if line.strip().isdigit()]


def extract_uids_from_xlsx(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    uids = []
    for row in ws.iter_rows(values_only=True):
        if not row:
            continue
        for cell in row:
            if cell is None:
                continue
            val_str = str(cell).strip()
            if val_str.endswith(".0") and val_str[:-2].isdigit():
                val_str = val_str[:-2]
            if val_str.isdigit() and len(val_str) >= 5:
                uids.append(val_str)
                break
    return uids


async def send_chunked_html(send_func, blocks, separator="\n", max_len=3600, delay=0.15):
    if not blocks:
        return
    current = ""
    for block in blocks:
        candidate = f"{current}{separator}{block}" if current else block
        if len(candidate) > max_len:
            if current:
                await send_func(current, parse_mode="HTML")
                await asyncio.sleep(delay)
            if len(block) > max_len:
                for idx in range(0, len(block), max_len):
                    await send_func(block[idx:idx + max_len], parse_mode="HTML")
                    await asyncio.sleep(delay)
                current = ""
            else:
                current = block
        else:
            current = candidate
    if current:
        await send_func(current, parse_mode="HTML")


async def forward_any_media(bot, chat_id, message, prefix_html="", reply_markup=None):
    caption = message.caption or ""
    full_caption = f"{prefix_html}{html.escape(caption)}" if caption else prefix_html.strip()

    if message.text:
        body = f"{prefix_html}{html.escape(message.text)}"
        await bot.send_message(
            chat_id=chat_id,
            text=body,
            parse_mode="HTML",
            reply_markup=reply_markup,
        )
    elif message.photo:
        await bot.send_photo(
            chat_id=chat_id,
            photo=message.photo[-1].file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    elif message.video:
        await bot.send_video(
            chat_id=chat_id,
            video=message.video.file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    elif message.voice:
        await bot.send_voice(
            chat_id=chat_id,
            voice=message.voice.file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    elif message.audio:
        await bot.send_audio(
            chat_id=chat_id,
            audio=message.audio.file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    elif message.document:
        await bot.send_document(
            chat_id=chat_id,
            document=message.document.file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    elif message.sticker:
        if prefix_html:
            await bot.send_message(
                chat_id=chat_id,
                text=prefix_html.strip(),
                parse_mode="HTML",
            )
        await bot.send_sticker(
            chat_id=chat_id,
            sticker=message.sticker.file_id,
            reply_markup=reply_markup,
        )
    elif message.animation:
        await bot.send_animation(
            chat_id=chat_id,
            animation=message.animation.file_id,
            caption=full_caption or None,
            parse_mode="HTML" if full_caption else None,
            reply_markup=reply_markup,
        )
    else:
        raise ValueError("Unsupported media type")


# ================= DATABASE & SETTINGS =================

def load_db():
    default_data = {
        "settings": {
            "channels": [DEFAULT_CHANNEL],
            "admin_ids": [DEFAULT_ADMIN_ID],
            "target_chat_ids": DEFAULT_TARGET_CHAT_IDS,
            "maintenance": False,
            "approval_mode": True,
            "live_check_enabled": True,
            "only_uid_enabled": True,
            "page_uid_enabled": True,
            "min_ids_limit": 1,
            "receiver_batch_size": 15,
            "duplicate_mode": "daily",
            "price_only_uid": 1.5,
            "price_page_uid": 2.5,
            "payment_msg_template": "🎉 <b>আপনার পেমেন্ট সফলভাবে পরিশোধ করা হয়েছে!</b>\n\n💵 <b>পরিশোধিত অর্থ:</b> {amount} BDT",
            "work_schedule_enabled": False,
            "start_time": "10:00",
            "end_time": "22:00",
            "send_live_check_file": True,
        },
        "payment_methods": ["bKash", "Nagad", "Rocket", "Binance"],
        "registered_users": {},
        "user_payment_details": {},
        "user_custom_rates": {},
        "user_languages": {},
        "banned_users": [],
        "pending_submissions": {},
        "active_support_chats": {},
        "days": {},
        "payments": {},
        "report_history": {},
    }

    if not os.path.exists(DB_FILE):
        return default_data

    try:
        with open(DB_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)

        data.setdefault("settings", {})

        if "channel" in data["settings"] and "channels" not in data["settings"]:
            ch = data["settings"].pop("channel")
            data["settings"]["channels"] = [ch] if ch else [DEFAULT_CHANNEL]
        if "admin_id" in data["settings"] and "admin_ids" not in data["settings"]:
            aid = data["settings"].pop("admin_id")
            data["settings"]["admin_ids"] = [aid] if aid else [DEFAULT_ADMIN_ID]

        for k, v in default_data["settings"].items():
            data["settings"].setdefault(k, v)

        data.setdefault("payment_methods", ["bKash", "Nagad", "Rocket", "Binance"])
        if "Binance" not in data["payment_methods"]:
            data["payment_methods"].append("Binance")

        data.setdefault("registered_users", {})
        data.setdefault("user_payment_details", {})
        data.setdefault("user_custom_rates", {})
        data.setdefault("user_languages", {})
        data.setdefault("banned_users", [])
        data.setdefault("pending_submissions", {})
        data.setdefault("active_support_chats", {})
        data.setdefault("days", {})
        data.setdefault("payments", {})
        data.setdefault("report_history", {})

        for d_val in data["days"].values():
            for uid_k, mem_v in d_val.get("members", {}).items():
                if uid_k not in data["registered_users"] and mem_v.get("name"):
                    data["registered_users"][uid_k] = {
                        "name": mem_v["name"],
                        "username": mem_v.get("username", ""),
                    }

        return data
    except (json.JSONDecodeError, OSError):
        return default_data


DATA = load_db()


def _save_db_file():
    temp_file = DB_FILE + ".tmp"
    with open(temp_file, "w", encoding="utf-8") as f:
        json.dump(DATA, f, ensure_ascii=False, indent=2)
    os.replace(temp_file, DB_FILE)


async def _async_save_db():
    async with DB_LOCK:
        await asyncio.to_thread(_save_db_file)


def save_db():
    try:
        loop = asyncio.get_running_loop()
        loop.create_task(_async_save_db())
    except RuntimeError:
        _save_db_file()


def today():
    return datetime.now(TZ).strftime("%Y-%m-%d")


def is_bot_admin(user_id):
    admin_ids = DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID])
    return user_id in admin_ids


def is_work_time():
    s = DATA["settings"]
    if not s.get("work_schedule_enabled", False):
        return True

    now_time = datetime.now(TZ).time()
    try:
        sh, sm = map(int, s.get("start_time", "10:00").split(":"))
        eh, em = map(int, s.get("end_time", "22:00").split(":"))
        start_t = time(sh, sm)
        end_t = time(eh, em)

        if start_t <= end_t:
            return start_t <= now_time <= end_t
        else:
            return now_time >= start_t or now_time <= end_t
    except Exception:
        return True


def get_day(date):
    if date not in DATA["days"]:
        DATA["days"][date] = {
            "ids": [],
            "id_records": [],
            "members": {},
        }
    day = DATA["days"][date]
    day.setdefault("ids", [])
    day.setdefault("id_records", [])
    day.setdefault("members", {})
    return day


def get_member(day, user):
    uid = str(user.id)
    members = day["members"]
    register_user_info(user)

    if uid not in members:
        members[uid] = {
            "name": user.full_name,
            "username": user.username or "",
            "received": 0,
            "new": 0,
            "duplicate": 0,
            "rejected": 0,
            "only_uid_count": 0,
            "page_uid_count": 0,
            "all_ids": [],
            "new_ids": [],
            "duplicate_ids": [],
            "rejected_ids": [],
            "only_new_ids": [],
            "page_new_ids": [],
            "only_all_ids": [],
            "page_all_ids": [],
        }

    member = members[uid]
    member["name"] = user.full_name
    member["username"] = user.username or member.get("username", "")
    member.setdefault("rejected", 0)
    member.setdefault("rejected_ids", [])
    member.setdefault("only_uid_count", 0)
    member.setdefault("page_uid_count", 0)
    member.setdefault("only_new_ids", [])
    member.setdefault("page_new_ids", [])
    member.setdefault("only_all_ids", [])
    member.setdefault("page_all_ids", [])
    return member


def get_effective_user_rates(uid):
    uid_str = str(uid)
    base_only = float(DATA["settings"].get("price_only_uid", 0.0))
    base_page = float(DATA["settings"].get("price_page_uid", 0.0))
    custom = DATA.get("user_custom_rates", {}).get(uid_str, {})
    extra_only = float(custom.get("only_bonus", 0.0)) if isinstance(custom, dict) else 0.0
    extra_page = float(custom.get("page_bonus", 0.0)) if isinstance(custom, dict) else 0.0
    return base_only + extra_only, base_page + extra_page, extra_only, extra_page


def calculate_member_earned(member, uid=None):
    if uid is not None:
        p_only, p_page, _, _ = get_effective_user_rates(uid)
    else:
        p_only = float(DATA["settings"].get("price_only_uid", 0.0))
        p_page = float(DATA["settings"].get("price_page_uid", 0.0))

    only_c = member.get("only_uid_count", 0)
    page_c = member.get("page_uid_count", 0)

    total_earned = (only_c * p_only) + (page_c * p_page)
    return max(0.0, total_earned)


def get_user_payment_status(uid, date):
    return DATA["payments"].get(f"{uid}_{date}", "Unpaid")


# ================= LIVE FB UID CHECK FUNCTION =================

def check_facebook_uid(uids_input):
    if isinstance(uids_input, list):
        uids_text = "\n".join(uids_input)
    else:
        uids_text = str(uids_input).strip()

    input_list = [u.strip() for u in uids_text.split("\n") if u.strip()]
    input_set = set(input_list)

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
                    " (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
                )
            )
            page = context.new_page()

            page.goto("https://dongvanfb.net/check_live_uid/", timeout=25000)
            page.wait_for_selector("textarea", timeout=10000)

            textareas = page.locator("textarea").all()
            textareas[0].fill(uids_text)

            clicked = False
            for btn_selector in [
                "button:has-text('Check')",
                "button:has-text('CHECK')",
                "button:has-text('Start')",
                "button:has-text('Submit')",
                "#btn-check",
                "button[type='submit']",
            ]:
                try:
                    if page.locator(btn_selector).count() > 0:
                        page.locator(btn_selector).first.click(timeout=2500)
                        clicked = True
                        break
                except Exception:
                    continue

            if not clicked:
                page.locator("button").first.click(timeout=2500)

            live_uids = []
            die_uids = []
            for _ in range(25):
                page.wait_for_timeout(600)
                areas = page.locator("textarea").all()
                if len(areas) >= 3:
                    l_txt = areas[1].input_value() or ""
                    d_txt = areas[2].input_value() or ""
                    l_parsed = [line.split("|")[0].strip() for line in l_txt.splitlines() if line.strip()]
                    d_parsed = [line.split("|")[0].strip() for line in d_txt.splitlines() if line.strip()]
                    l_valid = [u for u in l_parsed if u in input_set]
                    d_valid = [u for u in d_parsed if u in input_set]
                    if len(set(l_valid + d_valid)) >= len(input_set):
                        live_uids = l_valid
                        die_uids = d_valid
                        break
                    live_uids = l_valid
                    die_uids = d_valid
                elif len(areas) == 2:
                    l_txt = areas[1].input_value() or ""
                    l_parsed = [line.split("|")[0].strip() for line in l_txt.splitlines() if line.strip()]
                    l_valid = [u for u in l_parsed if u in input_set]
                    if l_valid:
                        live_uids = l_valid

            browser.close()

            valid_live = []
            seen_l = set()
            for u in live_uids:
                if u in input_set and u not in seen_l:
                    valid_live.append(u)
                    seen_l.add(u)

            valid_die = []
            seen_d = set()
            for u in die_uids:
                if u in input_set and u not in seen_l and u not in seen_d:
                    valid_die.append(u)
                    seen_d.add(u)

            accounted = seen_l | seen_d
            for u in input_list:
                if u not in accounted:
                    valid_die.append(u)
                    accounted.add(u)

            return {"live": valid_live, "die": valid_die}

    except Exception as e:
        print(f"Fast Check Error: {type(e).__name__}: {e}")
        return {"live": [], "die": [], "error": f"{type(e).__name__}: {e}"}


# ================= CHANNEL JOIN & BAN CHECK =================

async def is_joined(user_id, context):
    if is_bot_admin(user_id):
        return True

    channels = DATA["settings"].get("channels", [DEFAULT_CHANNEL])
    if not channels:
        return True

    for channel in channels:
        try:
            member = await context.bot.get_chat_member(
                chat_id=channel,
                user_id=user_id,
            )
            if member.status not in ("member", "administrator", "creator"):
                return False
        except Exception:
            pass
    return True


async def require_join(update, context):
    channels = DATA["settings"].get("channels", [DEFAULT_CHANNEL])
    keyboard = []
    for idx, ch in enumerate(channels, 1):
        url = f"https://t.me/{ch.replace('@', '')}" if ch.startswith("@") else ch
        keyboard.append([InlineKeyboardButton(f"📢 Join Channel {idx}", url=url)])

    await update.effective_message.reply_text(
        "🚫 সার্ভিসটি ব্যবহার করতে হলে প্রথমে আমাদের চ্যানেলগুলোতে জয়েন করতে হবে।\n\n"
        "👉 চ্যানেলগুলোতে জয়েন করার পর /start দিন।",
        reply_markup=InlineKeyboardMarkup(keyboard),
    )


# ================= START, LANGUAGE & STATUS =================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    user = update.effective_user

    if user.id in DATA["banned_users"]:
        await update.effective_message.reply_text("🚫 আপনাকে সিস্টেম থেকে ব্লক করা হয়েছে।")
        return

    if DATA["settings"]["maintenance"] and not is_bot_admin(user.id):
        await update.effective_message.reply_text("🛠️ বট বর্তমানে মেনটেইনেন্স মোডে আছে। কিছুক্ষণ পর আবার চেষ্টা করুন।")
        return

    if not await is_joined(user.id, context):
        await require_join(update, context)
        return

    date = today()
    day = get_day(date)
    get_member(day, user)
    save_db()

    uid_str = str(user.id)
    pay_details = DATA["user_payment_details"].get(uid_str, {})
    if isinstance(pay_details, dict) and pay_details:
        pay_lines = [f"• {m}: <code>{n}</code>" for m, n in pay_details.items() if n]
        pay_info = "\n".join(pay_lines) if pay_lines else "নম্বর সেট করা হয়নি"
    else:
        pay_info = "নম্বর সেট করা হয়নি"

    lang = DATA["user_languages"].get(uid_str, "bn")
    user_ident = format_user_identity(user.id, user.full_name, user.username)

    if lang == "en":
        msg = (
            "<b>🤖 OMOR TECH RECEIVER BOT</b>\n\n"
            f"{user_ident}\n"
            f"💳 <b>Payment Number:</b>\n{pay_info}\n\n"
            "🟢 Bot is active. Send your ID list or <code>.xlsx</code> file.\n\n"
            "📊 কাজের হিসাব দেখতে: /status\n"
            "📋 জমা দেওয়া আইডি: /myids\n"
            "💳 পেমেন্ট নম্বর সেট করতে: /setpayment\n"
            "🌐 ভাষা পরিবর্তন করতে: /language\n"
            "🎫 সাহায্য পেতে: /support"
        )
    else:
        msg = (
            "<b>🤖 OMOR TECH RECEIVER BOT</b>\n\n"
            f"{user_ident}\n"
            f"💳 <b>Payment Number:</b>\n{pay_info}\n\n"
            "🟢 বট সক্রিয় আছে। আপনার প্রয়োজনীয় সংখ্যার ID list অথবা <code>.xlsx</code> ফাইল পাঠান।\n\n"
            "📊 কাজের হিসাব দেখতে: /status\n"
            "📋 জমা দেওয়া আইডি: /myids\n"
            "💳 পেমেন্ট নম্বর সেট করতে: /setpayment\n"
            "🌐 ভাষা পরিবর্তন করতে: /language\n"
            "🎫 সাহায্য পেতে: /support"
        )

    reply_markup = None
    if is_bot_admin(user.id):
        reply_markup = ReplyKeyboardMarkup(
            [[KeyboardButton("👑 অ্যাডমিন প্যানেল")]],
            resize_keyboard=True,
        )

    await update.effective_message.reply_text(msg, parse_mode="HTML", reply_markup=reply_markup)


async def my_ids_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    register_user_info(user)
    if user.id in DATA["banned_users"]:
        return
    if not await is_joined(user.id, context):
        await require_join(update, context)
        return

    date = today()
    uid = str(user.id)
    day_data = DATA["days"].get(date)

    if not day_data or uid not in day_data["members"] or not day_data["members"][uid]["all_ids"]:
        await update.effective_message.reply_text(
            f"📅 <b>Date:</b> <code>{date}</code>\n\n📭 আজকের দিনে আপনি এখনো কোনো আইডি জমা দেননি।",
            parse_mode="HTML",
        )
        return

    mem = day_data["members"][uid]
    user_ids = mem.get("all_ids", [])

    def gen_my_excel():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "My IDs"
        ws.append(["UID", "User ID", "User Name", "Username", "Category", "Status"])
        only_set = set(mem.get("only_all_ids", []))
        page_set = set(mem.get("page_all_ids", []))
        new_set = set(mem.get("new_ids", []))
        dup_set = set(mem.get("duplicate_ids", []))
        rej_set = set(mem.get("rejected_ids", []))
        for u in user_ids:
            cat = "ONLY UID" if u in only_set else ("PAGE UID" if u in page_set else "N/A")
            st = "Rejected" if u in rej_set else ("New" if u in new_set else ("Duplicate" if u in dup_set else "Submitted"))
            ws.append([u, uid, mem.get("name", ""), mem.get("username", ""), cat, st])
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        return bio

    try:
        excel_bio = await asyncio.to_thread(gen_my_excel)
        await update.effective_message.reply_document(
            document=excel_bio,
            filename=f"my_submitted_ids_{date}.xlsx",
            caption=f"📋 আপনার আজকের জমা দেওয়া মোট {len(user_ids)} টি আইডির এক্সেল ফাইল।",
        )
    except Exception as e:
        print("Failed to send my_ids excel:", e)


async def language_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [
        [
            InlineKeyboardButton("🇧🇩 বাংলা", callback_data="setlang_bn"),
            InlineKeyboardButton("🇬🇧 English", callback_data="setlang_en"),
        ]
    ]
    await update.effective_message.reply_text(
        "🌐 <b>Select Your Preferred Language / আপনার পছন্দের ভাষা নির্বাচন করুন:</b>",
        reply_markup=InlineKeyboardMarkup(keyboard),
        parse_mode="HTML",
    )


async def set_payment(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    methods = DATA.get("payment_methods", ["bKash", "Nagad", "Rocket", "Binance"])

    keyboard = []
    for m in methods:
        keyboard.append([InlineKeyboardButton(f"💳 {m}", callback_data=f"setpaym_{m}")])

    await update.effective_message.reply_text(
        "💳 <b>পেমেন্ট মেথড সিলেক্ট করুন:</b>",
        reply_markup=InlineKeyboardMarkup(keyboard),
        parse_mode="HTML",
    )


async def support_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    register_user_info(user)
    uid_str = str(user.id)

    active_chats = DATA.setdefault("active_support_chats", {})
    if uid_str in active_chats:
        keyboard = [[InlineKeyboardButton("🛑 End Support Chat", callback_data=f"end_supp_{uid_str}")]]
        await update.effective_message.reply_text(
            "💬 <b>আপনার লাইভ সাপোর্ট চ্যাট ইতিমধ্যে চালু আছে!</b>\n\n"
            "আপনি সরাসরি টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ডকুমেন্ট বা স্টিকার পাঠাতে পারেন। চ্যাট বন্ধ করতে নিচের বাটনে চাপুন:",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="HTML",
        )
        return

    active_chats[uid_str] = {
        "user_id": user.id,
        "name": user.full_name,
        "username": user.username or "",
        "started_at": datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S"),
        "admin_id": None,
    }
    save_db()

    user_kb = [[InlineKeyboardButton("🛑 End Support Chat", callback_data=f"end_supp_{uid_str}")]]
    await update.effective_message.reply_text(
        "🟢 <b>LIVE SUPPORT CHAT STARTED</b>\n\n"
        "আপনার লাইভ সাপোর্ট সেশন চালু হয়েছে। এখন থেকে আপনি যা পাঠাবেন (টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ফাইল বা স্টিকার) সরাসরি অ্যাডমিনের কাছে চলে যাবে এবং অ্যাডমিনও এখানেই উত্তর দেবেন।\n\n"
        "চ্যাট শেষ করতে <b>End Support Chat</b> বাটনে চাপুন।",
        reply_markup=InlineKeyboardMarkup(user_kb),
        parse_mode="HTML",
    )

    admin_ids = DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID])
    admin_kb = [
        [InlineKeyboardButton("💬 Reply / Connect Chat", callback_data=f"adm_reply_supp_{uid_str}")],
        [InlineKeyboardButton("🛑 End User Chat", callback_data=f"end_supp_{uid_str}")],
    ]
    notif_text = (
        "<b>📩 NEW LIVE SUPPORT SESSION STARTED</b>\n\n"
        f"{format_user_identity(user.id, user.full_name, user.username)}\n\n"
        "ইউজার এখন লাইভ চ্যাটে যুক্ত হয়েছেন। রিপ্লাই দিতে নিচের বাটনে ক্লিক করুন:"
    )
    for adm_id in admin_ids:
        try:
            await context.bot.send_message(
                chat_id=adm_id,
                text=notif_text,
                reply_markup=InlineKeyboardMarkup(admin_kb),
                parse_mode="HTML",
            )
        except Exception:
            pass


async def status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    register_user_info(user)

    if not await is_joined(user.id, context):
        await require_join(update, context)
        return

    uid = str(user.id)
    dates = sorted(DATA["days"].keys(), reverse=True)
    today_date = today()

    lines = [
        "<b>📊 YOUR SUBMISSION STATUS</b>\n",
        f"{format_user_identity(user.id, user.full_name, user.username)}\n",
    ]

    total_received = total_new = total_dup = total_rej = 0
    total_only_uid = total_page_uid = 0
    total_earned = 0.0
    found = False
    shown_days = 0

    for date in dates:
        member = DATA["days"][date]["members"].get(uid)
        if not member:
            continue

        found = True
        rej_count = member.get("rejected", 0)
        total_received += member["received"]
        total_new += member["new"]
        total_dup += member["duplicate"]
        total_rej += rej_count

        o_cnt = member.get("only_uid_count", 0)
        p_cnt = member.get("page_uid_count", 0)
        total_only_uid += o_cnt
        total_page_uid += p_cnt

        earned = calculate_member_earned(member, uid=uid)
        total_earned += earned

        if shown_days < 7:
            pay_st = get_user_payment_status(uid, date)
            tag = " 🌟 (Today)" if date == today_date else ""
            lines.extend([
                f"📅 <b>Date:</b> <code>{date}</code>{tag}",
                f"📥 Total Received: <code>{member['received']}</code>",
                f"🟢 New IDs: <code>{member['new']}</code> (Only: {o_cnt} | Page: {p_cnt})",
                f"♻️ Duplicate IDs: <code>{member['duplicate']}</code>",
                f"🚫 Rejected IDs: <code>{rej_count}</code>",
                f"💰 Earned Amount: <code>{earned:.2f} BDT</code> ({pay_st})",
                "────────────────────\n",
            ])
            shown_days += 1

    if not found:
        lines.append("📭 আপনি এখনো কোনো আইডি জমা দেননি।")
        await update.effective_message.reply_text("\n".join(lines), parse_mode="HTML")
        return

    lines.extend([
        "━━━━━━━━━━━━━━━━━━━━",
        "📦 <b>ALL-TIME SUMMARY</b>",
        f"📥 Total Submitted: <code>{total_received}</code>",
        f"🟢 Total New: <code>{total_new}</code> (Only: {total_only_uid} | Page: {total_page_uid})",
        f"♻️ Total Duplicate: <code>{total_dup}</code>",
        f"🚫 Total Rejected: <code>{total_rej}</code>",
        f"💰 Total Earned: <code>{total_earned:.2f} BDT</code>",
    ])

    await update.effective_message.reply_text("\n".join(lines), parse_mode="HTML")


# ================= ID & FILE PROCESSING =================

async def process_valid_submission(user, ids, category, context, update_msg, file_info=None):
    date = today()
    day = get_day(date)
    member = get_member(day, user)

    mode = DATA["settings"]["duplicate_mode"]
    if mode == "all_time":
        all_existing_ids = set()
        for d_data in DATA["days"].values():
            all_existing_ids.update(d_data["ids"])
        seen_today = all_existing_ids
    else:
        seen_today = set(day["ids"])

    seen_message = set()
    new_ids = []
    duplicate_ids = []

    for item in ids:
        if item in seen_today or item in seen_message:
            duplicate_ids.append(item)
        else:
            new_ids.append(item)
        seen_message.add(item)

    day["ids"].extend(ids)
    id_records = day.setdefault("id_records", [])
    new_set_lookup = set(new_ids)
    for item in ids:
        id_records.append({
            "uid": item,
            "user_id": str(user.id),
            "user_name": user.full_name,
            "username": getattr(user, "username", "") or "",
            "category": category,
            "status": "New" if item in new_set_lookup else "Duplicate",
        })

    member["received"] += len(ids)
    member["new"] += len(new_ids)
    member["duplicate"] += len(duplicate_ids)

    if category == "ONLY UID":
        member["only_uid_count"] += len(new_ids)
        member["only_new_ids"].extend(new_ids)
        member["only_all_ids"].extend(ids)
    else:
        member["page_uid_count"] += len(new_ids)
        member["page_new_ids"].extend(new_ids)
        member["page_all_ids"].extend(ids)

    member["all_ids"].extend(ids)
    member["new_ids"].extend(new_ids)
    member["duplicate_ids"].extend(duplicate_ids)
    save_db()

    try:
        await context.bot.send_message(
            chat_id=user.id,
            text=(
                f"🟢 <b>আপনার সাবমিশন অনুমোদিত (Approved) হয়েছে!</b>\n\n"
                f"🏷️ ক্যাটাগরি: {category}\n"
                f"📦 মোট আইডি: {len(ids)}\n"
                f"🟢 নতুন আইডি: {len(new_ids)} টি\n"
                f"♻️ ডুপ্লিকেট আইডি: {len(duplicate_ids)} টি"
            ),
            parse_mode="HTML",
        )
    except Exception:
        pass

    if new_ids:
        user_ident = format_user_identity(user.id, user.full_name, getattr(user, "username", ""))
        batch_size = int(DATA["settings"].get("receiver_batch_size", 15))
        if batch_size < 1:
            batch_size = 15

        for i in range(0, len(new_ids), batch_size):
            chunk = new_ids[i:i + batch_size]
            chunk_text = "\n".join(chunk)

            report = (
                "<b>📋 NEW APPROVED SUBMISSION</b>\n\n"
                f"{user_ident}\n"
                f"🏷️ <b>Category:</b> {category}\n"
                f"📅 <b>Date:</b> {date}\n\n"
                f"🟢 <b>New IDs ({len(chunk)}):</b>\n"
                f"<pre>{chunk_text}</pre>"
            )

            keyboard = [
                [
                    InlineKeyboardButton(
                        f"📋 এই ব্যাচের {len(chunk)} টি আইডি কপি করুন",
                        copy_text=CopyTextButton(text=chunk_text),
                    )
                ]
            ]
            reply_markup = InlineKeyboardMarkup(keyboard)

            for chat_id in DATA["settings"]["target_chat_ids"]:
                try:
                    await context.bot.send_message(
                        chat_id=chat_id,
                        text=report,
                        reply_markup=reply_markup,
                        parse_mode="HTML",
                    )
                    await asyncio.sleep(0.25)
                except Exception as e:
                    print(f"Message send failed for {chat_id}: {e}")


async def handle_incoming_data(user, ids, category, context, update_msg, file_info=None):
    register_user_info(user)
    live_check_on = DATA["settings"].get("live_check_enabled", True)

    if live_check_on:
        check_msg = await update_msg.reply_text("🔍 UID গুলো লাইভ চেক করা হচ্ছে, অনুগ্রহ করে অপেক্ষা করুন...")

        check_result = await asyncio.to_thread(check_facebook_uid, ids)
        if check_result.get("error"):
            print("UID CHECK ERROR:", check_result["error"])
            await check_msg.edit_text(
                "❌ UID Checker চালু করা যায়নি।\n"
                "Playwright/Chromium বা নেটওয়ার্ক সেটআপে সমস্যা হতে পারে।"
            )
            return

        live_uids = check_result.get("live", [])
        die_uids = check_result.get("die", [])
        valo_count = len(live_uids)
        nosto_count = len(die_uids)

        min_limit = DATA["settings"]["min_ids_limit"]
        if valo_count < min_limit:
            try:
                await check_msg.edit_text(
                    f"⚠️ সর্বনিম্ন <code>{min_limit}</code>টি <b>Live</b> আইডি একসঙ্গে পাঠাতে হবে। "
                    f"আপনি মোট দিয়েছেন <code>{len(ids)}</code>টি, যার মধ্যে <b>Live</b> হয়েছে <code>{valo_count}</code>টি এবং <b>Dead</b> হয়েছে <code>{nosto_count}</code>টি।",
                    parse_mode="HTML",
                )
            except Exception:
                pass
            return

        if DATA["settings"].get("send_live_check_file", True):
            def gen_check_excel():
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Live Check Results"
                ws.append(["UID", "Status"])

                green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                green_font = Font(color="006100", bold=True)
                red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                red_font = Font(color="9C0006", bold=True)

                row_idx = 2
                for u in live_uids:
                    ws.cell(row=row_idx, column=1, value=u)
                    ws.cell(row=row_idx, column=2, value="Live")
                    uid_cell = ws.cell(row=row_idx, column=1)
                    uid_cell.fill = green_fill
                    uid_cell.font = green_font
                    row_idx += 1

                for u in die_uids:
                    ws.cell(row=row_idx, column=1, value=u)
                    ws.cell(row=row_idx, column=2, value="Dead")
                    uid_cell = ws.cell(row=row_idx, column=1)
                    uid_cell.fill = red_fill
                    uid_cell.font = red_font
                    row_idx += 1

                ws.column_dimensions["A"].width = 22
                ws.column_dimensions["B"].width = 14

                bio = io.BytesIO()
                wb.save(bio)
                bio.seek(0)
                return bio

            try:
                excel_bio = await asyncio.to_thread(gen_check_excel)
                if DATA["settings"]["approval_mode"]:
                    caption_text = (
                        f"✅ <b>আপনার পাঠানো আইডি সফলভাবে লাইভ চেক সম্পন্ন হয়েছে!</b>\n\n"
                        f"🟢 Live: {valo_count} | 🔴 Dead: {nosto_count}\n"
                        f"⏳ আপনার সাবমিশনটি বর্তমানে অ্যাডমিনের অনুমোদনের জন্য পেন্ডিং রয়েছে।\n"
                        f"📁 লাইভ চেক করা আইডিসমূহের এক্সেল ফাইল।"
                    )
                else:
                    caption_text = (
                        f"✅ <b>আপনার পাঠানো আইডি সফলভাবে চেক ও জমা হয়েছে!</b>\n\n"
                        f"🟢 Live: {valo_count} | 🔴 Dead: {nosto_count}\n"
                        f"📁 লাইভ চেক করা আইডিসমূহের এক্সেল ফাইল।"
                    )
                await update_msg.reply_document(
                    document=excel_bio,
                    filename=f"live_check_{today()}.xlsx",
                    caption=caption_text,
                    parse_mode="HTML",
                )
            except Exception as e:
                print("Failed to send live check excel:", e)

        valid_ids_to_process = live_uids
    else:
        check_msg = None
        min_limit = DATA["settings"]["min_ids_limit"]
        if len(ids) < min_limit:
            await update_msg.reply_text(
                f"⚠️ সর্বনিম্ন <code>{min_limit}</code>টি আইডি একসঙ্গে পাঠাতে হবে। আপনি দিয়েছেন <code>{len(ids)}</code>টি।",
                parse_mode="HTML",
            )
            return
        valid_ids_to_process = list(ids)
        nosto_count = 0

    date = today()
    day = get_day(date)
    mode = DATA["settings"]["duplicate_mode"]
    if mode == "all_time":
        all_existing_ids = set()
        for d_data in DATA["days"].values():
            all_existing_ids.update(d_data["ids"])
        seen_today = all_existing_ids
    else:
        seen_today = set(day["ids"])

    seen_msg = set()
    temp_new = 0
    temp_dup = 0
    for item in valid_ids_to_process:
        if item in seen_today or item in seen_msg:
            temp_dup += 1
        else:
            temp_new += 1
        seen_msg.add(item)

    if DATA["settings"]["approval_mode"]:
        sub_id = f"sub_{user.id}_{int(datetime.now().timestamp())}"
        DATA["pending_submissions"][sub_id] = {
            "user_id": user.id,
            "full_name": user.full_name,
            "username": user.username or "",
            "ids": valid_ids_to_process,
            "category": category,
            "file_info": file_info,
        }
        save_db()

        if not live_check_on:
            await update_msg.reply_text(
                f"✅ <b>আপনার {len(valid_ids_to_process)} টি আইডি গ্রহণ করা হয়েছে!</b>\n"
                "⏳ সাবমিশনটি বর্তমানে অ্যাডমিনের অনুমোদনের জন্য পেন্ডিং রয়েছে।",
                parse_mode="HTML",
            )

        admin_ids = DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID])
        user_ident = format_user_identity(user.id, user.full_name, user.username)
        live_len = len(valid_ids_to_process)

        live_line = (
            f"🟢 <b>Live:</b> <code>{live_len}</code> | 🔴 <b>Dead:</b> <code>{nosto_count}</code>\n"
            if live_check_on
            else f"📦 <b>Total IDs (Live Check OFF):</b> <code>{live_len}</code>\n"
        )

        preview_text = (
            "<b>🔔 NEW SUBMISSION PENDING</b>\n\n"
            f"{user_ident}\n"
            f"🏷️ <b>Category:</b> {category}\n"
            f"{live_line}"
            f"📥 <b>New:</b> <code>{temp_new}</code> | ♻️ <b>Dupes:</b> <code>{temp_dup}</code>\n\n"
            "নিচের বাটন থেকে এক-ক্লিকে প্রসেস করুন:"
        )

        keyboard = [
            [InlineKeyboardButton("🟢 Accept New Only (Skip Dupes)", callback_data=f"acc_{sub_id}")],
            [InlineKeyboardButton("🚫 Reject Entire Batch", callback_data=f"rej_{sub_id}")],
        ]

        for adm_id in admin_ids:
            try:
                await context.bot.send_message(
                    chat_id=adm_id,
                    text=preview_text,
                    reply_markup=InlineKeyboardMarkup(keyboard),
                    parse_mode="HTML",
                )
            except Exception as e:
                print(f"Failed to send notification to admin {adm_id}:", e)

        if check_msg:
            try:
                await check_msg.delete()
            except Exception:
                pass
    else:
        if check_msg:
            try:
                await check_msg.delete()
            except Exception:
                pass
        await process_valid_submission(user, valid_ids_to_process, category, context, update_msg, file_info)


async def handle_admin_inputs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    message = update.effective_message
    waiting = context.user_data.get("waiting_for")
    if not waiting:
        return False

    text = (message.text or "").strip()

    if waiting == "user_enter_pay_num":
        if not text:
            await message.reply_text("🔴 অনুগ্রহ করে পেমেন্ট নম্বরটি টেক্সট আকারে লিখে পাঠান।")
            return True
        context.user_data["waiting_for"] = None
        selected_method = context.user_data.get("selected_pay_method", "bKash")
        uid_str = str(user.id)

        if uid_str not in DATA["user_payment_details"] or not isinstance(DATA["user_payment_details"][uid_str], dict):
            DATA["user_payment_details"][uid_str] = {}

        DATA["user_payment_details"][uid_str][selected_method] = text
        save_db()
        await message.reply_text(
            f"✅ আপনার <b>{selected_method}</b> নম্বর সফলভাবে সেভ করা হয়েছে: <code>{html.escape(text)}</code>",
            parse_mode="HTML",
        )
        return True

    if not is_bot_admin(user.id):
        return False

    if waiting == "adm_live_chat_reply":
        target_uid = context.user_data.get("replying_support_uid")
        if not target_uid or target_uid not in DATA.get("active_support_chats", {}):
            context.user_data["waiting_for"] = None
            await message.reply_text("⚠️ এই সাপোর্ট সেশনটি ইতিমধ্যে বন্ধ হয়ে গেছে।")
            return True

        admin_kb = [[InlineKeyboardButton("🛑 End User Chat", callback_data=f"end_supp_{target_uid}")]]
        try:
            await forward_any_media(
                context.bot,
                int(target_uid),
                message,
                prefix_html="🎧 <b>Admin Support:</b>\n",
                reply_markup=InlineKeyboardMarkup(admin_kb),
            )
            await message.reply_text("✅ মেসেজ/মিডিয়া ইউজারের কাছে পাঠানো হয়েছে।")
        except Exception as e:
            await message.reply_text(f"🚫 পাঠানো যায়নি: {e}")
        return True

    if waiting == "msg_user_id":
        if not text.isdigit():
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক User ID দিন:")
            return True
        context.user_data["waiting_for"] = "msg_user_media"
        context.user_data["target_msg_uid"] = text
        await message.reply_text(
            f"✉️ ইউজার সিলেক্ট হয়েছে:\n{format_user_identity(text)}\n\n"
            "এবার টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ডকুমেন্ট বা স্টিকার যা পাঠাতে চান তা পাঠান:",
            parse_mode="HTML",
        )
        return True

    elif waiting == "msg_user_media":
        context.user_data["waiting_for"] = None
        target_uid = context.user_data.get("target_msg_uid")
        try:
            await forward_any_media(
                context.bot,
                int(target_uid),
                message,
                prefix_html="📬 <b>ADMIN MESSAGE</b>\n\n",
            )
            await message.reply_text(
                f"✅ সফলভাবে পাঠানো হয়েছে:\n{format_user_identity(target_uid)}",
                parse_mode="HTML",
            )
        except Exception as e:
            await message.reply_text(f"🚫 মেসেজ পাঠানো যায়নি: {e}")
        return True

    elif waiting == "broadcast_message":
        context.user_data["waiting_for"] = None
        mode = context.user_data.get("broadcast_mode", "all")
        all_user_ids = set()

        if mode == "unpaid":
            for d_date, d_val in DATA["days"].items():
                for uid, mem in d_val["members"].items():
                    if mem["received"] > 0 and get_user_payment_status(uid, d_date) == "Unpaid":
                        all_user_ids.add(int(uid))
        else:
            for uid in DATA.get("registered_users", {}).keys():
                if str(uid).isdigit():
                    all_user_ids.add(int(uid))
            for d_val in DATA["days"].values():
                for uid in d_val["members"].keys():
                    if str(uid).isdigit():
                        all_user_ids.add(int(uid))

        if not all_user_ids:
            await message.reply_text("📭 এই ফিল্টারে কোনো মেম্বার পাওয়া যায়নি।")
            return True

        status_msg = await message.reply_text(
            f"⏳ মোট <code>{len(all_user_ids)}</code> জন ইউজারের কাছে ব্রডকাস্ট পাঠানো শুরু হয়েছে...",
            parse_mode="HTML",
        )

        success_count = 0
        fail_count = 0
        success_users = []
        fail_users = []

        sorted_uids = sorted(all_user_ids)
        for uid in sorted_uids:
            ident = format_user_identity(uid)
            try:
                await forward_any_media(
                    context.bot,
                    uid,
                    message,
                    prefix_html="📢 <b>ADMIN ANNOUNCEMENT</b>\n\n",
                )
                success_users.append(f"{ident}\n------------------------------")
                success_count += 1
                await asyncio.sleep(0.05)
            except Exception:
                fail_users.append(f"{ident}\n------------------------------")
                fail_count += 1
                await asyncio.sleep(0.03)

        try:
            await status_msg.delete()
        except Exception:
            pass

        summary_header = (
            f"✅ <b>ব্রডকাস্ট সম্পন্ন হয়েছে!</b>\n\n"
            f"👥 মোট টার্গেট ইউজার: <code>{len(sorted_uids)}</code>\n"
            f"🟢 সফলভাবে পাঠানো হয়েছে: <code>{success_count}</code> জন\n"
            f"🔴 ব্যর্থ হয়েছে: <code>{fail_count}</code> জন"
        )
        await message.reply_text(summary_header, parse_mode="HTML")

        if success_users:
            await send_chunked_html(
                message.reply_text,
                [f"<b>🟢 সফল ব্যবহারকারীগণ ({success_count}):</b>\n"] + success_users,
                separator="\n",
            )

        if fail_users:
            await send_chunked_html(
                message.reply_text,
                [f"<b>🔴 ব্যর্থ ব্যবহারকারীগণ ({fail_count}):</b>\n"] + fail_users,
                separator="\n",
            )
        return True

    elif waiting == "add_channel":
        context.user_data["waiting_for"] = None
        channels = DATA["settings"].setdefault("channels", [])
        if text and text not in channels:
            channels.append(text)
            save_db()
            await message.reply_text(f"🟢 নতুন চ্যানেল সফলভাবে যুক্ত করা হয়েছে: <code>{html.escape(text)}</code>", parse_mode="HTML")
        else:
            await message.reply_text("⚠️ এই চ্যানেলটি ইতিমধ্যে লিস্টে আছে বা ইনপুট সঠিক নয়।")
        return True

    elif waiting == "rem_channel":
        context.user_data["waiting_for"] = None
        channels = DATA["settings"].setdefault("channels", [])
        if text in channels:
            channels.remove(text)
            save_db()
            await message.reply_text(f"🟢 চ্যানেল রিমুভ করা হয়েছে: <code>{html.escape(text)}</code>", parse_mode="HTML")
        else:
            await message.reply_text("🔴 এই চ্যানেলটি লিস্টে পাওয়া যায়নি।")
        return True

    elif waiting == "add_admin":
        context.user_data["waiting_for"] = None
        try:
            aid = int(text)
            admin_ids = DATA["settings"].setdefault("admin_ids", [DEFAULT_ADMIN_ID])
            if aid not in admin_ids:
                admin_ids.append(aid)
                save_db()
                await message.reply_text(f"👑 নতুন অ্যাডমিন সফলভাবে যুক্ত করা হয়েছে: <code>{aid}</code>", parse_mode="HTML")
            else:
                await message.reply_text("⚠️ এই আইডিটি ইতিমধ্যে অ্যাডমিন লিস্টে আছে।")
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক ইউজার আইডি দিন।")
        return True

    elif waiting == "rem_admin":
        context.user_data["waiting_for"] = None
        try:
            aid = int(text)
            admin_ids = DATA["settings"].setdefault("admin_ids", [DEFAULT_ADMIN_ID])
            if len(admin_ids) <= 1:
                await message.reply_text("🚫 কমপক্ষে ১ জন অ্যাডমিন রাখা বাধ্যতামূলক।")
                return True
            if aid in admin_ids:
                admin_ids.remove(aid)
                save_db()
                await message.reply_text(f"🟢 অ্যাডমিন লিস্ট থেকে রিমুভ করা হয়েছে: <code>{aid}</code>", parse_mode="HTML")
            else:
                await message.reply_text("🔴 এই আইডিটি অ্যাডমিন লিস্টে পাওয়া যায়নি।")
        except ValueError:
            await message.reply_text("🔴 সঠিক ইউজার আইডি দিন।")
        return True

    elif waiting == "custom_date_ids":
        context.user_data["waiting_for"] = None
        req_date = text
        day_data = DATA["days"].get(req_date)
        if not day_data or not day_data["ids"]:
            await message.reply_text(f"📭 <code>{html.escape(req_date)}</code> তারিখে কোনো আইডি জমা পড়েনি।", parse_mode="HTML")
            return True

        keyboard = [
            [InlineKeyboardButton("🆔 ONLY UID Excel", callback_data=f"dl_date_ONLY_{req_date}")],
            [InlineKeyboardButton("📄 PAGE UID Excel", callback_data=f"dl_date_PAGE_{req_date}")],
            [InlineKeyboardButton("📦 ALL Categories Excel", callback_data=f"dl_date_ALL_{req_date}")],
            [InlineKeyboardButton("🟢 Only New IDs Excel", callback_data=f"sub_new_date_{req_date}")],
            [InlineKeyboardButton("🚫 Only Rejected IDs Excel", callback_data=f"dl_date_REJ_{req_date}")],
        ]
        await message.reply_text(
            f"📅 <b>Date:</b> <code>{html.escape(req_date)}</code>\nকোন ক্যাটাগরির এক্সেল ফাইল ডাউনলোড করতে চান?",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="HTML",
        )
        return True

    elif waiting == "user_date_ids_uid":
        target_uid = text
        if not target_uid.isdigit():
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক User ID দিন:")
            return True

        context.user_data["target_user_date_uid"] = target_uid
        context.user_data["waiting_for"] = "user_date_ids_date"
        await message.reply_text(
            f"📅 ইউজার সিলেক্ট হয়েছে:\n{format_user_identity(target_uid)}\n\n"
            f"এবার কোন তারিখের আইডি দেখতে চান তা YYYY-MM-DD ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):",
            parse_mode="HTML",
        )
        return True

    elif waiting == "user_date_ids_date":
        context.user_data["waiting_for"] = None
        target_uid = context.user_data.get("target_user_date_uid")
        req_date = text

        day_data = DATA["days"].get(req_date)
        if not day_data or target_uid not in day_data["members"]:
            await message.reply_text(f"📭 <code>{html.escape(req_date)}</code> তারিখে এই ইউজারের কোনো সাবমিশন পাওয়া যায়নি।", parse_mode="HTML")
            return True

        mem = day_data["members"][target_uid]
        user_ids = mem.get("all_ids", [])
        if not user_ids:
            await message.reply_text("🔴 এই ইউজারের ওই তারিখে কোনো আইডি রেকর্ড নেই।")
            return True

        keyboard = [
            [InlineKeyboardButton("🆔 ONLY UID Excel", callback_data=f"dl_udate_ONLY_{target_uid}_{req_date}")],
            [InlineKeyboardButton("📄 PAGE UID Excel", callback_data=f"dl_udate_PAGE_{target_uid}_{req_date}")],
            [InlineKeyboardButton("📦 ALL Categories Excel", callback_data=f"dl_udate_ALL_{target_uid}_{req_date}")],
            [InlineKeyboardButton("🟢 Only New IDs Excel", callback_data=f"sub_new_udate_{target_uid}_{req_date}")],
            [InlineKeyboardButton("🚫 Only Rejected IDs Excel", callback_data=f"dl_udate_REJ_{target_uid}_{req_date}")],
        ]
        await message.reply_text(
            f"{format_user_identity(target_uid, mem.get('name'), mem.get('username'))}\n"
            f"📅 <b>Date:</b> <code>{html.escape(req_date)}</code>\n\nকোন ক্যাটাগরির ফাইল ডাউনলোড করতে চান?",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="HTML",
        )
        return True

    elif waiting == "custom_rate_uid":
        if not text.isdigit():
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক User ID দিন:")
            return True
        context.user_data["waiting_for"] = None
        target_uid = text
        p_only, p_page, ex_only, ex_page = get_effective_user_rates(target_uid)
        keyboard = [
            [InlineKeyboardButton(f"🆔 ONLY UID (Cur: {p_only:.2f} BDT | +{ex_only:.2f})", callback_data=f"crate_cat_ONLY_{target_uid}")],
            [InlineKeyboardButton(f"📄 PAGE UID (Cur: {p_page:.2f} BDT | +{ex_page:.2f})", callback_data=f"crate_cat_PAGE_{target_uid}")],
            [InlineKeyboardButton("🔄 Reset to Default Rate", callback_data=f"crate_reset_{target_uid}")],
        ]
        await message.reply_text(
            f"💎 <b>Set Custom User Rate</b>\n\n"
            f"{format_user_identity(target_uid)}\n\n"
            f"কোন ক্যাটাগরিতে অতিরিক্ত বোনাস রেট সেট করতে চান?",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="HTML",
        )
        return True

    elif waiting == "custom_rate_amount":
        context.user_data["waiting_for"] = None
        target_uid = context.user_data.get("crate_uid")
        cat_type = context.user_data.get("crate_cat")
        try:
            bonus_val = float(text)
            if bonus_val < 0:
                raise ValueError("Negative not allowed")
            u_rates = DATA.setdefault("user_custom_rates", {}).setdefault(str(target_uid), {"only_bonus": 0.0, "page_bonus": 0.0})
            if cat_type == "ONLY":
                u_rates["only_bonus"] = bonus_val
                cat_label = "ONLY UID"
            else:
                u_rates["page_bonus"] = bonus_val
                cat_label = "PAGE UID"
            save_db()
            p_only, p_page, _, _ = get_effective_user_rates(target_uid)
            total_rate = p_only if cat_type == "ONLY" else p_page
            await message.reply_text(
                f"💎 <b>Set Custom User Rate</b>\n"
                f"🆔 <b>User ID:</b> <code>{target_uid}</code>\n"
                f"🏷 <b>Category:</b> {cat_label}\n"
                f"➕ <b>Extra Rate:</b> +{bonus_val:.2f} BDT (মোট রেট: {total_rate:.2f} BDT)",
                parse_mode="HTML",
            )
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যা বা দশমিক লিখুন (যেমন: 0.50)।")
        return True

    elif waiting == "del_ucd_uid":
        if not text.isdigit():
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক User ID দিন:")
            return True
        context.user_data["del_ucd_target_uid"] = text
        context.user_data["waiting_for"] = "del_ucd_date"
        await message.reply_text(
            f"{format_user_identity(text)}\n\n"
            "📅 এবার যে তারিখের ডাটা ডিলিট করতে চান তা <code>YYYY-MM-DD</code> ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):",
            parse_mode="HTML",
        )
        return True

    elif waiting == "del_ucd_date":
        context.user_data["waiting_for"] = None
        target_uid = context.user_data.get("del_ucd_target_uid")
        req_date = text
        day_data = DATA["days"].get(req_date)
        if not day_data or target_uid not in day_data.get("members", {}):
            await message.reply_text(
                f"📭 <code>{html.escape(req_date)}</code> তারিখে এই ইউজারের কোনো ডাটা পাওয়া যায়নি।",
                parse_mode="HTML",
            )
            return True

        keyboard = [
            [
                InlineKeyboardButton("🆔 ONLY UID", callback_data=f"exec_del_ucd_ONLY_{target_uid}_{req_date}"),
                InlineKeyboardButton("📄 PAGE UID", callback_data=f"exec_del_ucd_PAGE_{target_uid}_{req_date}"),
            ]
        ]
        await message.reply_text(
            f"🎯 <b>Delete User + Category + Date</b>\n\n"
            f"{format_user_identity(target_uid)}\n"
            f"📅 <b>Date:</b> <code>{html.escape(req_date)}</code>\n\n"
            "কোন ক্যাটাগরির ডাটা ডিলিট করতে চান?",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="HTML",
        )
        return True

    elif waiting == "reject_bad_ids":
        context.user_data["waiting_for"] = None
        req_date = context.user_data.get("rej_target_date")
        cat_label = context.user_data.get("rej_target_cat", "ONLY UID")

        day_data = DATA["days"].get(req_date)
        if not day_data:
            await message.reply_text("🔴 নির্ধারিত তারিখের ডাটা পাওয়া যায়নি।")
            return True

        if text.lower() in ("0", "none", "no", "nai", "নাই"):
            raw_ids = []
        else:
            raw_ids = [line.strip() for line in text.splitlines() if line.strip().isdigit()]
            if not raw_ids:
                await message.reply_text("🚫 কোনো বৈধ আইডি পাওয়া যায়নি। আইডি না থাকলে <code>0</code> বা <code>none</code> লিখুন।", parse_mode="HTML")
                return True

        def get_member_cat_ids(mem_obj, target_cat):
            if target_cat == "ONLY UID":
                c_ids = list(mem_obj.get("only_all_ids", []))
                if not c_ids and mem_obj.get("only_uid_count", 0) > 0 and mem_obj.get("page_uid_count", 0) == 0:
                    c_ids = list(mem_obj.get("all_ids", []))
            else:
                c_ids = list(mem_obj.get("page_all_ids", []))
                if not c_ids and mem_obj.get("page_uid_count", 0) > 0 and mem_obj.get("only_uid_count", 0) == 0:
                    c_ids = list(mem_obj.get("all_ids", []))
            return c_ids

        # --- STEP 1: ROLLBACK PREVIOUS REPORT FOR THIS DATE + CATEGORY (IF EXISTS) ---
        rep_hist = DATA.setdefault("report_history", {})
        prev_report = rep_hist.get(req_date, {}).get(cat_label)
        deleted_old_msgs = 0
        failed_old_msgs = 0

        if prev_report:
            # 1a. Delete old report messages from all users' chats & admin chat
            for u_str, old_mid in prev_report.get("user_messages", {}).items():
                try:
                    await context.bot.delete_message(chat_id=int(u_str), message_id=int(old_mid))
                    deleted_old_msgs += 1
                except Exception:
                    failed_old_msgs += 1

            old_adm_chat = prev_report.get("admin_chat_id")
            old_adm_mid = prev_report.get("admin_message_id")
            if old_adm_chat and old_adm_mid:
                try:
                    await context.bot.delete_message(chat_id=int(old_adm_chat), message_id=int(old_adm_mid))
                except Exception:
                    pass

            # 1b. Restore previously rejected IDs in this category back to their original state
            for uid, mem in day_data.get("members", {}).items():
                mem.setdefault("rejected_ids", [])
                mem.setdefault("new_ids", [])
                mem.setdefault("duplicate_ids", [])
                cat_ids_set = set(get_member_cat_ids(mem, cat_label))
                prev_rej_in_cat = [u for u in mem["rejected_ids"] if u in cat_ids_set]

                if prev_rej_in_cat:
                    prev_rej_set = set(prev_rej_in_cat)
                    mem["rejected_ids"] = [u for u in mem["rejected_ids"] if u not in prev_rej_set]

                    rec_status_map = {}
                    for rec in day_data.get("id_records", []):
                        if rec.get("user_id") == str(uid) and rec.get("category") == cat_label and rec.get("uid") in prev_rej_set:
                            orig_st = rec.get("orig_status", "New")
                            rec["status"] = orig_st
                            rec_status_map[rec.get("uid")] = orig_st

                    for r_uid in prev_rej_in_cat:
                        restored_st = rec_status_map.get(r_uid, "New")
                        if restored_st == "Duplicate":
                            if r_uid not in mem["duplicate_ids"]:
                                mem["duplicate_ids"].append(r_uid)
                        else:
                            if r_uid not in mem["new_ids"]:
                                mem["new_ids"].append(r_uid)
                            if cat_label == "ONLY UID":
                                mem.setdefault("only_new_ids", [])
                                if r_uid not in mem["only_new_ids"]:
                                    mem["only_new_ids"].append(r_uid)
                            else:
                                mem.setdefault("page_new_ids", [])
                                if r_uid not in mem["page_new_ids"]:
                                    mem["page_new_ids"].append(r_uid)

                mem["rejected"] = len(mem["rejected_ids"])
                mem["new"] = len(mem["new_ids"])
                mem["duplicate"] = len(mem["duplicate_ids"])
                if cat_label == "ONLY UID":
                    mem["only_uid_count"] = len(mem.get("only_new_ids", []))
                else:
                    mem["page_uid_count"] = len(mem.get("page_new_ids", []))

        # --- STEP 2: APPLY NEW REJECTED IDs FOR THIS DATE + CATEGORY ---
        bad_set = set(raw_ids)
        found_count = 0

        if bad_set:
            for uid, mem in day_data.get("members", {}).items():
                mem.setdefault("rejected", 0)
                mem.setdefault("rejected_ids", [])
                cat_ids_set = set(get_member_cat_ids(mem, cat_label))

                for bad_id in raw_ids:
                    if bad_id in cat_ids_set:
                        found_count += 1
                        if bad_id in mem["new_ids"]:
                            mem["new_ids"].remove(bad_id)
                            mem["new"] = max(0, mem["new"] - 1)

                            if cat_label == "ONLY UID":
                                if bad_id in mem.get("only_new_ids", []):
                                    mem["only_new_ids"].remove(bad_id)
                                mem["only_uid_count"] = max(0, mem.get("only_uid_count", 0) - 1)
                            else:
                                if bad_id in mem.get("page_new_ids", []):
                                    mem["page_new_ids"].remove(bad_id)
                                mem["page_uid_count"] = max(0, mem.get("page_uid_count", 0) - 1)

                        elif bad_id in mem["duplicate_ids"]:
                            mem["duplicate_ids"].remove(bad_id)
                            mem["duplicate"] = max(0, mem["duplicate"] - 1)

                        for rec in day_data.get("id_records", []):
                            if (
                                rec.get("uid") == bad_id
                                and rec.get("user_id") == str(uid)
                                and rec.get("category") == cat_label
                            ):
                                if rec.get("status") != "Rejected":
                                    rec["orig_status"] = rec.get("status", "New")
                                rec["status"] = "Rejected"

                        if bad_id not in mem["rejected_ids"]:
                            mem["rejected"] += 1
                            mem["rejected_ids"].append(bad_id)

        save_db()

        eligible_members = []
        for target_uid, mem in day_data.get("members", {}).items():
            cat_ids = get_member_cat_ids(mem, cat_label)
            if cat_ids:
                eligible_members.append((target_uid, mem, cat_ids))

        if not eligible_members:
            await message.reply_text(
                f"📭 <code>{req_date}</code> তারিখে <b>{cat_label}</b> ক্যাটাগরিতে কোনো মেম্বারের আইডি পাওয়া যায়নি।",
                parse_mode="HTML",
            )
            return True

        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        green_font = Font(color="006100", bold=True)
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        red_font = Font(color="9C0006", bold=True)

        cat_tag = "ONLY_UID" if cat_label == "ONLY UID" else "PAGE_UID"
        sent_member_count = 0
        new_user_msg_map = {}

        for target_uid, mem, cat_ids in sorted(eligible_members, key=lambda x: x[0]):
            _, m_name, _ = resolve_user_details(target_uid, mem.get("name"), mem.get("username"))
            safe_name = "".join(c if c.isalnum() or c in (" ", "_", "-") else "_" for c in m_name).strip().replace(" ", "_") or target_uid

            rej_set = set(mem.get("rejected_ids", []))
            dup_set = set(mem.get("duplicate_ids", []))

            valid_count = 0
            rej_count = 0
            for u in cat_ids:
                if u in rej_set:
                    rej_count += 1
                else:
                    valid_count += 1

            u_only_r, u_page_r, _, _ = get_effective_user_rates(target_uid)
            rate_for_cat = u_only_r if cat_label == "ONLY UID" else u_page_r
            billable_new_count = sum(1 for u in cat_ids if u not in rej_set and u not in dup_set)
            cat_earned = billable_new_count * rate_for_cat

            def gen_member_report():
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Report"
                ws.append(["UID", "Status"])

                row_idx = 2
                for u in cat_ids:
                    is_rej = u in rej_set
                    ws.cell(row=row_idx, column=1, value=u)
                    ws.cell(row=row_idx, column=2, value="Rejected" if is_rej else "Valid")
                    uid_cell = ws.cell(row=row_idx, column=1)
                    if is_rej:
                        uid_cell.fill = red_fill
                        uid_cell.font = red_font
                    else:
                        uid_cell.fill = green_fill
                        uid_cell.font = green_font
                    row_idx += 1

                ws.column_dimensions["A"].width = 22
                ws.column_dimensions["B"].width = 14
                bio = io.BytesIO()
                wb.save(bio)
                bio.seek(0)
                return bio

            try:
                m_bio = await asyncio.to_thread(gen_member_report)
                replace_header = "🔄 <b>[আপডেটেড / রিপ্লেসড রিপোর্ট]</b>\n" if prev_report else ""
                caption_member = (
                    f"{replace_header}"
                    f"📊 প্রিয় <b>{html.escape(m_name)}</b>, আপনার <code>{req_date}</code> তারিখের (<b>{cat_label}</b>) ফাইলের রিপোর্ট তৈরি হয়েছে!\n\n"
                    f"✅ ভ্যালিড আইডি: {valid_count} টি\n"
                    f"❌ রিজেক্ট (ব্যাক) আইডি: {rej_count} টি\n"
                    f"💰 আপনার মোট পেমেন্ট: ৳{cat_earned:.2f}\n\n"
                    f"(আপনার ফাইলের ভ্যালিড আইডিগুলো সবুজ এবং রিজেক্ট আইডিগুলো লাল রঙে মার্ক করা ফাইলটি দেওয়া হলো) 👆🏻"
                )
                sent_doc = await context.bot.send_document(
                    chat_id=int(target_uid),
                    document=m_bio,
                    filename=f"Report_{safe_name}_{cat_tag}_{req_date}.xlsx",
                    caption=caption_member,
                    parse_mode="HTML",
                )
                new_user_msg_map[str(target_uid)] = sent_doc.message_id
                sent_member_count += 1
                await asyncio.sleep(0.1)
            except Exception as e:
                print(f"Member Report Send Error ({target_uid}):", e)

        replace_summary = ""
        if prev_report:
            replace_summary = (
                f"\n🔄 <b>রিপ্লেসমেন্ট তথ্য:</b>\n"
                f"🗑 আগের রিপোর্ট চ্যাট থেকে ডিলিট হয়েছে: <code>{deleted_old_msgs}</code> টি"
                + (f" (৪৮ ঘণ্টা পার হওয়ায় ডিলিট হয়নি: <code>{failed_old_msgs}</code> টি)" if failed_old_msgs else "")
                + "\n"
            )

        await message.reply_text(
            f"✅ <b>প্রসেসিং সম্পন্ন হয়েছে!</b>\n\n"
            f"📅 <b>Date:</b> <code>{req_date}</code>\n"
            f"🏷 <b>Category:</b> {cat_label}\n"
            f"📥 সাবমিট রিজেক্ট আইডি: <code>{len(raw_ids)}</code> টি (ডাটাবেজে মিলেছে: <code>{found_count}</code> টি)\n"
            f"👥 মোট রিপোর্ট পাঠানো হয়েছে: <code>{sent_member_count}</code> জন মেম্বারকে:{replace_summary}",
            parse_mode="HTML",
        )

        def gen_admin_full_report():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = f"{cat_tag}_{req_date}"[:31]
            ws.append(["UID", "Name"])

            row_idx = 2
            for uid_k, mem, cat_ids in sorted(eligible_members, key=lambda x: x[0]):
                _, m_name, _ = resolve_user_details(uid_k, mem.get("name"), mem.get("username"))
                rej_set = set(mem.get("rejected_ids", []))
                for u in cat_ids:
                    is_rej = u in rej_set
                    ws.cell(row=row_idx, column=1, value=u)
                    ws.cell(row=row_idx, column=2, value=m_name)
                    uid_cell = ws.cell(row=row_idx, column=1)
                    if is_rej:
                        uid_cell.fill = red_fill
                        uid_cell.font = red_font
                    else:
                        uid_cell.fill = green_fill
                        uid_cell.font = green_font
                    row_idx += 1

            ws.column_dimensions["A"].width = 22
            ws.column_dimensions["B"].width = 26
            bio = io.BytesIO()
            wb.save(bio)
            bio.seek(0)
            return bio

        adm_msg_id = None
        try:
            adm_bio = await asyncio.to_thread(gen_admin_full_report)
            adm_doc = await message.reply_document(
                document=adm_bio,
                filename=f"Admin_Full_Report_{cat_tag}_{req_date}.xlsx",
                caption=f"📊 <b>Admin Full Report ({cat_label} | {req_date})</b>\n(ভ্যালিড আইডি সবুজ এবং রিজেক্ট আইডি লাল রঙে মার্ক করা হয়েছে)",
                parse_mode="HTML",
            )
            adm_msg_id = adm_doc.message_id
        except Exception as e:
            print(f"Admin Full Report Send Error ({req_date}):", e)

        # Save report_history so future replacements know exact message IDs and status
        rep_hist.setdefault(req_date, {})[cat_label] = {
            "sent_at": datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S"),
            "user_messages": new_user_msg_map,
            "admin_chat_id": message.chat_id,
            "admin_message_id": adm_msg_id,
        }
        save_db()

        return True

    elif waiting == "set_price_only":
        context.user_data["waiting_for"] = None
        try:
            val = float(text)
            DATA["settings"]["price_only_uid"] = val
            save_db()
            await message.reply_text(f"🟢 <b>ONLY UID</b> এর প্রাইস সেট করা হয়েছে: <code>{val} BDT</code>", parse_mode="HTML")
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যা বা দশমিক লিখুন।")
        return True

    elif waiting == "set_price_page":
        context.user_data["waiting_for"] = None
        try:
            val = float(text)
            DATA["settings"]["price_page_uid"] = val
            save_db()
            await message.reply_text(f"🟢 <b>PAGE UID</b> এর প্রাইস সেট করা হয়েছে: <code>{val} BDT</code>", parse_mode="HTML")
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যা বা দশমিক লিখুন।")
        return True

    elif waiting == "set_work_schedule_time":
        context.user_data["waiting_for"] = None
        parts = text.split("-")
        if len(parts) == 2:
            DATA["settings"]["start_time"] = parts[0].strip()
            DATA["settings"]["end_time"] = parts[1].strip()
            save_db()
            await message.reply_text(
                f"🟢 কাজের সময়সীমা আপডেট করা হয়েছে: <code>{html.escape(parts[0].strip())} - {html.escape(parts[1].strip())}</code>",
                parse_mode="HTML",
            )
        else:
            await message.reply_text("🔴 সঠিক ফরম্যাটে সময় লিখুন (যেমন: 10:00-22:00)।")
        return True

    elif waiting == "set_pay_template":
        context.user_data["waiting_for"] = None
        DATA["settings"]["payment_msg_template"] = text
        save_db()
        await message.reply_text("🟢 পেমেন্ট মেসেজ টেমপ্লেট আপডেট করা হয়েছে।", parse_mode="HTML")
        return True

    elif waiting == "view_custom_date":
        context.user_data["waiting_for"] = None
        req_date = text
        day_data = DATA["days"].get(req_date)
        if not day_data or not day_data["members"]:
            await message.reply_text(f"📭 <code>{html.escape(req_date)}</code> তারিখে কোনো সাবমিশন পাওয়া যায়নি।", parse_mode="HTML")
            return True

        blocks = [
            f"<b>📊 SUBMISSION REPORT FOR: {html.escape(req_date)}</b>",
            "━━━━━━━━━━━━━━━━━━━━\n",
        ]
        total_r = total_n = total_d = total_rej = 0
        for uid, mem in day_data["members"].items():
            if mem["received"] > 0:
                earned = calculate_member_earned(mem, uid=uid)
                pay_st = get_user_payment_status(uid, req_date)
                total_r += mem["received"]
                total_n += mem["new"]
                total_d += mem["duplicate"]
                rej_c = mem.get("rejected", 0)
                total_rej += rej_c
                o_cnt = mem.get("only_uid_count", 0)
                p_cnt = mem.get("page_uid_count", 0)

                blocks.append(
                    f"{format_user_identity(uid, mem.get('name'), mem.get('username'), include_uid=False)}\n"
                    f"📥 Total Received: <code>{mem['received']}</code>\n"
                    f"🟢 New IDs: <code>{mem['new']}</code> (Only: {o_cnt} | Page: {p_cnt})\n"
                    f"♻️ Duplicate IDs: <code>{mem['duplicate']}</code>\n"
                    f"🚫 Rejected IDs: <code>{rej_c}</code>\n"
                    f"💰 Earned Amount: <code>{earned:.2f} BDT</code> ({pay_st})\n"
                    f"────────────────────"
                )

        blocks.append(
            "━━━━━━━━━━━━━━━━━━━━\n"
            f"📦 <b>Total Received:</b> <code>{total_r}</code>\n"
            f"🟢 <b>Total New:</b> <code>{total_n}</code>\n"
            f"♻️ <b>Total Duplicate:</b> <code>{total_d}</code>\n"
            f"🚫 <b>Total Rejected:</b> <code>{total_rej}</code>"
        )
        await send_chunked_html(message.reply_text, blocks, separator="\n")
        return True

    elif waiting == "export_custom_date":
        context.user_data["waiting_for"] = None
        req_date = text
        day_data = DATA["days"].get(req_date)
        if not day_data or not day_data["members"]:
            await message.reply_text(f"📭 <code>{html.escape(req_date)}</code> তারিখে কোনো ডাটা নেই।", parse_mode="HTML")
            return True

        def gen_excel():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = req_date
            ws.append(["Date", "User ID", "Name", "Username", "Received", "New", "Only UID", "Page UID", "Duplicate", "Rejected", "Earned BDT", "Payment Info", "Payment Status"])
            for u_id, mem in day_data["members"].items():
                if mem["received"] > 0:
                    earned = calculate_member_earned(mem, uid=u_id)
                    pay_st = get_user_payment_status(u_id, req_date)
                    pay_dets = DATA["user_payment_details"].get(str(u_id), {})
                    pay_str = ", ".join([f"{m}: {n}" for m, n in pay_dets.items()]) if isinstance(pay_dets, dict) and pay_dets else "Not Set"
                    ws.append([req_date, u_id, mem["name"], mem.get("username", ""), mem["received"], mem["new"], mem.get("only_uid_count", 0), mem.get("page_uid_count", 0), mem["duplicate"], mem.get("rejected", 0), earned, pay_str, pay_st])
            bio = io.BytesIO()
            wb.save(bio)
            bio.seek(0)
            return bio

        excel_bio = await asyncio.to_thread(gen_excel)
        await message.reply_document(
            document=excel_bio,
            filename=f"report_{req_date}.xlsx",
            caption=f"📊 Report for {req_date}",
        )
        return True

    elif waiting == "view_user_hist":
        context.user_data["waiting_for"] = None
        target_uid = text
        dates = sorted(DATA["days"].keys(), reverse=True)
        blocks = [f"<b>👤 USER HISTORY</b>\n\n{format_user_identity(target_uid)}\n"]
        found = False

        for d_date in dates:
            mem = DATA["days"][d_date]["members"].get(target_uid)
            if mem:
                found = True
                rej_c = mem.get("rejected", 0)
                earned = calculate_member_earned(mem, uid=target_uid)
                pay_st = get_user_payment_status(target_uid, d_date)
                blocks.append(
                    f"📅 <code>{d_date}</code>\n"
                    f"  📥 Total: <code>{mem['received']}</code> | 🟢 New: <code>{mem['new']}</code> (Only: {mem.get('only_uid_count', 0)}, Page: {mem.get('page_uid_count', 0)})\n"
                    f"  ♻️ Dup: <code>{mem['duplicate']}</code> | 🚫 Rej: <code>{rej_c}</code>\n"
                    f"  💰 Earned: <code>{earned:.2f} BDT</code> ({pay_st})\n"
                )

        if found:
            await send_chunked_html(message.reply_text, blocks, separator="\n")
        else:
            await message.reply_text("🔴 এই ইউজার আইডির কোনো রেকর্ড পাওয়া যায়নি।")
        return True

    elif waiting == "del_hist_date":
        context.user_data["waiting_for"] = None
        input_val = text
        if input_val in DATA["days"]:
            del DATA["days"][input_val]
            save_db()
            await message.reply_text(f"🗑️ <code>{html.escape(input_val)}</code> তারিখের সমস্ত হিস্ট্রি সফলভাবে ডিলিট করা হয়েছে।", parse_mode="HTML")
        else:
            await message.reply_text("🔴 প্রদত্ত তারিখ ডাটাবেজে পাওয়া যায়নি।")
        return True

    elif waiting == "del_hist_user":
        context.user_data["waiting_for"] = None
        input_val = text
        deleted = False
        for d_date in DATA["days"]:
            if input_val in DATA["days"][d_date]["members"]:
                del DATA["days"][d_date]["members"][input_val]
                deleted = True
            if "id_records" in DATA["days"][d_date]:
                DATA["days"][d_date]["id_records"] = [
                    r for r in DATA["days"][d_date]["id_records"] if str(r.get("user_id")) != str(input_val)
                ]
        if deleted:
            save_db()
            await message.reply_text(
                f"🗑 সফলভাবে ডিলিট করা হয়েছে!\n\n{format_user_identity(input_val)}",
                parse_mode="HTML",
            )
        else:
            await message.reply_text("🔴 প্রদত্ত ইউজার আইডি ডাটাবেজে পাওয়া যায়নি।")
        return True

    elif waiting == "add_rcv":
        context.user_data["waiting_for"] = None
        try:
            cid = int(text)
            if cid not in DATA["settings"]["target_chat_ids"]:
                DATA["settings"]["target_chat_ids"].append(cid)
                save_db()
                await message.reply_text(f"🟢 সফলভাবে রিসিভার চ্যাট আইডি যোগ করা হয়েছে: <code>{cid}</code>", parse_mode="HTML")
            else:
                await message.reply_text("⚠️ এই আইডিটি ইতিমধ্যে লিস্টে আছে।")
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যাসূচক চ্যাট আইডি দিন।")
        return True

    elif waiting == "rem_rcv":
        context.user_data["waiting_for"] = None
        try:
            cid = int(text)
            if cid in DATA["settings"]["target_chat_ids"]:
                DATA["settings"]["target_chat_ids"].remove(cid)
                save_db()
                await message.reply_text(f"🟢 রিসিভার আইডি রিমুভ করা হয়েছে: <code>{cid}</code>", parse_mode="HTML")
            else:
                await message.reply_text("🔴 এই আইডিটি লিস্টে পাওয়া যায়নি।")
        except ValueError:
            await message.reply_text("🔴 সঠিক আইডি দিন।")
        return True

    elif waiting == "set_limit":
        context.user_data["waiting_for"] = None
        try:
            limit = int(text)
            DATA["settings"]["min_ids_limit"] = limit
            save_db()
            await message.reply_text(f"🟢 মিনিমাম আইডি লিমিট সেট করা হয়েছে: <code>{limit}</code> টি", parse_mode="HTML")
        except ValueError:
            await message.reply_text("🔴 সঠিক সংখ্যা দিন।")
        return True

    elif waiting == "set_batch_size":
        context.user_data["waiting_for"] = None
        try:
            bsize = int(text)
            if bsize < 1 or bsize > 200:
                raise ValueError("Out of range")
            DATA["settings"]["receiver_batch_size"] = bsize
            save_db()
            await message.reply_text(f"🟢 রিসিভার ব্যাচ সাইজ সেট করা হয়েছে: <code>{bsize}</code> টি আইডি/ব্যাচ", parse_mode="HTML")
        except ValueError:
            await message.reply_text("🔴 ১ থেকে ২০০ এর মধ্যে সঠিক সংখ্যা দিন।")
        return True

    elif waiting == "ban_user":
        context.user_data["waiting_for"] = None
        try:
            bid = int(text)
            if bid in DATA["banned_users"]:
                DATA["banned_users"].remove(bid)
                save_db()
                await message.reply_text(f"🟢 ইউজারকে আনব্যান করা হয়েছে:\n{format_user_identity(bid)}", parse_mode="HTML")
            else:
                DATA["banned_users"].append(bid)
                save_db()
                await message.reply_text(f"🚫 ইউজারকে ব্যান করা হয়েছে:\n{format_user_identity(bid)}", parse_mode="HTML")
        except ValueError:
            await message.reply_text("🔴 সঠিক ইউজার আইডি দিন।")
        return True

    return False


async def check_payment_set(user, update_msg):
    uid_str = str(user.id)
    pay_info = DATA["user_payment_details"].get(uid_str)
    if not pay_info or not isinstance(pay_info, dict) or not any(pay_info.values()):
        await update_msg.reply_text(
            "⚠️ <b>পেমেন্ট নম্বর সেট করা হয়নি!</b>\n\n"
            "আইডি জমা দেওয়ার আগে দয়া করে আপনার পেমেন্ট নম্বর সেট করুন।\n"
            "👉 পেমেন্ট নম্বর সেট করতে <b>/setpayment</b> কমান্ড দিন।",
            parse_mode="HTML",
        )
        return False
    return True


async def receive_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    message = update.effective_message
    if not user or not message:
        return

    register_user_info(user)
    uid_str = str(user.id)
    text = message.text or ""

    if message.document and is_bot_admin(user.id):
        doc = message.document
        if doc.file_name and doc.file_name.endswith(".json"):
            file = await context.bot.get_file(doc.file_id)
            bio = io.BytesIO()
            await file.download_to_memory(bio)
            bio.seek(0)
            try:
                backup_data = json.loads(bio.read().decode("utf-8"))
                if not isinstance(backup_data, dict):
                    raise ValueError("Invalid JSON format")

                if isinstance(backup_data.get("registered_users"), dict):
                    DATA["registered_users"].update(backup_data["registered_users"])

                if isinstance(backup_data.get("user_payment_details"), dict):
                    DATA["user_payment_details"].update(backup_data["user_payment_details"])

                if isinstance(backup_data.get("user_custom_rates"), dict):
                    DATA["user_custom_rates"].update(backup_data["user_custom_rates"])

                if isinstance(backup_data.get("user_languages"), dict):
                    DATA["user_languages"].update(backup_data["user_languages"])

                if isinstance(backup_data.get("banned_users"), list):
                    existing_bans = set(DATA.get("banned_users", []))
                    existing_bans.update(backup_data["banned_users"])
                    DATA["banned_users"] = list(existing_bans)

                if isinstance(backup_data.get("pending_submissions"), dict):
                    DATA["pending_submissions"].update(backup_data["pending_submissions"])

                if isinstance(backup_data.get("payments"), dict):
                    DATA["payments"].update(backup_data["payments"])

                if isinstance(backup_data.get("days"), dict):
                    for d_date, d_val in backup_data["days"].items():
                        if not isinstance(d_val, dict):
                            continue
                        if d_date not in DATA["days"]:
                            DATA["days"][d_date] = d_val
                        else:
                            cur_day = DATA["days"][d_date]
                            cur_day.setdefault("ids", [])
                            cur_day.setdefault("id_records", [])
                            cur_day.setdefault("members", {})
                            for x_id in d_val.get("ids", []):
                                if x_id not in cur_day["ids"]:
                                    cur_day["ids"].append(x_id)
                            cur_day["id_records"].extend(d_val.get("id_records", []))
                            for m_uid, m_val in d_val.get("members", {}).items():
                                if m_uid not in cur_day["members"]:
                                    cur_day["members"][m_uid] = m_val

                        for m_uid, m_val in d_val.get("members", {}).items():
                            if m_uid not in DATA["registered_users"] and m_val.get("name"):
                                DATA["registered_users"][m_uid] = {
                                    "name": m_val["name"],
                                    "username": m_val.get("username", ""),
                                }

                save_db()
                await message.reply_text(
                    "✅ <b>ডাটাবেজ রিস্টোর সফল হয়েছে!</b>\n\n"
                    "🛡️ বটের Settings, Admin IDs, Receivers ও নতুন ফিচারগুলো অপরিবর্তিত রেখে শুধুমাত্র ইউজার ডাটা ও পুরোনো তারিখের হিস্ট্রি রিস্টোর করা হয়েছে।",
                    parse_mode="HTML",
                )
                return
            except Exception as e:
                await message.reply_text(f"🚫 ডাটাবেজ রিস্টোর ব্যর্থ হয়েছে: {e}")
                return

    if user.id in DATA["banned_users"]:
        return

    if DATA["settings"]["maintenance"] and not is_bot_admin(user.id):
        await message.reply_text("🛠️ বট বর্তমানে মেনটেইনেন্স মোডে আছে।")
        return

    if is_bot_admin(user.id) and text == "👑 অ্যাডমিন প্যানেল":
        await admin(update, context)
        return

    if context.user_data.get("waiting_for"):
        handled = await handle_admin_inputs(update, context)
        if handled:
            return

    active_chats = DATA.get("active_support_chats", {})
    if not is_bot_admin(user.id) and uid_str in active_chats:
        admin_ids = DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID])
        user_ident = format_user_identity(user.id, user.full_name, user.username)
        admin_kb = [
            [InlineKeyboardButton("💬 Reply to User", callback_data=f"adm_reply_supp_{uid_str}")],
            [InlineKeyboardButton("🛑 End Support Chat", callback_data=f"end_supp_{uid_str}")],
        ]
        sent_any = False
        for adm_id in admin_ids:
            try:
                await forward_any_media(
                    context.bot,
                    adm_id,
                    message,
                    prefix_html=f"📩 <b>Support Request:</b>\n{user_ident}\n\n",
                    reply_markup=InlineKeyboardMarkup(admin_kb),
                )
                sent_any = True
            except Exception:
                pass
        if sent_any:
            await message.reply_text("✅ আপনার বার্তা অ্যাডমিনের কাছে পাঠানো হয়েছে।")
        return

    if not await is_joined(user.id, context):
        await require_join(update, context)
        return

    ids = []
    file_info = None

    if message.document:
        doc = message.document
        fname = (doc.file_name or "").lower()
        if fname.endswith(".xlsx"):
            try:
                tg_file = await context.bot.get_file(doc.file_id)
                bio = io.BytesIO()
                await tg_file.download_to_memory(bio)
                ids = await asyncio.to_thread(extract_uids_from_xlsx, bio.getvalue())
                file_info = {"document_id": doc.file_id, "file_name": doc.file_name}
                if not ids:
                    await message.reply_text("⚠️ এই <code>.xlsx</code> ফাইলের ভেতরে কোনো বৈধ UID পাওয়া যায়নি।", parse_mode="HTML")
                    return
            except Exception as e:
                await message.reply_text(f"🚫 এক্সেল ফাইলটি পড়া যায়নি: {e}")
                return
        else:
            return
    elif text:
        ids = extract_uids_from_text(text)
        if not ids:
            return
    else:
        return

    if not is_bot_admin(user.id):
        if not await check_payment_set(user, message):
            return

        if not is_work_time():
            st = DATA["settings"].get("start_time", "10:00")
            et = DATA["settings"].get("end_time", "22:00")
            await message.reply_text(
                f"🚫 <b>কাজের সময়সূচী বন্ধ রয়েছে!</b>\n\n⏰ <b>কাজের সময়:</b> {st} থেকে {et} পর্যন্ত।\n⌛ নির্ধারিত সময়ে আইডি জমা দিন।",
                parse_mode="HTML",
            )
            return

    await ask_category_selection(update, context, ids, file_info=file_info)


async def ask_category_selection(update: Update, context: ContextTypes.DEFAULT_TYPE, ids, file_info=None):
    only_on = DATA["settings"].get("only_uid_enabled", True)
    page_on = DATA["settings"].get("page_uid_enabled", True)
    user = update.effective_user
    msg = update.effective_message

    if not only_on and not page_on:
        await msg.reply_text(
            "🚫 <b>বর্তমানে সব ধরনের ID সাবমিশন (ONLY UID এবং PAGE UID) সাময়িকভাবে বন্ধ রয়েছে!</b>\n\n"
            "অ্যাডমিন ক্যাটাগরি চালু করলে পুনরায় জমা দিতে পারবেন।",
            parse_mode="HTML",
        )
        return

    if only_on and not page_on:
        await msg.reply_text("✅ স্বয়ংক্রিয়ভাবে নির্বাচিত ক্যাটাগরি: <b>ONLY UID</b>", parse_mode="HTML")
        await handle_incoming_data(user, ids, "ONLY UID", context, msg, file_info)
        return

    if page_on and not only_on:
        await msg.reply_text("✅ স্বয়ংক্রিয়ভাবে নির্বাচিত ক্যাটাগরি: <b>PAGE UID</b>", parse_mode="HTML")
        await handle_incoming_data(user, ids, "PAGE UID", context, msg, file_info)
        return

    sub_temp_id = f"temp_{user.id}_{int(datetime.now().timestamp())}"
    context_map = getattr(ask_category_selection, "temp_submissions", {})
    context_map[sub_temp_id] = {"ids": ids, "file_info": file_info}
    ask_category_selection.temp_submissions = context_map

    keyboard = [
        [
            InlineKeyboardButton("🆔 ONLY UID", callback_data=f"cat_sel_ONLY_{sub_temp_id}"),
            InlineKeyboardButton("📄 PAGE UID", callback_data=f"cat_sel_PAGE_{sub_temp_id}"),
        ]
    ]

    await msg.reply_text(
        f"🏷️ আপনি <code>{len(ids)}</code> টি আইডি পাঠিয়েছেন। অনুগ্রহ করে ক্যাটাগরি সিলেক্ট করুন:",
        reply_markup=InlineKeyboardMarkup(keyboard),
        parse_mode="HTML",
    )


# ================= EXCEL DOWNLOAD HELPER =================

def build_filtered_ids_excel(date_str, cat_filter="ALL", target_uid=None, status_filter="ALL"):
    day_data = DATA["days"].get(date_str)
    if not day_data:
        return None, 0

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{cat_filter}_{status_filter}"[:31]
    ws.append(["UID", "User ID", "User Name", "Username", "Category", "Status"])

    rows = []
    id_records = day_data.get("id_records", [])
    if id_records:
        for rec in id_records:
            u_id = str(rec.get("user_id", ""))
            if target_uid and u_id != str(target_uid):
                continue
            cat = rec.get("category", "ONLY UID")
            st = rec.get("status", "Submitted")
            if cat_filter == "ONLY" and cat != "ONLY UID":
                continue
            if cat_filter == "PAGE" and cat != "PAGE UID":
                continue
            if status_filter == "NEW" and st != "New":
                continue
            if status_filter == "REJ" and st != "Rejected":
                continue

            reg = DATA.get("registered_users", {}).get(u_id, {})
            u_name = rec.get("user_name") or reg.get("name") or f"User_{u_id}"
            u_un = rec.get("username") or reg.get("username") or ""
            rows.append([rec.get("uid", ""), u_id, u_name, u_un, cat, st])
    else:
        for u_id, mem in day_data.get("members", {}).items():
            if target_uid and str(u_id) != str(target_uid):
                continue
            reg = DATA.get("registered_users", {}).get(str(u_id), {})
            u_name = mem.get("name") or reg.get("name") or f"User_{u_id}"
            u_un = mem.get("username") or reg.get("username") or ""
            only_set = set(mem.get("only_all_ids", []))
            page_set = set(mem.get("page_all_ids", []))
            new_set = set(mem.get("new_ids", []))
            dup_set = set(mem.get("duplicate_ids", []))
            rej_set = set(mem.get("rejected_ids", []))

            for item_uid in mem.get("all_ids", []):
                if item_uid in only_set:
                    cat = "ONLY UID"
                elif item_uid in page_set:
                    cat = "PAGE UID"
                elif mem.get("page_uid_count", 0) > 0 and mem.get("only_uid_count", 0) == 0:
                    cat = "PAGE UID"
                else:
                    cat = "ONLY UID"

                st = "Rejected" if item_uid in rej_set else ("New" if item_uid in new_set else ("Duplicate" if item_uid in dup_set else "Submitted"))

                if cat_filter == "ONLY" and cat != "ONLY UID":
                    continue
                if cat_filter == "PAGE" and cat != "PAGE UID":
                    continue
                if status_filter == "NEW" and st != "New":
                    continue
                if status_filter == "REJ" and st != "Rejected":
                    continue

                rows.append([item_uid, str(u_id), u_name, u_un, cat, st])

    if not rows:
        return None, 0

    for r in rows:
        ws.append(r)

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio, len(rows)


# ================= CLEAN SUB-MENU ADMIN PANEL =================

async def admin(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    context.user_data.clear()

    if not is_bot_admin(user.id):
        await update.effective_message.reply_text("🚫 আপনার এই কমান্ডটি ব্যবহার করার অনুমতি নেই।")
        return

    keyboard = [
        [InlineKeyboardButton("📊 Reports & Summary", callback_data="cat_reports")],
        [InlineKeyboardButton("💵 Price & Payment Control", callback_data="cat_pricing")],
        [InlineKeyboardButton("🛠️ ID & Data Management", callback_data="cat_id_mgt")],
        [InlineKeyboardButton("⚙️ Bot System Settings", callback_data="cat_sys_settings")],
        [InlineKeyboardButton("👥 User & Receiver Control", callback_data="cat_user_control")],
    ]

    text = "👑 <b>MAIN ADMIN CONTROL PANEL</b>\n\nযে ক্যাটাগরির কাজ করতে চান নিচের বাটন থেকে সিলেক্ট করুন:"

    if update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
    else:
        await update.effective_message.reply_text(text, reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")


async def render_sys_settings(query):
    s = DATA["settings"]
    status_icon = "🔴 OFF" if s["maintenance"] else "🟢 ON"
    approval_icon = "🟢 ON" if s["approval_mode"] else "⚡ Direct"
    live_chk_icon = "🟢 ON" if s.get("live_check_enabled", True) else "🔴 OFF"
    only_cat_icon = "🟢 ON" if s.get("only_uid_enabled", True) else "🔴 OFF"
    page_cat_icon = "🟢 ON" if s.get("page_uid_enabled", True) else "🔴 OFF"
    mode_icon = "🔄 All-Time" if s["duplicate_mode"] == "all_time" else "📅 Daily"
    sch_icon = "🟢 ON" if s.get("work_schedule_enabled") else "🔴 OFF"
    file_toggle_icon = "🟢 ON" if s.get("send_live_check_file", True) else "🔴 OFF"
    bsize = s.get("receiver_batch_size", 15)

    keyboard = [
        [InlineKeyboardButton(f"🔍 Live UID Check: {live_chk_icon}", callback_data="adm_toggle_live_check")],
        [
            InlineKeyboardButton(f"🆔 ONLY UID: {only_cat_icon}", callback_data="adm_toggle_only_cat"),
            InlineKeyboardButton(f"📄 PAGE UID: {page_cat_icon}", callback_data="adm_toggle_page_cat"),
        ],
        [InlineKeyboardButton(f"🛡️ Approval Mode: {approval_icon}", callback_data="adm_toggle_approval")],
        [InlineKeyboardButton(f"🛠️ Bot Status: {status_icon}", callback_data="adm_toggle_maint")],
        [InlineKeyboardButton(f"⚙️ Dup Check Mode: {mode_icon}", callback_data="adm_toggle_mode")],
        [InlineKeyboardButton(f"⏰ Work Schedule: {sch_icon}", callback_data="adm_toggle_schedule")],
        [InlineKeyboardButton(f"📁 Live Check File: {file_toggle_icon}", callback_data="adm_toggle_live_file")],
        [InlineKeyboardButton(f"📦 Batch Size: {bsize} IDs", callback_data="adm_set_batch_size"), InlineKeyboardButton("🔢 Min Limit", callback_data="adm_limit")],
        [InlineKeyboardButton("🕒 Set Work Hours", callback_data="adm_set_schedule_time"), InlineKeyboardButton("📢 Manage Channels", callback_data="adm_channels_menu")],
        [InlineKeyboardButton("🔙 Back to Main Menu", callback_data="cat_main")],
    ]
    await query.edit_message_text(
        "⚙️ <b>BOT SYSTEM SETTINGS</b>\n\nবটের গ্লোবাল সেটিংস ও ক্যাটাগরি কন্ট্রোল পরিবর্তন করুন:",
        reply_markup=InlineKeyboardMarkup(keyboard),
        parse_mode="HTML",
    )


async def render_unpaid_list(query_or_msg, page=0):
    unpaid_items = []
    for d_date in sorted(DATA["days"].keys(), reverse=True):
        d_val = DATA["days"][d_date]
        for uid, mem in d_val["members"].items():
            if mem["received"] > 0 and get_user_payment_status(uid, d_date) == "Unpaid":
                earned = calculate_member_earned(mem, uid=uid)
                unpaid_items.append((uid, d_date, mem["name"], earned))

    if not unpaid_items:
        txt = "🎉 বর্তমানে কোনো Unpaid পেমেন্ট বাকি নেই!"
        if hasattr(query_or_msg, "edit_message_text"):
            await query_or_msg.edit_message_text(txt, parse_mode="HTML")
        else:
            await query_or_msg.reply_text(txt, parse_mode="HTML")
        return

    per_page = 12
    total_items = len(unpaid_items)
    total_pages = max(1, (total_items + per_page - 1) // per_page)
    page = max(0, min(page, total_pages - 1))

    start_idx = page * per_page
    end_idx = start_idx + per_page
    slice_items = unpaid_items[start_idx:end_idx]

    unpaid_buttons = []
    for uid, d_date, m_name, earned in slice_items:
        btn_text = f"👤 {m_name} ({uid}) | 📅 {d_date} | 💰 {earned:.2f} BDT"
        unpaid_buttons.append([InlineKeyboardButton(btn_text, callback_data=f"paydet_{uid}_{d_date}_{page}")])

    nav_row = []
    if page > 0:
        nav_row.append(InlineKeyboardButton("⬅️ Previous", callback_data=f"unpaid_page_{page - 1}"))
    nav_row.append(InlineKeyboardButton(f"📄 Page {page + 1}/{total_pages}", callback_data="noop_page"))
    if page < total_pages - 1:
        nav_row.append(InlineKeyboardButton("Next ➡️", callback_data=f"unpaid_page_{page + 1}"))
    unpaid_buttons.append(nav_row)

    unpaid_buttons.append([InlineKeyboardButton("🔙 Back", callback_data="cat_pricing")])
    txt = (
        f"💳 <b>SMART UNPAID PAYMENT LIST</b>\n"
        f"📊 মোট Unpaid এন্ট্রি: <code>{total_items}</code> টি (পৃষ্ঠা {page + 1}/{total_pages})\n\n"
        "যে ইউজারের পেমেন্ট ডিটেইলস দেখতে চান তার ওপর ক্লিক করুন:"
    )
    if hasattr(query_or_msg, "edit_message_text"):
        await query_or_msg.edit_message_text(txt, reply_markup=InlineKeyboardMarkup(unpaid_buttons), parse_mode="HTML")
    else:
        await query_or_msg.reply_text(txt, reply_markup=InlineKeyboardMarkup(unpaid_buttons), parse_mode="HTML")


async def admin_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    user = update.effective_user
    register_user_info(user)

    try:
        await query.answer()
    except Exception:
        pass

    data = query.data

    try:
        if data == "noop_page":
            return

        if data.startswith("end_supp_"):
            target_uid = data.replace("end_supp_", "")
            active_chats = DATA.get("active_support_chats", {})
            if target_uid in active_chats:
                del active_chats[target_uid]
                save_db()
                try:
                    await context.bot.send_message(
                        chat_id=int(target_uid),
                        text="🛑 <b>আপনার লাইভ সাপোর্ট চ্যাট সেশনটি বন্ধ করা হয়েছে।</b>\nআবার কথা বলতে /support কমান্ড দিন।",
                        parse_mode="HTML",
                    )
                except Exception:
                    pass
                for adm_id in DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID]):
                    try:
                        await context.bot.send_message(
                            chat_id=adm_id,
                            text=f"🛑 ইউজারের সাপোর্ট চ্যাট বন্ধ করা হয়েছে:\n{format_user_identity(target_uid)}",
                            parse_mode="HTML",
                        )
                    except Exception:
                        pass
            if context.user_data.get("replying_support_uid") == target_uid:
                context.user_data["waiting_for"] = None
                context.user_data["replying_support_uid"] = None
            try:
                await query.edit_message_text("🛑 Support Chat Ended.")
            except Exception:
                pass
            return

        if data.startswith("adm_reply_supp_"):
            if not is_bot_admin(user.id):
                return
            target_uid = data.replace("adm_reply_supp_", "")
            if target_uid not in DATA.get("active_support_chats", {}):
                await query.message.reply_text("⚠️ এই সাপোর্ট চ্যাট সেশনটি ইতিমধ্যে বন্ধ হয়ে গেছে।")
                return
            context.user_data["waiting_for"] = "adm_live_chat_reply"
            context.user_data["replying_support_uid"] = target_uid
            end_kb = [[InlineKeyboardButton("🛑 End Support Chat", callback_data=f"end_supp_{target_uid}")]]
            await query.message.reply_text(
                f"💬 <b>LIVE SUPPORT REPLY MODE</b>\n\n"
                f"{format_user_identity(target_uid)}\n\n"
                "টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ফাইল বা স্টিকার যা পাঠাবেন সরাসরি ইউজারের কাছে যাবে:",
                reply_markup=InlineKeyboardMarkup(end_kb),
                parse_mode="HTML",
            )
            return

        if data.startswith("setlang_"):
            lang_code = data.replace("setlang_", "")
            DATA["user_languages"][str(user.id)] = lang_code
            save_db()
            msg_txt = "✅ ভাষা সফলভাবে পরিবর্তন করা হয়েছে!" if lang_code == "bn" else "✅ Language updated successfully!"
            await query.edit_message_text(msg_txt)
            return

        if data.startswith("setpaym_"):
            method = data.replace("setpaym_", "")
            context.user_data["selected_pay_method"] = method
            context.user_data["waiting_for"] = "user_enter_pay_num"
            await query.edit_message_text(
                f"💳 <b>{method}</b> সিলেক্ট করেছেন। এবার আপনার {method} নম্বরটি লিখে পাঠান:",
                parse_mode="HTML",
            )
            return

        if data.startswith("cat_sel_"):
            parts = data.split("_", 3)
            cat_type = parts[2]
            sub_temp_id = parts[3]

            category_name = "ONLY UID" if cat_type == "ONLY" else "PAGE UID"

            if category_name == "ONLY UID" and not DATA["settings"].get("only_uid_enabled", True):
                await query.edit_message_text("🚫 ONLY UID ক্যাটাগরি বর্তমানে বন্ধ রয়েছে।")
                return
            if category_name == "PAGE UID" and not DATA["settings"].get("page_uid_enabled", True):
                await query.edit_message_text("🚫 PAGE UID ক্যাটাগরি বর্তমানে বন্ধ রয়েছে।")
                return

            context_map = getattr(ask_category_selection, "temp_submissions", {})
            temp_data = context_map.get(sub_temp_id)

            if not temp_data:
                await query.edit_message_text("⚠️ অনুরোধের সময়সীমা পার হয়ে গেছে। পুনরায় পাঠান।")
                return

            del context_map[sub_temp_id]

            await query.edit_message_text(f"✅ Selected Category: <b>{category_name}</b>", parse_mode="HTML")
            await handle_incoming_data(user, temp_data["ids"], category_name, context, query.message, temp_data["file_info"])
            return

        if not is_bot_admin(user.id):
            return

        context.user_data.clear()

        if data == "cat_main":
            await admin(update, context)
            return

        if data == "cat_reports":
            keyboard = [
                [InlineKeyboardButton("👥 Today Member Summary", callback_data="adm_member_summary")],
                [InlineKeyboardButton("📋 Today All Received IDs", callback_data="adm_all_ids_filter")],
                [InlineKeyboardButton("📅 View All IDs for Custom Date", callback_data="adm_custom_date_ids_btn")],
                [InlineKeyboardButton("👤 View User's IDs by Date", callback_data="adm_user_date_ids_btn")],
                [InlineKeyboardButton("📅 View Custom Date Report", callback_data="adm_view_custom_date")],
                [InlineKeyboardButton("👤 View Specific User History", callback_data="adm_user_hist")],
                [InlineKeyboardButton("👥 All Registered Members", callback_data="adm_all_members")],
                [InlineKeyboardButton("🔙 Back to Main Menu", callback_data="cat_main")],
            ]
            await query.edit_message_text("📊 <b>REPORTS & SUMMARY MENU</b>\n\nপ্রয়োজনীয় রিপোর্ট বেছে নিন:", reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data == "adm_custom_date_ids_btn":
            context.user_data["waiting_for"] = "custom_date_ids"
            await query.message.reply_text("📅 যে তারিখের সমস্ত আইডি দেখতে চান তা YYYY-MM-DD ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):", parse_mode="HTML")
            return

        if data == "adm_user_date_ids_btn":
            context.user_data["waiting_for"] = "user_date_ids_uid"
            await query.message.reply_text("👤 যে মেম্বারের আইডি দেখতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "cat_pricing":
            p_only = DATA["settings"].get("price_only_uid", 0.0)
            p_page = DATA["settings"].get("price_page_uid", 0.0)
            keyboard = [
                [InlineKeyboardButton(f"✏️ Set ONLY UID Price (Cur: {p_only} BDT)", callback_data="adm_set_p_only")],
                [InlineKeyboardButton(f"✏️ Set PAGE UID Price (Cur: {p_page} BDT)", callback_data="adm_set_p_page")],
                [InlineKeyboardButton("💎 Set Custom User Rate", callback_data="adm_custom_user_rate")],
                [InlineKeyboardButton("📋 View Active Custom Rates", callback_data="adm_view_custom_rates")],
                [InlineKeyboardButton("💳 Smart Unpaid Payment List", callback_data="adm_smart_unpaid")],
                [InlineKeyboardButton("✉️ Edit Payment Success Msg", callback_data="adm_edit_pay_msg")],
                [InlineKeyboardButton("🔙 Back to Main Menu", callback_data="cat_main")],
            ]
            await query.edit_message_text("💵 <b>PRICE & PAYMENT CONTROL</b>\n\nদাম ও পেমেন্ট আপডেট করুন:", reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data == "adm_custom_user_rate":
            context.user_data["waiting_for"] = "custom_rate_uid"
            await query.message.reply_text("💎 যে ইউজারের জন্য কাস্টম বোনাস রেট সেট করতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "adm_view_custom_rates":
            c_rates = DATA.get("user_custom_rates", {})
            active_entries = [
                (u, r) for u, r in c_rates.items()
                if isinstance(r, dict) and (float(r.get("only_bonus", 0)) > 0 or float(r.get("page_bonus", 0)) > 0)
            ]
            if not active_entries:
                await query.message.reply_text("📭 বর্তমানে কোনো ইউজারের জন্য কাস্টম বোনাস রেট চালু নেই।")
                return
            blocks = ["💎 <b>ACTIVE CUSTOM USER RATES</b>\n"]
            for u, r in active_entries:
                p_o, p_p, ex_o, ex_p = get_effective_user_rates(u)
                blocks.append(
                    f"{format_user_identity(u)}\n"
                    f"🆔 ONLY UID: +{ex_o:.2f} BDT (মোট: {p_o:.2f} BDT)\n"
                    f"📄 PAGE UID: +{ex_p:.2f} BDT (মোট: {p_p:.2f} BDT)\n"
                    f"------------------------------"
                )
            await send_chunked_html(query.message.reply_text, blocks, separator="\n")
            return

        if data.startswith("crate_cat_"):
            _, _, cat_type, target_uid = data.split("_", 3)
            context.user_data["crate_uid"] = target_uid
            context.user_data["crate_cat"] = cat_type
            context.user_data["waiting_for"] = "custom_rate_amount"
            cat_label = "ONLY UID" if cat_type == "ONLY" else "PAGE UID"
            await query.message.reply_text(
                f"💎 <b>{cat_label}</b> ক্যাটাগরিতে ইউজার <code>{target_uid}</code> এর জন্য কত টাকা অতিরিক্ত বোনাস দেবেন তা লিখুন (যেমন: <code>0.50</code>):",
                parse_mode="HTML",
            )
            return

        if data.startswith("crate_reset_"):
            target_uid = data.replace("crate_reset_", "")
            if target_uid in DATA.get("user_custom_rates", {}):
                del DATA["user_custom_rates"][target_uid]
                save_db()
            await query.edit_message_text(
                f"🔄 ইউজার <code>{target_uid}</code> এর কাস্টম রেট রিসেট করে সাধারণ রেটে ফিরিয়ে নেওয়া হয়েছে।",
                parse_mode="HTML",
            )
            return

        if data == "cat_id_mgt":
            keyboard = [
                [InlineKeyboardButton("🚫 Reject Specific Bad IDs", callback_data="adm_reject_bad_ids")],
                [InlineKeyboardButton("🗑️ Delete Single Date/User Data", callback_data="adm_del_hist")],
                [InlineKeyboardButton("🔥 Reset All History Data", callback_data="adm_reset_all")],
                [InlineKeyboardButton("🔙 Back to Main Menu", callback_data="cat_main")],
            ]
            await query.edit_message_text("🛠️ <b>ID & DATA MANAGEMENT</b>\n\nআইডি ও ডাটা সংক্রান্ত কাজ করুন:", reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data == "cat_sys_settings":
            await render_sys_settings(query)
            return

        if data == "adm_toggle_live_check":
            DATA["settings"]["live_check_enabled"] = not DATA["settings"].get("live_check_enabled", True)
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_toggle_only_cat":
            DATA["settings"]["only_uid_enabled"] = not DATA["settings"].get("only_uid_enabled", True)
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_toggle_page_cat":
            DATA["settings"]["page_uid_enabled"] = not DATA["settings"].get("page_uid_enabled", True)
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_toggle_live_file":
            DATA["settings"]["send_live_check_file"] = not DATA["settings"].get("send_live_check_file", True)
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_set_batch_size":
            context.user_data["waiting_for"] = "set_batch_size"
            cur_b = DATA["settings"].get("receiver_batch_size", 15)
            await query.message.reply_text(
                f"📦 রিসিভার চ্যানেলে প্রতি ব্যাচে কয়টি করে আইডি যাবে তা লিখুন (১–২০০)। বর্তমান: <code>{cur_b}</code>",
                parse_mode="HTML",
            )
            return

        if data == "adm_channels_menu":
            channels_list = "\n".join([f"• <code>{ch}</code>" for ch in DATA["settings"].get("channels", [DEFAULT_CHANNEL])])
            keyboard = [
                [InlineKeyboardButton("➕ Add Channel", callback_data="adm_add_channel"), InlineKeyboardButton("➖ Remove Channel", callback_data="adm_rem_channel")],
                [InlineKeyboardButton("🔙 Back to Settings", callback_data="cat_sys_settings")],
            ]
            await query.edit_message_text(
                f"📢 <b>MANAGE JOIN CHANNELS</b>\n\nবর্তমান চ্যানেলসমূহ:\n{channels_list}\n\nচ্যানেল যোগ বা বাদ দিতে নিচের বাটন চাপুন:",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data == "adm_add_channel":
            context.user_data["waiting_for"] = "add_channel"
            await query.message.reply_text("📢 যে চ্যানেলটি যুক্ত করতে চান তার ইউজারনেম বা লিংক পাঠান (যেমন: <code>@OMORTECH</code>):", parse_mode="HTML")
            return

        if data == "adm_rem_channel":
            context.user_data["waiting_for"] = "rem_channel"
            await query.message.reply_text("📢 যে চ্যানেলটি রিমুভ করতে চান তার ইউজারনেম বা লিংক লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "cat_user_control":
            keyboard = [
                [InlineKeyboardButton("➕ Add Receiver", callback_data="adm_add_rcv"), InlineKeyboardButton("➖ Remove Receiver", callback_data="adm_rem_rcv")],
                [InlineKeyboardButton("👑 Manage Admins", callback_data="adm_admins_menu")],
                [InlineKeyboardButton("📢 Broadcast (All Users)", callback_data="adm_broadcast_all")],
                [InlineKeyboardButton("📢 Broadcast (Unpaid Only)", callback_data="adm_broadcast_unpaid")],
                [InlineKeyboardButton("✉️ Message Specific User", callback_data="adm_msg_user")],
                [InlineKeyboardButton("🚫 Ban / Unban User", callback_data="adm_ban")],
                [InlineKeyboardButton("💾 Backup Database File", callback_data="adm_backup_db")],
                [InlineKeyboardButton("📥 Export Full Excel Report", callback_data="adm_export")],
                [InlineKeyboardButton("📅 Export Specific Date Excel", callback_data="adm_export_custom_date_btn")],
                [InlineKeyboardButton("📋 View Full System Config", callback_data="adm_view")],
                [InlineKeyboardButton("🔙 Back to Main Menu", callback_data="cat_main")],
            ]
            await query.edit_message_text("👥 <b>USER & RECEIVER CONTROL</b>\n\nরিসিভার চ্যানেল বা ইউজার নিয়ন্ত্রণ করুন:", reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data == "adm_admins_menu":
            admins_list = "\n".join([f"• <code>{aid}</code>" for aid in DATA["settings"].get("admin_ids", [DEFAULT_ADMIN_ID])])
            keyboard = [
                [InlineKeyboardButton("➕ Add Admin", callback_data="adm_add_admin"), InlineKeyboardButton("➖ Remove Admin", callback_data="adm_rem_admin")],
                [InlineKeyboardButton("🔙 Back to User Control", callback_data="cat_user_control")],
            ]
            await query.edit_message_text(
                f"👑 <b>MANAGE BOT ADMINS</b>\n\nবর্তমান অ্যাডমিনগণ:\n{admins_list}\n\nঅ্যাডমিন যোগ বা বাদ দিতে নিচের বাটন চাপুন:",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data == "adm_add_admin":
            context.user_data["waiting_for"] = "add_admin"
            await query.message.reply_text("👑 নতুন অ্যাডমিনের <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "adm_rem_admin":
            context.user_data["waiting_for"] = "rem_admin"
            await query.message.reply_text("👑 যে অ্যাডমিনকে রিমুভ করতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "adm_backup_db":
            try:
                _save_db_file()
                with open(DB_FILE, "rb") as f:
                    await query.message.reply_document(
                        document=f,
                        filename=f"bot_data_backup_{today()}.json",
                        caption="💾 <b>আপনার বটের সম্পূর্ণ ডাটাবেজ ব্যাকআপ ফাইল।</b>",
                        parse_mode="HTML",
                    )
            except Exception as e:
                await query.message.reply_text(f"🚫 ব্যাকআপ নিতে সমস্যা হয়েছে: {e}")
            return

        if data == "adm_toggle_schedule":
            DATA["settings"]["work_schedule_enabled"] = not DATA["settings"].get("work_schedule_enabled", False)
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_limit":
            context.user_data["waiting_for"] = "set_limit"
            await query.message.reply_text(
                f"🔢 মিনিমাম আইডির সংখ্যা লিখুন। বর্তমান: <code>{DATA['settings']['min_ids_limit']}</code>",
                parse_mode="HTML",
            )
            return

        if data == "adm_set_schedule_time":
            context.user_data["waiting_for"] = "set_work_schedule_time"
            cur_s = DATA["settings"].get("start_time", "10:00")
            cur_e = DATA["settings"].get("end_time", "22:00")
            await query.message.reply_text(
                f"🕒 <b>SET WORK HOURS</b>\n\nবর্তমান সময়: <code>{cur_s} - {cur_e}</code>\n\n"
                "নতুন সময়সীমা HH:MM-HH:MM ফরম্যাটে লিখে পাঠান (যেমন: <code>10:00-22:00</code>):",
                parse_mode="HTML",
            )
            return

        if data == "adm_broadcast_all":
            context.user_data["waiting_for"] = "broadcast_message"
            context.user_data["broadcast_mode"] = "all"
            await query.message.reply_text(
                "📢 <b>BROADCAST TO ALL MEMBERS</b>\n\nসকল রেজিস্টার্ড মেম্বারদের জন্য টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ফাইল বা স্টিকার পাঠান:",
                parse_mode="HTML",
            )
            return

        if data == "adm_broadcast_unpaid":
            context.user_data["waiting_for"] = "broadcast_message"
            context.user_data["broadcast_mode"] = "unpaid"
            await query.message.reply_text(
                "📢 <b>BROADCAST TO UNPAID MEMBERS ONLY</b>\n\nযাদের পেমেন্ট বাকি আছে তাদের জন্য টেক্সট, ছবি, ভিডিও, অডিও, ভয়েস, ফাইল বা স্টিকার পাঠান:",
                parse_mode="HTML",
            )
            return

        if data == "adm_smart_unpaid":
            await render_unpaid_list(query, page=0)
            return

        if data.startswith("unpaid_page_"):
            pg = int(data.replace("unpaid_page_", ""))
            await render_unpaid_list(query, page=pg)
            return

        if data.startswith("paydet_"):
            parts = data.split("_")
            p_uid = parts[1]
            p_date = parts[2]
            pg = int(parts[3]) if len(parts) > 3 else 0

            day_data = DATA["days"].get(p_date)
            if not day_data or p_uid not in day_data["members"]:
                await query.message.reply_text("🔴 মেম্বারের ডাটা পাওয়া যায়নি।")
                return

            mem = day_data["members"][p_uid]
            earned = calculate_member_earned(mem, uid=p_uid)

            pay_details = DATA["user_payment_details"].get(p_uid, {})
            if isinstance(pay_details, dict) and pay_details:
                pay_lines = [f"  • {m}: <code>{n}</code>" for m, n in pay_details.items() if n]
                pay_info = "\n" + "\n".join(pay_lines) if pay_lines else " <code>নম্বর সেট করা হয়নি</code>"
            else:
                pay_info = " <code>নম্বর সেট করা হয়নি</code>"

            rej_c = mem.get("rejected", 0)
            only_c = mem.get("only_uid_count", 0)
            page_c = mem.get("page_uid_count", 0)

            detail_text = (
                f"{format_user_identity(p_uid, mem.get('name'), mem.get('username'))}\n"
                f"📅 <b>Date:</b> <code>{p_date}</code>\n"
                f"💳 <b>Payment Number:</b>{pay_info}\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"📥 Total Received: <code>{mem['received']}</code>\n"
                f"🟢 New: <code>{mem['new']}</code> (Only: {only_c}, Page: {page_c})\n"
                f"♻️ Duplicate: <code>{mem['duplicate']}</code>\n"
                f"🚫 Rejected: <code>{rej_c}</code>\n"
                f"💰 <b>Net Earned:</b> <code>{earned:.2f} BDT</code>\n"
                f"💳 <b>Status:</b> Unpaid"
            )

            keyboard = [
                [InlineKeyboardButton("✅ Mark as Paid", callback_data=f"do_paid_{p_uid}_{p_date}_{pg}")],
                [InlineKeyboardButton("🔙 Back to Unpaid List", callback_data=f"unpaid_page_{pg}")],
            ]
            await query.edit_message_text(detail_text, reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data.startswith("do_paid_"):
            parts = data.split("_")
            p_uid = parts[2]
            p_date = parts[3]
            pg = int(parts[4]) if len(parts) > 4 else 0

            day_data = DATA["days"].get(p_date)
            if day_data and p_uid in day_data["members"]:
                mem = day_data["members"][p_uid]
                earned = calculate_member_earned(mem, uid=p_uid)
                DATA["payments"][f"{p_uid}_{p_date}"] = "Paid"
                save_db()

                template = DATA["settings"].get(
                    "payment_msg_template",
                    "🎉 <b>আপনার পেমেন্ট সফলভাবে পরিশোধ করা হয়েছে!</b>\n\n💵 <b>পরিশোধিত অর্থ:</b> {amount} BDT",
                )
                msg_to_send = template.replace("{amount}", f"{earned:.2f}").replace("{date}", p_date)

                try:
                    await context.bot.send_message(chat_id=int(p_uid), text=msg_to_send, parse_mode="HTML")
                except Exception as e:
                    print("Payment Notif Failed:", e)

                await query.answer("✅ পেমেন্ট সফলভাবে PAID হিসেবে মার্ক করা হয়েছে!", show_alert=True)
                await render_unpaid_list(query, page=pg)
            return

        if data == "adm_member_summary":
            date = today()
            day_data = DATA["days"].get(date)

            if not day_data or not day_data["members"]:
                await query.message.reply_text(f"📅 <b>Date:</b> <code>{date}</code>\n\n📭 আজকের দিনে এখনো কোনো আইডি জমা পড়েনি।", parse_mode="HTML")
                return

            blocks = [
                "<b>📊 TODAY'S MEMBER SUMMARY</b>",
                f"📅 <b>Date:</b> <code>{date}</code>",
                "━━━━━━━━━━━━━━━━━━━━\n",
            ]

            total_day_received = total_day_new = total_day_dup = total_day_rej = 0
            active_count = 0

            for uid, mem in day_data["members"].items():
                if mem["received"] > 0:
                    active_count += 1
                    total_day_received += mem["received"]
                    total_day_new += mem["new"]
                    total_day_dup += mem["duplicate"]
                    rej_c = mem.get("rejected", 0)
                    total_day_rej += rej_c
                    earned = calculate_member_earned(mem, uid=uid)
                    pay_st = get_user_payment_status(uid, date)

                    o_cnt = mem.get("only_uid_count", 0)
                    p_cnt = mem.get("page_uid_count", 0)

                    m_block = (
                        f"{format_user_identity(uid, mem.get('name'), mem.get('username'), include_uid=False)}\n"
                        f"📥 Total Received: <code>{mem['received']}</code>\n"
                        f"🟢 New IDs: <code>{mem['new']}</code> (Only: {o_cnt} | Page: {p_cnt})\n"
                        f"♻️ Duplicate IDs: <code>{mem['duplicate']}</code>\n"
                        f"🚫 Rejected IDs: <code>{rej_c}</code>\n"
                        f"💰 Earned Amount: <code>{earned:.2f} BDT</code> ({pay_st})\n"
                        f"────────────────────"
                    )
                    blocks.append(m_block)

            if active_count == 0:
                await query.message.reply_text(f"📅 <b>Date:</b> <code>{date}</code>\n\n📭 আজকের দিনে কেউ কোনো আইডি জমা দেয়নি।", parse_mode="HTML")
                return

            blocks.append(
                "━━━━━━━━━━━━━━━━━━━━\n"
                f"📦 <b>Today's Total Received:</b> <code>{total_day_received}</code>\n"
                f"🟢 <b>Today's Total New:</b> <code>{total_day_new}</code>\n"
                f"♻️ <b>Today's Total Duplicate:</b> <code>{total_day_dup}</code>\n"
                f"🚫 <b>Today's Total Rejected:</b> <code>{total_day_rej}</code>"
            )

            await send_chunked_html(query.message.reply_text, blocks, separator="\n")
            return

        if data == "adm_all_ids_filter":
            date = today()
            day_data = DATA["days"].get(date)

            if not day_data or not day_data["ids"]:
                await query.message.reply_text(f"📅 <b>Date:</b> <code>{date}</code>\n\n📭 আজকের দিনে এখনো কোনো আইডি জমা পড়েনি।", parse_mode="HTML")
                return

            all_new_ids = []
            all_rej_ids = []
            for mem in day_data["members"].values():
                all_new_ids.extend(mem.get("new_ids", []))
                all_rej_ids.extend(mem.get("rejected_ids", []))

            text_msg = (
                "<b>📋 TODAY'S RECEIVED IDs MENU</b>\n"
                f"📅 <b>Date:</b> <code>{date}</code>\n"
                f"📦 <b>Total Received:</b> <code>{len(day_data['ids'])}</code> | "
                f"🟢 <b>New:</b> <code>{len(all_new_ids)}</code> | "
                f"🚫 <b>Rejected:</b> <code>{len(all_rej_ids)}</code>\n\n"
                "নিচের বাটন চেপে ক্যাটাগরি অনুযায়ী এক্সেল ফাইল ডাউনলোড করে নিন:"
            )

            keyboard = [
                [InlineKeyboardButton("🆔 ONLY UID Excel", callback_data=f"dl_date_ONLY_{date}")],
                [InlineKeyboardButton("📄 PAGE UID Excel", callback_data=f"dl_date_PAGE_{date}")],
                [InlineKeyboardButton("📦 ALL Categories Excel", callback_data=f"dl_date_ALL_{date}")],
                [InlineKeyboardButton("🟢 Only New IDs Excel", callback_data=f"sub_new_date_{date}")],
                [InlineKeyboardButton("🚫 Only Rejected IDs Excel", callback_data=f"dl_date_REJ_{date}")],
            ]
            await query.message.reply_text(text_msg, reply_markup=InlineKeyboardMarkup(keyboard), parse_mode="HTML")
            return

        if data.startswith("sub_new_date_"):
            req_date = data.replace("sub_new_date_", "")
            keyboard = [
                [InlineKeyboardButton("🆔 New ONLY UID Excel", callback_data=f"dl_new_date_ONLY_{req_date}")],
                [InlineKeyboardButton("📄 New PAGE UID Excel", callback_data=f"dl_new_date_PAGE_{req_date}")],
                [InlineKeyboardButton("🔙 Back", callback_data=f"menu_date_{req_date}")],
            ]
            await query.edit_message_text(
                f"🟢 <b>ONLY NEW IDs EXCEL</b> (Date: <code>{req_date}</code>)\n\nকোন ক্যাটাগরির শুধু নতুন আইডি ডাউনলোড করতে চান?",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("menu_date_"):
            req_date = data.replace("menu_date_", "")
            keyboard = [
                [InlineKeyboardButton("🆔 ONLY UID Excel", callback_data=f"dl_date_ONLY_{req_date}")],
                [InlineKeyboardButton("📄 PAGE UID Excel", callback_data=f"dl_date_PAGE_{req_date}")],
                [InlineKeyboardButton("📦 ALL Categories Excel", callback_data=f"dl_date_ALL_{req_date}")],
                [InlineKeyboardButton("🟢 Only New IDs Excel", callback_data=f"sub_new_date_{req_date}")],
                [InlineKeyboardButton("🚫 Only Rejected IDs Excel", callback_data=f"dl_date_REJ_{req_date}")],
            ]
            await query.edit_message_text(
                f"📅 <b>Date:</b> <code>{req_date}</code>\nকোন ক্যাটাগরির এক্সেল ফাইল ডাউনলোড করতে চান?",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("sub_new_udate_"):
            _, _, _, target_uid, req_date = data.split("_", 4)
            keyboard = [
                [InlineKeyboardButton("🆔 New ONLY UID Excel", callback_data=f"dl_new_udate_ONLY_{target_uid}_{req_date}")],
                [InlineKeyboardButton("📄 New PAGE UID Excel", callback_data=f"dl_new_udate_PAGE_{target_uid}_{req_date}")],
                [InlineKeyboardButton("🔙 Back", callback_data=f"menu_udate_{target_uid}_{req_date}")],
            ]
            await query.edit_message_text(
                f"🟢 <b>ONLY NEW IDs EXCEL</b>\n{format_user_identity(target_uid)}\n📅 <b>Date:</b> <code>{req_date}</code>\n\nকোন ক্যাটাগরির শুধু নতুন আইডি ডাউনলোড করতে চান?",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("menu_udate_"):
            _, _, target_uid, req_date = data.split("_", 3)
            keyboard = [
                [InlineKeyboardButton("🆔 ONLY UID Excel", callback_data=f"dl_udate_ONLY_{target_uid}_{req_date}")],
                [InlineKeyboardButton("📄 PAGE UID Excel", callback_data=f"dl_udate_PAGE_{target_uid}_{req_date}")],
                [InlineKeyboardButton("📦 ALL Categories Excel", callback_data=f"dl_udate_ALL_{target_uid}_{req_date}")],
                [InlineKeyboardButton("🟢 Only New IDs Excel", callback_data=f"sub_new_udate_{target_uid}_{req_date}")],
                [InlineKeyboardButton("🚫 Only Rejected IDs Excel", callback_data=f"dl_udate_REJ_{target_uid}_{req_date}")],
            ]
            await query.edit_message_text(
                f"{format_user_identity(target_uid)}\n📅 <b>Date:</b> <code>{req_date}</code>\n\nকোন ক্যাটাগরির ফাইল ডাউনলোড করতে চান?",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("dl_new_date_"):
            _, _, _, cat_filter, req_date = data.split("_", 4)
            excel_bio, count = await asyncio.to_thread(build_filtered_ids_excel, req_date, cat_filter, None, "NEW")
            if not excel_bio:
                await query.message.reply_text(f"📭 <code>{req_date}</code> তারিখে <b>New {cat_filter} UID</b> এর কোনো আইডি পাওয়া যায়নি।", parse_mode="HTML")
                return
            await query.message.reply_document(
                document=excel_bio,
                filename=f"new_{cat_filter.lower()}_{req_date}.xlsx",
                caption=f"🟢 {req_date} তারিখের শুধু <b>New {cat_filter} UID</b> এর এক্সেল ফাইল (মোট: {count} টি)।",
                parse_mode="HTML",
            )
            return

        if data.startswith("dl_new_udate_"):
            _, _, _, cat_filter, target_uid, req_date = data.split("_", 5)
            excel_bio, count = await asyncio.to_thread(build_filtered_ids_excel, req_date, cat_filter, target_uid, "NEW")
            if not excel_bio:
                await query.message.reply_text(f"📭 <code>{req_date}</code> তারিখে এই ইউজারের <b>New {cat_filter} UID</b> এর কোনো আইডি পাওয়া যায়নি।", parse_mode="HTML")
                return
            await query.message.reply_document(
                document=excel_bio,
                filename=f"user_{target_uid}_new_{cat_filter.lower()}_{req_date}.xlsx",
                caption=f"🟢 ইউজার <code>{target_uid}</code> এর {req_date} তারিখের শুধু <b>New {cat_filter} UID</b> ফাইল (মোট: {count} টি)।",
                parse_mode="HTML",
            )
            return

        if data.startswith("dl_date_"):
            _, _, cat_filter, req_date = data.split("_", 3)
            st_filter = "REJ" if cat_filter == "REJ" else "ALL"
            c_filter = "ALL" if cat_filter == "REJ" else cat_filter
            excel_bio, count = await asyncio.to_thread(build_filtered_ids_excel, req_date, c_filter, None, st_filter)
            if not excel_bio:
                await query.message.reply_text(f"📭 <code>{req_date}</code> তারিখে <b>{cat_filter}</b> ক্যাটাগরির কোনো আইডি পাওয়া যায়নি।", parse_mode="HTML")
                return
            label_title = "REJECTED IDs" if cat_filter == "REJ" else f"{cat_filter} UID"
            await query.message.reply_document(
                document=excel_bio,
                filename=f"ids_{cat_filter.lower()}_{req_date}.xlsx",
                caption=f"📋 {req_date} তারিখের <b>{label_title}</b> এক্সেল ফাইল (মোট: {count} টি)।",
                parse_mode="HTML",
            )
            return

        if data.startswith("dl_udate_"):
            _, _, cat_filter, target_uid, req_date = data.split("_", 4)
            st_filter = "REJ" if cat_filter == "REJ" else "ALL"
            c_filter = "ALL" if cat_filter == "REJ" else cat_filter
            excel_bio, count = await asyncio.to_thread(build_filtered_ids_excel, req_date, c_filter, target_uid, st_filter)
            if not excel_bio:
                await query.message.reply_text(f"📭 <code>{req_date}</code> তারিখে এই ইউজারের <b>{cat_filter}</b> ক্যাটাগরির কোনো আইডি পাওয়া যায়নি।", parse_mode="HTML")
                return
            label_title = "REJECTED IDs" if cat_filter == "REJ" else f"{cat_filter} UID"
            await query.message.reply_document(
                document=excel_bio,
                filename=f"user_{target_uid}_{cat_filter.lower()}_{req_date}.xlsx",
                caption=f"📋 ইউজার <code>{target_uid}</code> এর {req_date} তারিখের <b>{label_title}</b> ফাইল (মোট: {count} টি)।",
                parse_mode="HTML",
            )
            return

        if data == "adm_set_p_only":
            context.user_data["waiting_for"] = "set_price_only"
            await query.message.reply_text("✏️ <b>ONLY UID</b> এর প্রতি নতুন আইডির প্রাইস (BDT) লিখে পাঠান (যেমন: 1.5):", parse_mode="HTML")
            return

        if data == "adm_set_p_page":
            context.user_data["waiting_for"] = "set_price_page"
            await query.message.reply_text("✏️ <b>PAGE UID</b> এর প্রতি নতুন আইডির প্রাইস (BDT) লিখে পাঠান (যেমন: 2.0):", parse_mode="HTML")
            return

        if data == "adm_edit_pay_msg":
            context.user_data["waiting_for"] = "set_pay_template"
            cur_tpl = DATA["settings"].get("payment_msg_template", "")
            await query.message.reply_text(
                f"✉️ <b>EDIT PAYMENT MESSAGE TEMPLATE</b>\n\n"
                f"বর্তমান টেমপ্লেট:\n<code>{html.escape(cur_tpl)}</code>\n\n"
                f"আপনার নতুন কাস্টম মেসেজ লিখে পাঠান। টাকা সংক্রান্ত স্থানে <code>{{amount}}</code> এবং তারিখের স্থানে <code>{{date}}</code> ট্যাগ ব্যবহার করুন।",
                parse_mode="HTML",
            )
            return

        if data == "adm_view_custom_date":
            context.user_data["waiting_for"] = "view_custom_date"
            await query.message.reply_text("📅 যে তারিখের রিপোর্ট দেখতে চান সেই তারিখটি YYYY-MM-DD ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):", parse_mode="HTML")
            return

        if data == "adm_export_custom_date_btn":
            context.user_data["waiting_for"] = "export_custom_date"
            await query.message.reply_text("📅 যে তারিখের এক্সেল রিপোর্ট ডাউনলোড করতে চান সেই তারিখটি YYYY-MM-DD ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):", parse_mode="HTML")
            return

        if data == "adm_reject_bad_ids":
            now_dt = datetime.now(TZ)
            last_3_dates = [(now_dt - timedelta(days=i)).strftime("%Y-%m-%d") for i in range(3)]
            rep_hist = DATA.setdefault("report_history", {})

            keyboard = []
            for d_str in last_3_dates:
                d_hist = rep_hist.get(d_str, {})
                only_done = "ONLY UID" in d_hist
                page_done = "PAGE UID" in d_hist
                if only_done and page_done:
                    st_badge = "✅ Both Sent"
                elif only_done:
                    st_badge = "✅ ONLY | ⏳ PAGE"
                elif page_done:
                    st_badge = "⏳ ONLY | ✅ PAGE"
                else:
                    st_badge = "⏳ Not Sent"
                keyboard.append([
                    InlineKeyboardButton(f"📅 {d_str} ({st_badge})", callback_data=f"rej_date_sel_{d_str}")
                ])

            keyboard.append([InlineKeyboardButton("🔙 Back", callback_data="cat_id_mgt")])
            await query.edit_message_text(
                "🚫 <b>REJECT / BACK REPORT (LAST 3 DAYS)</b>\n\n"
                "📅 গত ৩ দিনের যে তারিখের রিপোর্ট দেবেন বা রিপ্লেস করবেন তা সিলেক্ট করুন:",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("rej_date_sel_"):
            req_date = data.replace("rej_date_sel_", "", 1)
            day_data = DATA["days"].get(req_date)
            if not day_data or not day_data.get("members"):
                await query.answer(f"📭 {req_date} তারিখে কোনো মেম্বারের আইডি জমা পড়েনি।", show_alert=True)
                return

            d_hist = DATA.setdefault("report_history", {}).get(req_date, {})
            only_status = "✅ Sent (Replace)" if "ONLY UID" in d_hist else "⏳ Pending"
            page_status = "✅ Sent (Replace)" if "PAGE UID" in d_hist else "⏳ Pending"

            keyboard = [
                [InlineKeyboardButton(f"🆔 ONLY UID [{only_status}]", callback_data=f"rej_cat_sel_ONLY_{req_date}")],
                [InlineKeyboardButton(f"📄 PAGE UID [{page_status}]", callback_data=f"rej_cat_sel_PAGE_{req_date}")],
                [InlineKeyboardButton("🔙 Back to Dates", callback_data="adm_reject_bad_ids")],
            ]
            await query.edit_message_text(
                f"📅 <b>Selected Date:</b> <code>{req_date}</code>\n\n"
                "🏷 কোন ক্যাটাগরির রিপোর্ট/ব্যাক দেবেন তা সিলেক্ট করুন (আগে দেওয়া থাকলে অটোমেটিক রিপ্লেস হবে):",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data.startswith("rej_cat_sel_"):
            _, _, _, cat_type, req_date = data.split("_", 4)
            cat_label = "ONLY UID" if cat_type == "ONLY" else "PAGE UID"
            context.user_data["rej_target_date"] = req_date
            context.user_data["rej_target_cat"] = cat_label
            context.user_data["waiting_for"] = "reject_bad_ids"

            prev_info = DATA.get("report_history", {}).get(req_date, {}).get(cat_label)
            replace_note = (
                "\n⚠️ <i>নোট: এই তারিখ ও ক্যাটাগরিতে আগে রিপোর্ট দেওয়া হয়েছে। নতুন করে দিলে আগের রিপোর্টের হিসাব মুছে যাবে এবং সবার চ্যাট থেকে আগের রিপোর্ট ডিলিট করার চেষ্টা করা হবে।</i>\n"
                if prev_info else ""
            )

            await query.edit_message_text(
                f"🚫 <b>REJECT / BACK REPORT</b>\n\n"
                f"📅 <b>Date:</b> <code>{req_date}</code>\n"
                f"🏷 <b>Category:</b> {cat_label}{replace_note}\n"
                "এবার এই তারিখ ও ক্যাটাগরির যে আইডিগুলো ব্যাক/রিজেক্ট হয়েছে সেগুলো নিচে লিখে পাঠান (যদি কোনো আইডি ব্যাক না থাকে তবে <code>0</code> বা <code>none</code> লিখে পাঠান):",
                parse_mode="HTML",
            )
            return

        if data.startswith("acc_"):
            sub_id = data.replace("acc_", "")
            sub_data = DATA["pending_submissions"].get(sub_id)

            if not sub_data:
                try:
                    await query.edit_message_text("⚠️ এই সাবমিশনটি ইতিমধ্যে প্রসেস বা বাতিল করা হয়েছে।")
                except Exception:
                    pass
                return

            class DummyUser:
                def __init__(self, uid, name, username=""):
                    self.id = uid
                    self.full_name = name
                    self.username = username

            d_user = DummyUser(sub_data["user_id"], sub_data["full_name"], sub_data.get("username", ""))
            cat_type = sub_data.get("category", "ONLY UID")

            await process_valid_submission(
                d_user,
                sub_data["ids"],
                cat_type,
                context,
                query.message,
                sub_data.get("file_info"),
            )

            del DATA["pending_submissions"][sub_id]
            save_db()

            try:
                user_ident = format_user_identity(sub_data["user_id"], sub_data["full_name"], sub_data.get("username", ""))
                await query.edit_message_text(
                    f"🟢 <b>Approved & Notified!</b> ({len(sub_data['ids'])} IDs Batch)\n\n{user_ident}",
                    parse_mode="HTML",
                )
            except Exception:
                pass
            return

        if data.startswith("rej_"):
            sub_id = data.replace("rej_", "")
            sub_data = DATA["pending_submissions"].get(sub_id)

            if sub_data:
                u_id = sub_data["user_id"]
                try:
                    await context.bot.send_message(
                        chat_id=u_id,
                        text="🚫 <b>আপনার পাঠানো সাবমিশনটি অ্যাডমিন কর্তৃক বাতিল (Rejected) করা হয়েছে।</b>",
                        parse_mode="HTML",
                    )
                except Exception:
                    pass

                del DATA["pending_submissions"][sub_id]
                save_db()

            try:
                await query.edit_message_text("🚫 Submissions Rejected! (মেম্বারের কাছে নোটিফিকেশন পাঠানো হয়েছে)")
            except Exception:
                pass
            return

        if data == "adm_all_members":
            all_members = {}
            for uid_k, reg_v in DATA.get("registered_users", {}).items():
                all_members[str(uid_k)] = {
                    "name": reg_v.get("name", ""),
                    "username": reg_v.get("username", ""),
                }
            for d_val in DATA["days"].values():
                for uid_k, mem in d_val["members"].items():
                    uid_s = str(uid_k)
                    if uid_s not in all_members:
                        all_members[uid_s] = {
                            "name": mem.get("name", ""),
                            "username": mem.get("username", ""),
                        }
                    elif not all_members[uid_s].get("username") and mem.get("username"):
                        all_members[uid_s]["username"] = mem["username"]

            if not all_members:
                await query.message.reply_text("📭 ডাটাবেজে এখনো কোনো মেম্বারের রেকর্ড নেই।")
                return

            blocks = [f"👥 <b>বট ব্যবহারকারী সকল মেম্বারদের তালিকা (মোট: {len(all_members)} জন):</b>\n"]
            for uid_s, info in all_members.items():
                blocks.append(
                    f"{format_user_identity(uid_s, info.get('name'), info.get('username'))}\n"
                    f"------------------------------"
                )

            await send_chunked_html(query.message.reply_text, blocks, separator="\n")
            return

        if data == "adm_reset_all":
            DATA["days"] = {}
            DATA["pending_submissions"] = {}
            DATA["payments"] = {}
            save_db()
            await query.message.reply_text("🔥 <b>সফলভাবে সমস্ত আইডি, পেমেন্ট ও সাবমিশন হিস্ট্রি রিসেট করা হয়েছে!</b>", parse_mode="HTML")
            return

        if data == "adm_user_hist":
            context.user_data["waiting_for"] = "view_user_hist"
            await query.message.reply_text("👤 যে ইউজারের হিস্ট্রি দেখতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "adm_del_hist":
            keyboard = [
                [InlineKeyboardButton("📅 Delete Entire Date", callback_data="del_opt_date")],
                [InlineKeyboardButton("👤 Delete User All-Time Data", callback_data="del_opt_user")],
                [InlineKeyboardButton("🎯 Delete User + Category + Date", callback_data="del_opt_ucd")],
                [InlineKeyboardButton("🔙 Back", callback_data="cat_id_mgt")],
            ]
            await query.edit_message_text(
                "🗑️ <b>DELETE DATA OPTIONS</b>\n\nকোন পদ্ধতিতে ডাটা ডিলিট করতে চান তা সিলেক্ট করুন:",
                reply_markup=InlineKeyboardMarkup(keyboard),
                parse_mode="HTML",
            )
            return

        if data == "del_opt_date":
            context.user_data["waiting_for"] = "del_hist_date"
            await query.message.reply_text("📅 যে তারিখের সম্পূর্ণ ডাটা ডিলিট করতে চান তা <code>YYYY-MM-DD</code> ফরম্যাটে লিখুন (যেমন: <code>2026-12-03</code>):", parse_mode="HTML")
            return

        if data == "del_opt_user":
            context.user_data["waiting_for"] = "del_hist_user"
            await query.message.reply_text("👤 যে ইউজারের সব দিনের ডাটা ডিলিট করতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "del_opt_ucd":
            context.user_data["waiting_for"] = "del_ucd_uid"
            await query.message.reply_text("🎯 নির্দিষ্ট ইউজার + ক্যাটাগরি + তারিখের ডাটা ডিলিট করতে প্রথমে ইউজারের <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data.startswith("exec_del_ucd_"):
            _, _, _, cat_type, target_uid, req_date = data.split("_", 5)
            day_data = DATA["days"].get(req_date)
            if not day_data or target_uid not in day_data.get("members", {}):
                await query.edit_message_text("🔴 প্রদত্ত ইউজার বা তারিখের ডাটা পাওয়া যায়নি।")
                return

            mem = day_data["members"][target_uid]
            cat_label = "ONLY UID" if cat_type == "ONLY" else "PAGE UID"

            if cat_type == "ONLY":
                ids_to_remove = set(mem.get("only_all_ids", []))
                new_to_remove = set(mem.get("only_new_ids", []))
                mem["only_all_ids"] = []
                mem["only_new_ids"] = []
                mem["only_uid_count"] = 0
            else:
                ids_to_remove = set(mem.get("page_all_ids", []))
                new_to_remove = set(mem.get("page_new_ids", []))
                mem["page_all_ids"] = []
                mem["page_new_ids"] = []
                mem["page_uid_count"] = 0

            if ids_to_remove:
                mem["all_ids"] = [u for u in mem.get("all_ids", []) if u not in ids_to_remove]
                mem["new_ids"] = [u for u in mem.get("new_ids", []) if u not in ids_to_remove and u not in new_to_remove]
                mem["duplicate_ids"] = [u for u in mem.get("duplicate_ids", []) if u not in ids_to_remove]
                mem["rejected_ids"] = [u for u in mem.get("rejected_ids", []) if u not in ids_to_remove]

                mem["received"] = len(mem["all_ids"])
                mem["new"] = len(mem["new_ids"])
                mem["duplicate"] = len(mem["duplicate_ids"])
                mem["rejected"] = len(mem["rejected_ids"])

                day_data["ids"] = [u for u in day_data.get("ids", []) if u not in ids_to_remove]
                day_data["id_records"] = [
                    r for r in day_data.get("id_records", [])
                    if not (str(r.get("user_id")) == str(target_uid) and r.get("category") == cat_label)
                ]

            if mem["received"] == 0:
                del day_data["members"][target_uid]

            save_db()
            await query.edit_message_text(
                f"🗑 <b>সফলভাবে ডিলিট করা হয়েছে!</b>\n\n"
                f"{format_user_identity(target_uid, mem.get('name'), mem.get('username'))}\n"
                f"📅 <b>Date:</b> <code>{req_date}</code>\n"
                f"🏷 <b>Category:</b> {cat_label}",
                parse_mode="HTML",
            )
            return

        if data == "adm_msg_user":
            context.user_data["waiting_for"] = "msg_user_id"
            await query.message.reply_text("✉️ <b>MESSAGE SPECIFIC USER</b>\n\nযে ইউজারের কাছে মেসেজ পাঠাতে চান তার <b>User ID</b> লিখে পাঠান:", parse_mode="HTML")
            return

        if data == "adm_view":
            s = DATA["settings"]
            text = (
                "📋 <b>SYSTEM CONFIGURATION</b>\n\n"
                f"📢 Channels: <code>{s.get('channels')}</code>\n"
                f"👑 Admin IDs: <code>{s.get('admin_ids')}</code>\n"
                f"🎯 Receivers: <code>{s['target_chat_ids']}</code>\n"
                f"📦 Receiver Batch Size: <code>{s.get('receiver_batch_size', 15)}</code>\n"
                f"🔍 Live UID Check: <code>{s.get('live_check_enabled', True)}</code>\n"
                f"🆔 ONLY UID Enabled: <code>{s.get('only_uid_enabled', True)}</code>\n"
                f"📄 PAGE UID Enabled: <code>{s.get('page_uid_enabled', True)}</code>\n"
                f"🔢 Min IDs Limit: <code>{s['min_ids_limit']}</code>\n"
                f"🛡️ Admin Approval Mode: <code>{s['approval_mode']}</code>\n"
                f"🛠️ Maintenance Mode: <code>{s['maintenance']}</code>\n"
                f"⚙️ Duplicate Check: <code>{s['duplicate_mode']}</code>\n"
                f"⏰ Work Schedule: <code>{s.get('work_schedule_enabled')}</code> ({s.get('start_time')} - {s.get('end_time')})\n"
                f"📁 Live Check File: <code>{s.get('send_live_check_file', True)}</code>\n"
                f"💵 Price ONLY UID: <code>{s.get('price_only_uid', 0.0)} BDT</code>\n"
                f"📄 Price PAGE UID: <code>{s.get('price_page_uid', 0.0)} BDT</code>\n"
                f"👥 Registered Users: <code>{len(DATA.get('registered_users', {}))}</code>\n"
                f"🚫 Banned Users: <code>{len(DATA['banned_users'])}</code>"
            )
            await query.message.reply_text(text, parse_mode="HTML")
            return

        if data == "adm_toggle_approval":
            DATA["settings"]["approval_mode"] = not DATA["settings"]["approval_mode"]
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_toggle_maint":
            DATA["settings"]["maintenance"] = not DATA["settings"]["maintenance"]
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_toggle_mode":
            DATA["settings"]["duplicate_mode"] = "all_time" if DATA["settings"]["duplicate_mode"] == "daily" else "daily"
            save_db()
            await render_sys_settings(query)
            return

        if data == "adm_add_rcv":
            context.user_data["waiting_for"] = "add_rcv"
            await query.message.reply_text("📥 নতুন রিসিভার চ্যাট আইডি (Chat ID) লিখে পাঠান:")
            return

        if data == "adm_rem_rcv":
            context.user_data["waiting_for"] = "rem_rcv"
            await query.message.reply_text(f"📤 বাদ দেওয়ার জন্য আইডি পাঠান। বর্তমান লিস্ট: <code>{DATA['settings']['target_chat_ids']}</code>", parse_mode="HTML")
            return

        if data == "adm_ban":
            context.user_data["waiting_for"] = "ban_user"
            await query.message.reply_text("🚫 ব্যান বা আনব্যান করার জন্য ইউজারের User ID পাঠান:")
            return

        if data == "adm_export":
            def generate_excel():
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Submissions Report"
                ws.append(["Date", "User ID", "Name", "Username", "Received", "New", "Only UID", "Page UID", "Duplicate", "Rejected", "Earned BDT", "Payment Info", "Payment Status"])

                for d_date in sorted(DATA["days"].keys(), reverse=True):
                    d_val = DATA["days"][d_date]
                    for u_id, mem in d_val["members"].items():
                        if mem["received"] > 0:
                            earned = calculate_member_earned(mem, uid=u_id)
                            pay_st = get_user_payment_status(u_id, d_date)
                            pay_dets = DATA["user_payment_details"].get(str(u_id), {})
                            pay_str = ", ".join([f"{m}: {n}" for m, n in pay_dets.items()]) if isinstance(pay_dets, dict) and pay_dets else "Not Set"
                            ws.append([d_date, u_id, mem["name"], mem.get("username", ""), mem["received"], mem["new"], mem.get("only_uid_count", 0), mem.get("page_uid_count", 0), mem["duplicate"], mem.get("rejected", 0), earned, pay_str, pay_st])

                bio = io.BytesIO()
                wb.save(bio)
                bio.seek(0)
                return bio

            excel_bio = await asyncio.to_thread(generate_excel)
            await query.message.reply_document(
                document=excel_bio,
                filename=f"report_all_{today()}.xlsx",
                caption="📊 সম্পূর্ণ সাবমিশনের এক্সেল রিপোর্ট (পেমেন্ট নম্বরসহ)।",
            )
            return
    except Exception as e:
        print(f"Admin Callback Error: {e}")


# ================= MAIN APP & HANDLERS =================

def main():
    try:
        loop = asyncio.get_event_loop()
        if loop.is_closed():
            raise RuntimeError("Loop is closed")
    except RuntimeError:
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)

    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .read_timeout(30)
        .write_timeout(30)
        .connect_timeout(30)
        .pool_timeout(30)
        .build()
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("status", status))
    app.add_handler(CommandHandler("myids", my_ids_command))
    app.add_handler(CommandHandler("setpayment", set_payment))
    app.add_handler(CommandHandler("language", language_command))
    app.add_handler(CommandHandler("support", support_command))
    app.add_handler(CommandHandler("admin", admin))
    app.add_handler(CallbackQueryHandler(admin_callback))

    app.add_handler(MessageHandler(~filters.COMMAND, receive_message))

    print("🤖 Ultra-High-Tech Single Telegram Bot is running smoothly...")
    app.run_polling(drop_pending_updates=True)


from keep_alive import keep_alive

if __name__ == "__main__":
    keep_alive()
    main()
