# ==============================================================================
# FILE: bot.py
# PROJECT: All-in-One Fast Account, Work, File Submit & Groq AI Assistant Bot
# ==============================================================================

import asyncio
import base64
import datetime
import hashlib
import hmac
import io
import json
import logging
import os
import random
import re
import sqlite3
import struct
import time
import uuid
from typing import Any, Dict, List, Optional, Tuple

import aiohttp
from aiohttp import web
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ParseMode
from telegram.error import RetryAfter
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

try:
    from telegram import CopyTextButton
except ImportError:
    CopyTextButton = None

try:
    import asyncpg
except ImportError:
    asyncpg = None

# ==============================================================================
# CONFIGURATION & LOGGING
# ==============================================================================
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile").strip()
PORT = int(os.getenv("PORT", "10000"))
WEBHOOK_BASE = (os.getenv("WEBHOOK_URL") or os.getenv("RENDER_EXTERNAL_URL") or "").strip().rstrip("/")
OWNER_ID = int(os.getenv("OWNER_ID", "8919985167"))
BD_TZ = datetime.timezone(datetime.timedelta(hours=6))

HOTMAIL_API_URL = os.getenv("HOTMAIL_API_URL", "https://code.yamin.bd/api.php?action=fetch")
TOTP_API_URL = os.getenv("TOTP_API_URL", "https://2fa.yamin.bd/api/totp")

FIRST_NAMES = [
    "Scott", "James", "Robert", "John", "Michael", "David", "William", "Richard",
    "Joseph", "Thomas", "Charles", "Christopher", "Daniel", "Matthew", "Anthony",
    "Mark", "Donald", "Steven", "Paul", "Andrew", "Joshua", "Kenneth", "Kevin",
    "Brian", "George", "Edward", "Ronald", "Timothy", "Jason", "Jeffrey",
    "Ryan", "Jacob", "Gary", "Nicholas", "Eric", "Jonathan", "Stephen", "Larry",
    "Emily", "Emma", "Olivia", "Sophia", "Ava", "Isabella", "Mia", "Charlotte",
    "Amelia", "Harper", "Evelyn", "Abigail", "Ella", "Scarlett", "Grace", "Chloe",
]
LAST_NAMES = [
    "Campbell", "Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia",
    "Miller", "Davis", "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez",
    "Wilson", "Anderson", "Thomas", "Taylor", "Moore", "Jackson", "Martin",
    "Lee", "Perez", "Thompson", "White", "Harris", "Sanchez", "Clark", "Ramirez",
    "Lewis", "Robinson", "Walker", "Young", "Allen", "King", "Wright", "Scott",
    "Torres", "Nguyen", "Hill", "Flores", "Green", "Adams", "Nelson", "Baker",
]

TX_NAMES = [
    "Arif Hasan", "Tanvir Ahmed", "Sakib Al Hasan", "Rahim Uddin",
    "Mehedi Hasan", "Nusrat Jahan", "Sadia Islam", "Farhana Akter",
    "Jannatul Ferdous", "Ayesha Siddiqua", "Rifat Hossain", "Sumaiya Kabir",
]
TX_METHODS = ["bKash", "Nagad", "Binance"]

MAIL_TYPE_LABELS = {
    "any": "🌐 যেকোনো মেইল (Any)",
    "hotmail": "📧 Hotmail",
    "rec_hotmail": "🔐 Recovery Hotmail",
    "outlook": "📨 Outlook",
    "rec_outlook": "🔐 Recovery Outlook",
    "fr_outlook": "🇫🇷 FR Outlook (@outlook.fr)",
    "rec_fr_outlook": "🔐 Recovery FR Outlook",
}

_HTTP_SESSION: Optional[aiohttp.ClientSession] = None
LIVE_UPDATERS: Dict[str, asyncio.Task] = {}
LIVE_META: Dict[str, Dict[str, Any]] = {}
MAIL_API_SEM = asyncio.Semaphore(80)


async def get_http_session() -> aiohttp.ClientSession:
    global _HTTP_SESSION
    if _HTTP_SESSION is None or _HTTP_SESSION.closed:
        connector = aiohttp.TCPConnector(limit=350, limit_per_host=150, ttl_dns_cache=300)
        timeout = aiohttp.ClientTimeout(total=15, connect=5)
        _HTTP_SESSION = aiohttp.ClientSession(connector=connector, timeout=timeout)
    return _HTTP_SESSION


def kb_btn(text: str, style: Optional[str] = "primary") -> KeyboardButton:
    if not style or style == "default":
        return KeyboardButton(text)
    try:
        return KeyboardButton(text, style=style)
    except TypeError:
        return KeyboardButton(text)


def ikb_btn(
    text: str,
    callback_data: Optional[str] = None,
    url: Optional[str] = None,
    switch_inline_query: Optional[str] = None,
    copy_text: Optional[str] = None,
    style: Optional[str] = "primary",
) -> InlineKeyboardButton:
    kwargs: Dict[str, Any] = {}
    if callback_data is not None:
        kwargs["callback_data"] = callback_data
    if url is not None:
        kwargs["url"] = url
    if switch_inline_query is not None:
        kwargs["switch_inline_query"] = switch_inline_query
    if copy_text is not None and CopyTextButton is not None:
        kwargs["copy_text"] = CopyTextButton(text=copy_text)
    elif copy_text is not None and callback_data is None:
        kwargs["callback_data"] = f"copy_fb:{copy_text[:45]}"

    if not style or style == "default":
        return InlineKeyboardButton(text, **kwargs)
    try:
        return InlineKeyboardButton(text, style=style, **kwargs)
    except TypeError:
        return InlineKeyboardButton(text, **kwargs)


# ==============================================================================
# ASYNC DATABASE LAYER (asyncpg for Supabase/Postgres + SQLite fallback)
# ==============================================================================
class AsyncDatabase:
    def __init__(self, db_url: str = ""):
        self.db_url = db_url
        self.use_pg = bool(db_url and asyncpg is not None)
        self.sqlite_path = os.getenv("SQLITE_PATH", "bot_data.db")
        self.pool = None
        self.sqlite_conn = None

    def _ph(self, query: str) -> str:
        if not self.use_pg:
            return query
        idx = 0
        out = []
        for ch in query:
            if ch == "?":
                idx += 1
                out.append(f"${idx}")
            else:
                out.append(ch)
        return "".join(out)

    async def init(self) -> None:
        if self.use_pg:
            self.pool = await asyncpg.create_pool(
                dsn=self.db_url,
                min_size=3,
                max_size=25,
                statement_cache_size=0,
                ssl="require",
            )
        else:
            self.sqlite_conn = sqlite3.connect(self.sqlite_path, check_same_thread=False)
            self.sqlite_conn.row_factory = sqlite3.Row
        await self._create_tables_and_seed()

    async def close(self) -> None:
        if self.pool:
            await self.pool.close()
        if self.sqlite_conn:
            self.sqlite_conn.close()

    async def execute(self, query: str, params: Tuple = ()) -> None:
        if self.use_pg:
            async with self.pool.acquire() as conn:
                await conn.execute(self._ph(query), *params)
        else:
            cur = self.sqlite_conn.cursor()
            cur.execute(query, params)
            self.sqlite_conn.commit()

    async def execute_insert_returning_id(self, query: str, params: Tuple = ()) -> int:
        if self.use_pg:
            async with self.pool.acquire() as conn:
                row = await conn.fetchrow(self._ph(query) + " RETURNING id", *params)
                return int(row["id"])
        else:
            cur = self.sqlite_conn.cursor()
            cur.execute(query, params)
            self.sqlite_conn.commit()
            return int(cur.lastrowid)

    async def fetchone(self, query: str, params: Tuple = ()) -> Optional[Dict[str, Any]]:
        if self.use_pg:
            async with self.pool.acquire() as conn:
                row = await conn.fetchrow(self._ph(query), *params)
                return dict(row) if row else None
        else:
            cur = self.sqlite_conn.cursor()
            cur.execute(query, params)
            row = cur.fetchone()
            return dict(row) if row else None

    async def fetchall(self, query: str, params: Tuple = ()) -> List[Dict[str, Any]]:
        if self.use_pg:
            async with self.pool.acquire() as conn:
                rows = await conn.fetch(self._ph(query), *params)
                return [dict(r) for r in rows]
        else:
            cur = self.sqlite_conn.cursor()
            cur.execute(query, params)
            rows = cur.fetchall()
            return [dict(r) for r in rows]

    async def _create_tables_and_seed(self) -> None:
        serial_pk = "SERIAL PRIMARY KEY" if self.use_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
        statements = [
            "CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)",
            "CREATE TABLE IF NOT EXISTS admins (user_id BIGINT PRIMARY KEY, admin_name TEXT DEFAULT 'Admin', added_by BIGINT, created_at TEXT)",
            """CREATE TABLE IF NOT EXISTS users (
                user_id BIGINT PRIMARY KEY,
                username TEXT,
                full_name TEXT,
                balance REAL DEFAULT 0,
                pending_withdraw REAL DEFAULT 0,
                total_income REAL DEFAULT 0,
                completed_jobs INTEGER DEFAULT 0,
                rejected_jobs INTEGER DEFAULT 0,
                referred_by BIGINT,
                referral_paid INTEGER DEFAULT 0,
                referral_count INTEGER DEFAULT 0,
                referral_earnings REAL DEFAULT 0,
                is_banned INTEGER DEFAULT 0,
                ban_reason TEXT DEFAULT '',
                language TEXT DEFAULT 'bn',
                joined_at TEXT
            )""",
            f"CREATE TABLE IF NOT EXISTS categories (id {serial_pk}, name TEXT NOT NULL UNIQUE, emoji TEXT DEFAULT '📸', is_active INTEGER DEFAULT 1)",
            f"""CREATE TABLE IF NOT EXISTS subcategories (
                id {serial_pk},
                category_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                rate REAL NOT NULL DEFAULT 5.0,
                steps_json TEXT NOT NULL,
                max_total_limit INTEGER DEFAULT 0,
                daily_user_limit INTEGER DEFAULT 0,
                auto_close_at TEXT DEFAULT '',
                is_active INTEGER DEFAULT 1
            )""",
            "CREATE TABLE IF NOT EXISTS used_usernames (username TEXT PRIMARY KEY, created_at TEXT)",
            f"""CREATE TABLE IF NOT EXISTS recycled_usernames (
                id {serial_pk},
                username TEXT NOT NULL UNIQUE,
                full_name TEXT NOT NULL,
                last_user_id BIGINT NOT NULL,
                created_at TEXT
            )""",
            "CREATE TABLE IF NOT EXISTS used_cookies (cookie_hash TEXT PRIMARY KEY, user_id BIGINT, created_at TEXT)",
            f"""CREATE TABLE IF NOT EXISTS name_stock (
                id {serial_pk},
                full_name TEXT NOT NULL,
                status TEXT DEFAULT 'available',
                used_by BIGINT,
                created_at TEXT,
                used_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS username_stock (
                id {serial_pk},
                username TEXT NOT NULL UNIQUE,
                status TEXT DEFAULT 'available',
                used_by BIGINT,
                created_at TEXT,
                used_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS hotmail_stock (
                id {serial_pk},
                email TEXT NOT NULL,
                mail_type TEXT DEFAULT 'hotmail',
                raw_token TEXT NOT NULL,
                status TEXT DEFAULT 'available',
                used_by BIGINT,
                created_at TEXT,
                used_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS activity_logs (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                action_type TEXT NOT NULL,
                detail TEXT,
                created_at TEXT
            )""",
            "CREATE TABLE IF NOT EXISTS bot_groups (chat_id BIGINT PRIMARY KEY, title TEXT, added_at TEXT)",
            f"""CREATE TABLE IF NOT EXISTS batches (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                subcategory_id INTEGER NOT NULL,
                subcategory_name TEXT NOT NULL,
                rate REAL NOT NULL,
                total_count INTEGER NOT NULL,
                approved_count INTEGER DEFAULT 0,
                rejected_count INTEGER DEFAULT 0,
                status TEXT DEFAULT 'received',
                received_at TEXT,
                reported_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS submissions (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                subcategory_id INTEGER NOT NULL,
                subcategory_name TEXT NOT NULL,
                rate REAL NOT NULL,
                gen_name TEXT,
                gen_username TEXT NOT NULL,
                gen_password TEXT NOT NULL,
                steps_data_json TEXT NOT NULL,
                token_fingerprint TEXT,
                status TEXT DEFAULT 'pending',
                batch_id INTEGER,
                created_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS withdrawals (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                method TEXT NOT NULL,
                account_number TEXT NOT NULL,
                requested_amount REAL NOT NULL,
                fee REAL NOT NULL,
                net_amount REAL NOT NULL,
                status TEXT DEFAULT 'pending',
                created_at TEXT,
                processed_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS file_submit_categories (
                id {serial_pk},
                name TEXT NOT NULL UNIQUE,
                cutoff_time TEXT DEFAULT '10:00 PM',
                rate REAL DEFAULT 5.0,
                usdt_rate REAL DEFAULT 0.0394,
                required_format TEXT DEFAULT 'Uid pas cookies',
                report_col TEXT DEFAULT 'UID',
                is_active INTEGER DEFAULT 1
            )""",
            f"""CREATE TABLE IF NOT EXISTS file_submissions (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                category_id INTEGER,
                category_name TEXT NOT NULL,
                rate REAL DEFAULT 5.0,
                total_rows INTEGER DEFAULT 0,
                file_id TEXT NOT NULL,
                file_name TEXT,
                status TEXT DEFAULT 'pending',
                created_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS file_submit_rows (
                id {serial_pk},
                fsub_id INTEGER NOT NULL,
                user_id BIGINT NOT NULL,
                category_id INTEGER NOT NULL,
                category_name TEXT NOT NULL,
                rate REAL NOT NULL,
                identifier TEXT NOT NULL,
                raw_line TEXT,
                status TEXT DEFAULT 'pending',
                created_at TEXT
            )""",
            f"""CREATE TABLE IF NOT EXISTS work_admin_notifs (
                id {serial_pk},
                user_id BIGINT NOT NULL,
                sub_id INTEGER NOT NULL,
                admin_id BIGINT NOT NULL,
                message_id BIGINT NOT NULL
            )""",
            f"""CREATE TABLE IF NOT EXISTS guide_categories (
                id {serial_pk},
                name TEXT NOT NULL UNIQUE,
                guide_text TEXT,
                video_file_id TEXT,
                is_active INTEGER DEFAULT 1
            )""",
        ]
        for stmt in statements:
            await self.execute(stmt)

        migrations = [
            "ALTER TABLE admins ADD COLUMN admin_name TEXT DEFAULT 'Admin'",
            "ALTER TABLE users ADD COLUMN is_banned INTEGER DEFAULT 0",
            "ALTER TABLE users ADD COLUMN ban_reason TEXT DEFAULT ''",
            "ALTER TABLE users ADD COLUMN language TEXT DEFAULT 'bn'",
            "ALTER TABLE subcategories ADD COLUMN max_total_limit INTEGER DEFAULT 0",
            "ALTER TABLE subcategories ADD COLUMN daily_user_limit INTEGER DEFAULT 0",
            "ALTER TABLE subcategories ADD COLUMN auto_close_at TEXT DEFAULT ''",
            "ALTER TABLE hotmail_stock ADD COLUMN mail_type TEXT DEFAULT 'hotmail'",
        ]
        for m in migrations:
            try:
                await self.execute(m)
            except Exception:
                pass

        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await self.execute(
            "INSERT INTO admins (user_id, admin_name, added_by, created_at) VALUES (?, '👑 Owner', ?, ?) ON CONFLICT DO NOTHING"
            if self.use_pg
            else "INSERT OR IGNORE INTO admins (user_id, admin_name, added_by, created_at) VALUES (?, '👑 Owner', ?, ?)",
            (OWNER_ID, OWNER_ID, now_str),
        )

        defaults = {
            "bot_active": "1",
            "bot_auto_close_at": "",
            "min_withdraw": "50",
            "withdraw_fee": "5",
            "usdt_rate": "124",
            "referral_bonus": "3",
            "password_prefix": "succes@",
            "password_reset_time": "00:00",
            "task_timeout_minutes": "15",
            "name_gen_mode": "stock_fallback",
            "mail_stock_mode": "mixed",
            "support_link": "https://t.me/Talha_juba098",
            "extra_buttons_json": "[]",
            "main_btns_json": json.dumps({
                "work": "💼 Work",
                "fsub": "📁 File Submit",
                "bal": "💰 Balance",
                "wd": "💸 Withdraw",
                "ref": "🎁 My Referral",
                "sup": "🆘 Support",
                "new": "🆕 I'm New",
                "ai": "🤖 AI Assistant",
            }, ensure_ascii=False),
            "btn_switches_json": json.dumps({
                "work": 1, "fsub": 1, "bal": 1, "wd": 1, "ref": 1, "sup": 1, "new": 1, "ai": 1
            }),
            "btn_visibility_json": json.dumps({
                "work": 1, "fsub": 1, "bal": 1, "wd": 1, "ref": 1, "sup": 1, "new": 1, "ai": 1
            }),
            "main_btn_layout_json": json.dumps([
                ["work", "fsub"], ["bal", "wd"], ["ref", "sup"], ["new", "ai"]
            ]),
            "btn_notices_json": json.dumps({
                "work": "⚠️ বর্তমানে Work সেকশন সাময়িকভাবে বন্ধ আছে।",
                "fsub": "⚠️ বর্তমানে File Submit কার্যক্রম সাময়িকভাবে বন্ধ আছে।",
                "bal": "⚠️ ব্যালেন্স সার্ভার আপডেট হচ্ছে।",
                "wd": "⚠️ বর্তমানে পেমেন্ট ও উইথড্র সিস্টেম মেইনটেন্যান্সে রয়েছে।",
                "ref": "⚠️ রেফারেল সিস্টেম সাময়িকভাবে বন্ধ আছে।",
                "sup": "⚠️ সাপোর্ট টিম বর্তমানে অফলাইনে আছে।",
                "new": "⚠️ টিউটোরিয়াল সেকশন আপডেট হচ্ছে।",
                "ai": "⚠️ AI Assistant সাময়িকভাবে বন্ধ আছে।",
            }, ensure_ascii=False),
            "msg_welcome": "⭐ Welcome to {bot_name}!\n\n⭐ এই Bot-এর মাধ্যমে আপনি খুব সহজেই আপনার Account Work এবং Facebook / Gmail File Submit করে ইনকাম করতে পারবেন।\n\n⭐ কাজ শুরু করার আগে অবশ্যই Rules মেনে চলুন।\n\n⭐ নিচের Menu থেকে আপনার প্রয়োজনীয় Option বেছে নিন।",
            "msg_support": "💬 <b>Customer Support</b>\n\nযেকোনো সমস্যা বা প্রশ্নের জন্য নিচের বাটনে ক্লিক করে সাপোর্টে যোগাযোগ করুন।",
            "msg_ref_rules": "⚠️ <b>Referral Rules</b>\n\n• আপনার রেফারেল লিংক দিয়ে কেউ জয়েন করে কাজ করলে প্রতি কাজের জন্য আপনি <b>৳{bonus}</b> বোনাস পাবেন!\n• Fake বা নিজের রেফার নিজে করলে কমিশন বাতিল হবে।",
            "msg_work": "📝 আপনি কোন কাজটি করতে চান তা নির্বাচন করুন:",
            "msg_fsub": "📁 আপনি কোন ক্যাটাগরির ফাইল সাবমিট করতে চান তা নির্বাচন করুন:",
            "msg_bal": "💰 <b>Your Balance</b>\n\n💵 <b>Total Balance:</b> ৳{balance} (${usdt_bal} USDT)\n⏳ <b>Pending Withdraw:</b> ৳{pending}\n📈 <b>Total Income:</b> ৳{income}\n✅ <b>Completed Jobs:</b> {completed}\n🔍 <b>In Review Jobs:</b> {in_review}",
            "msg_wd": "💸 <b>উইথড্র মেথড বেছে নিন (সর্বনিম্ন ৳{min_w})</b>\n• bKash — ৳{fee} ফি\n• Nagad — ৳{fee} ফি\n• Binance — ৳{fee} ফি ($1 = ৳{usdt_rate})",
            "msg_ref": "🎁 <b>Refer & Earn</b>\n\n👥 <b>Total Refer:</b> {ref_count}\n💵 <b>Total Refer Income:</b> ৳{ref_earn}\n\n🔗 <b>Your referral link:</b>\n<code>{link}</code>",
            "msg_new": "🆕 আপনি কোন কাজের নিয়ম ও ভিডিও দেখতে চান?",
            "msg_fjoin": "📢 বটটি ব্যবহার করতে প্রথমে আমাদের অফিসিয়াল চ্যানেল ও গ্রুপে জয়েন করুন, তারপর নিচের <b>Joined</b> বাটনে চাপ দিন:",
            "msg_maintenance": "🔧 বটের আপডেটের কাজ চলতেছে। অনুগ্রহ করে কিছুক্ষণ পর আবার চেষ্টা করুন।",
            "btn_styles_json": "{}",
            "force_join_active": "0",
            "force_join_channels_json": "[]",
            "auto_tx_active": "0",
            "auto_tx_channel": "",
            "auto_tx_interval": "300",
        }
        for k, v in defaults.items():
            await self.execute(
                "INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT DO NOTHING"
                if self.use_pg
                else "INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)",
                (k, v),
            )

        existing_cat = await self.fetchone("SELECT id FROM categories LIMIT 1")
        if not existing_cat:
            cat_id = await self.execute_insert_returning_id(
                "INSERT INTO categories (name, emoji, is_active) VALUES (?, ?, ?)",
                ("Instagram", "📸", 1),
            )
            default_steps = [
                {
                    "name": "2FA Key",
                    "prompt": "আপনার 2FA Secret Key দিন (বট সাথে সাথে লাইভ ৬ ডিজিটের কোড দেবে):",
                    "validator": "2fa_generate",
                },
                {
                    "name": "Hotmail OTP",
                    "prompt": "আপনার মেইল ফুল টোকেন দিন (email|password|token|client_id):",
                    "validator": "hotmail_token",
                    "mail_type": "any",
                },
                {
                    "name": "Account Register (Cookies)",
                    "prompt": "অ্যাকাউন্টের Cookies দিন (সাবমিট করার সাথে সাথেই অ্যাডমিন প্যানেলে চলে যাবে):",
                    "validator": "cookies",
                },
            ]
            await self.execute(
                "INSERT INTO subcategories (category_id, name, rate, steps_json, is_active) VALUES (?, ?, ?, ?, ?)",
                (cat_id, "USA Instagram", 5.0, json.dumps(default_steps, ensure_ascii=False), 1),
            )

        existing_fsub = await self.fetchone("SELECT id FROM file_submit_categories LIMIT 1")
        if not existing_fsub:
            for cname, fmt, rcol in [
                ("Facebook", "Uid pas cookies", "UID"),
                ("Gmail", "email password 2fa", "Email"),
            ]:
                await self.execute(
                    "INSERT INTO file_submit_categories (name, cutoff_time, rate, usdt_rate, required_format, report_col, is_active) VALUES (?, ?, ?, ?, ?, ?, 1)",
                    (cname, "10:00 PM", 5.0, 0.0394, fmt, rcol),
                )

        existing_guide = await self.fetchone("SELECT id FROM guide_categories LIMIT 1")
        if not existing_guide:
            for gname, gtext in [
                ("Instagram", "📸 Instagram কাজের নিয়ম:\n১. 💼 Work -> 📸 Instagram Work ▸ -> USA Instagram • ৳5 এ ক্লিক করুন।\n২. বটের দেওয়া নাম, ইউজারনেম ও পাসওয়ার্ড কপি করে একাউন্ট খুলুন।\n৩. ধাপে ধাপে 2FA, Mail ও Cookies সাবমিট করুন।"),
                ("Facebook", "📘 Facebook File Submit গাইডলাইন এখনো আপডেট হয়নি।"),
                ("Gmail", "📧 Gmail File Submit গাইডলাইন এখনো আপডেট হয়নি।"),
            ]:
                await self.execute(
                    "INSERT INTO guide_categories (name, guide_text, video_file_id, is_active) VALUES (?, ?, ?, ?)",
                    (gname, gtext, "", 1),
                )


db = AsyncDatabase(DATABASE_URL)

# ==============================================================================
# IN-MEMORY CACHE & ACTIVE TASK REGISTRY
# ==============================================================================
_SETTINGS_CACHE: Dict[str, str] = {}
_ADMINS_CACHE: Optional[Dict[int, str]] = None
_USERS_CACHE: Dict[int, Dict[str, Any]] = {}
_CATS_CACHE: Optional[List[Dict[str, Any]]] = None
_SUBS_CACHE: Dict[int, List[Dict[str, Any]]] = {}
_FJOIN_OK_CACHE: Dict[int, float] = {}
ACTIVE_TASKS: Dict[int, Dict[str, Any]] = {}

DEFAULT_BTN_STYLES: Dict[str, str] = {
    "main_work": "success",
    "main_fsub": "primary",
    "main_bal": "primary",
    "main_wd": "primary",
    "main_ref": "primary",
    "main_sup": "primary",
    "main_new": "primary",
    "main_ai": "success",
    "main_extra": "primary",
    "main_admin": "danger",
    "work_cat": "primary",
    "work_sub": "primary",
    "work_back": "danger",
    "work_step": "success",
    "fsub_cat": "success",
    "cancel": "danger",
    "inline_fjoin": "primary",
    "inline_ref_fwd": "primary",
    "inline_ref_lb": "primary",
    "inline_ref_rules": "primary",
    "inline_wd_method": "primary",
    "inline_guide": "primary",
    "inline_support": "primary",
    "adm_toggle_bot": "primary",
    "adm_pending": "success",
    "adm_easy_rep": "success",
    "adm_gen_tools": "success",
    "adm_live_chk": "success",
    "adm_stock": "primary",
    "adm_work_mgr": "success",
    "adm_fsub_mgr": "success",
    "adm_back": "primary",
}

BTN_COLOR_GROUPS: Dict[str, Tuple[str, List[Tuple[str, str]]]] = {
    "main": (
        "🏠 Main Menu Buttons",
        [
            ("main_work", "💼 Work"),
            ("main_fsub", "📁 File Submit"),
            ("main_bal", "💰 Balance"),
            ("main_wd", "💸 Withdraw"),
            ("main_ref", "🎁 My Referral"),
            ("main_sup", "🆘 Support"),
            ("main_new", "🆕 I'm New"),
            ("main_ai", "🤖 AI Assistant"),
            ("main_extra", "➕ Extra Custom Buttons"),
            ("main_admin", "⚙️ Admin Panel"),
        ],
    ),
    "work": (
        "💼 Work & Flow Buttons",
        [
            ("work_cat", "📸 Work Category"),
            ("work_sub", "📌 Subcategory"),
            ("work_step", "🔑 Task Step Button"),
            ("work_back", "◀️ Work Menu Back"),
            ("fsub_cat", "📁 File Submit Category"),
            ("cancel", "❌ Cancel Button"),
        ],
    ),
    "inline": (
        "📩 User Inline Buttons",
        [
            ("inline_fjoin", "📢 Force Join & Check"),
            ("inline_ref_fwd", "📤 Forward Referral"),
            ("inline_ref_lb", "🏆 Team Leaderboard"),
            ("inline_ref_rules", "⚠️ Referral Rules"),
            ("inline_wd_method", "💳 Withdraw Methods"),
            ("inline_guide", "🎬 Guide Items"),
            ("inline_support", "📞 Contact Support"),
        ],
    ),
    "admin": (
        "⚙️ Admin Panel Buttons",
        [
            ("adm_toggle_bot", "🟢/🔴 Bot Status"),
            ("adm_pending", "📂 Pending Work"),
            ("adm_easy_rep", "📤 Easy Work Report"),
            ("adm_gen_tools", "🔐 2FA & Name Generator"),
            ("adm_live_chk", "🔍 Live Account Checker"),
            ("adm_stock", "📦 Stock & Mode"),
            ("adm_work_mgr", "🛠 Work & Steps"),
            ("adm_fsub_mgr", "📁 File Submit Cats"),
            ("adm_back", "⬅️ Back to Admin Panel"),
        ],
    ),
}


def btn_style(key: str) -> str:
    raw = _SETTINGS_CACHE.get("btn_styles_json", "{}")
    try:
        custom = json.loads(raw)
        if key in custom and custom[key] in ("primary", "success", "danger", "default"):
            return custom[key]
    except Exception:
        pass
    return DEFAULT_BTN_STYLES.get(key, "primary")


def style_badge(st: str) -> str:
    return {"primary": "🔵", "success": "🟢", "danger": "🔴", "default": "⚪"}.get(st, "🔵")


async def warm_caches() -> None:
    global _ADMINS_CACHE, _CATS_CACHE
    rows = await db.fetchall("SELECT key, value FROM settings")
    for r in rows:
        _SETTINGS_CACHE[r["key"]] = r["value"]
    adm_rows = await db.fetchall("SELECT user_id, admin_name FROM admins")
    _ADMINS_CACHE = {r["user_id"]: (r.get("admin_name") or "Admin") for r in adm_rows}
    _ADMINS_CACHE[OWNER_ID] = "👑 Owner"
    _CATS_CACHE = await db.fetchall("SELECT * FROM categories WHERE is_active = 1 ORDER BY id ASC")


async def get_setting(key: str, default: str = "") -> str:
    if key in _SETTINGS_CACHE:
        return _SETTINGS_CACHE[key]
    row = await db.fetchone("SELECT value FROM settings WHERE key = ?", (key,))
    val = row["value"] if row else default
    _SETTINGS_CACHE[key] = val
    return val


async def set_setting(key: str, value: str) -> None:
    _SETTINGS_CACHE[key] = value
    if db.use_pg:
        await db.execute(
            "INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value",
            (key, value),
        )
    else:
        await db.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (key, value))


async def is_admin(user_id: int) -> bool:
    global _ADMINS_CACHE
    if user_id == OWNER_ID:
        return True
    if _ADMINS_CACHE is None:
        adm_rows = await db.fetchall("SELECT user_id, admin_name FROM admins")
        _ADMINS_CACHE = {r["user_id"]: (r.get("admin_name") or "Admin") for r in adm_rows}
        _ADMINS_CACHE[OWNER_ID] = "👑 Owner"
    return user_id in _ADMINS_CACHE


async def get_all_admin_ids() -> List[int]:
    global _ADMINS_CACHE
    if _ADMINS_CACHE is None:
        adm_rows = await db.fetchall("SELECT user_id, admin_name FROM admins")
        _ADMINS_CACHE = {r["user_id"]: (r.get("admin_name") or "Admin") for r in adm_rows}
        _ADMINS_CACHE[OWNER_ID] = "👑 Owner"
    return list(_ADMINS_CACHE.keys())


async def ensure_user(update: Update) -> Dict[str, Any]:
    u = update.effective_user
    if u.id in _USERS_CACHE:
        return _USERS_CACHE[u.id]
    row = await db.fetchone("SELECT * FROM users WHERE user_id = ?", (u.id,))
    if not row:
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO users (user_id, username, full_name, joined_at) VALUES (?, ?, ?, ?)",
            (u.id, u.username or "", u.full_name or "", now_str),
        )
        row = await db.fetchone("SELECT * FROM users WHERE user_id = ?", (u.id,))
    _USERS_CACHE[u.id] = row
    return row


def invalidate_user_cache(user_id: int) -> None:
    _USERS_CACHE.pop(user_id, None)


def log_activity_bg(user_id: int, action_type: str, detail: str = "") -> None:
    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    asyncio.create_task(
        db.execute(
            "INSERT INTO activity_logs (user_id, action_type, detail, created_at) VALUES (?, ?, ?, ?)",
            (user_id, action_type, detail[:300], now_str),
        )
    )


async def get_active_categories() -> List[Dict[str, Any]]:
    global _CATS_CACHE
    if _CATS_CACHE is None:
        _CATS_CACHE = await db.fetchall("SELECT * FROM categories WHERE is_active = 1 ORDER BY id ASC")
    return _CATS_CACHE


async def get_active_subcategories(cat_id: int) -> List[Dict[str, Any]]:
    if cat_id not in _SUBS_CACHE:
        _SUBS_CACHE[cat_id] = await db.fetchall(
            "SELECT * FROM subcategories WHERE category_id = ? AND is_active = 1 ORDER BY id ASC",
            (cat_id,),
        )
    return _SUBS_CACHE[cat_id]


# ==============================================================================
# EXTERNAL & LOCAL API ENGINES (2FA TOTP, HOTMAIL/OUTLOOK OTP, LIVE CHECK, GROQ AI)
# ==============================================================================
def generate_local_totp(secret: str, digits: int = 6, period: int = 30) -> Tuple[Optional[str], int, Optional[str]]:
    clean = re.sub(r"[\s\-]+", "", secret.strip()).upper()
    if len(clean) < 8:
        return None, 0, "2FA Key খুব ছোট (কমপক্ষে ৮ অক্ষর হতে হবে)।"
    pad_len = (8 - len(clean) % 8) % 8
    clean_padded = clean + ("=" * pad_len)
    try:
        key = base64.b32decode(clean_padded, casefold=True)
    except Exception:
        return None, 0, "ভুল Base32 2FA Secret Key!"

    now = int(time.time())
    counter = now // period
    remaining = period - (now % period)
    msg = struct.pack(">Q", counter)
    digest = hmac.new(key, msg, hashlib.sha1).digest()
    offset = digest[-1] & 0x0F
    code_int = struct.unpack(">I", digest[offset : offset + 4])[0] & 0x7FFFFFFF
    otp = str(code_int % (10 ** digits)).zfill(digits)
    return otp, remaining, None


async def fetch_2fa_code(secret: str) -> Tuple[Optional[str], int, Optional[str]]:
    otp, rem, err = generate_local_totp(secret)
    if otp:
        return otp, rem, None
    try:
        sess = await get_http_session()
        async with sess.post(TOTP_API_URL, json={"secret": secret.strip(), "digits": 6, "period": 30, "algo": "SHA1"}) as resp:
            if resp.status == 200:
                data = await resp.json()
                if data.get("ok") and data.get("code"):
                    return str(data["code"]), int(data.get("remaining", 30)), None
    except Exception as e:
        logger.warning(f"2FA API fallback error: {e}")
    return None, 0, err or "ভ্যালিড 2FA কোড তৈরি করা যায়নি।"


def detect_mail_type(raw_token: str) -> str:
    parts = [p.strip() for p in raw_token.strip().split("|")]
    email = parts[0].lower() if parts else ""
    has_rec = len(parts) >= 5 and "@" in parts[4]
    if email.endswith("@outlook.fr"):
        return "rec_fr_outlook" if has_rec else "fr_outlook"
    elif email.endswith("@outlook.com"):
        return "rec_outlook" if has_rec else "outlook"
    else:
        return "rec_hotmail" if has_rec else "hotmail"


async def fetch_hotmail_otp_details(raw_token: str, retries: int = 1) -> Dict[str, Any]:
    """Calls https://code.yamin.bd/api.php?action=fetch with concurrency protection."""
    parts = [p.strip() for p in raw_token.strip().split("|")]
    if len(parts) < 4:
        return {"ok": False, "error": "ভুল ফরম্যাট! `email|password|refresh_token|client_id` হতে হবে।"}
    payload = {
        "email": parts[0],
        "password": parts[1],
        "refresh_token": parts[2],
        "client_id": parts[3],
    }
    sess = await get_http_session()
    last_err = "ইনবক্সে এখনো কোনো কোড পাওয়া যায়নি।"
    for attempt in range(retries):
        try:
            async with MAIL_API_SEM:
                async with sess.post(HOTMAIL_API_URL, json=payload) as resp:
                    if resp.status == 200:
                        data = await resp.json(content_type=None)
                        msgs = data.get("messages") or []
                        subject = ""
                        snippet = ""
                        if msgs and isinstance(msgs, list):
                            first_m = msgs[0]
                            if isinstance(first_m, dict):
                                subject = str(first_m.get("subject") or first_m.get("title") or "")
                                snippet = str(first_m.get("body") or first_m.get("text") or first_m.get("snippet") or "")
                            else:
                                snippet = str(first_m)
                        code = str(data.get("code") or "").strip()
                        if not code and (subject or snippet):
                            m_code = re.search(r"\b(\d{4,8})\b", f"{subject} {snippet}")
                            if m_code:
                                code = m_code.group(1)
                        if data.get("status") or code or subject or snippet:
                            return {
                                "ok": True,
                                "email": parts[0],
                                "code": code or "N/A",
                                "subject": subject or "Latest Inbox Message",
                                "message": snippet[:200] if snippet else (code or "No message preview"),
                            }
                        last_err = data.get("message") or data.get("error") or "ইনবক্সে এখনো নতুন কোনো OTP কোড আসেনি।"
                    else:
                        last_err = f"API স্ট্যাটাস: {resp.status}"
        except Exception as e:
            last_err = f"কানেকশন এরর: {e}"
        if attempt < retries - 1:
            await asyncio.sleep(2.0)
    return {"ok": False, "email": parts[0], "error": last_err}


def build_live_mail_text(res: Dict[str, Any], live_on: bool = True, auto_stopped: bool = False) -> str:
    now_t = datetime.datetime.now(BD_TZ).strftime("%I:%M:%S %p")
    if res.get("ok"):
        txt = (
            f"📩 <b>Outlook / Hotmail OTP Found!</b>\n"
            f"📧 <b>Email:</b> <code>{res.get('email')}</code>\n"
            f"📌 <b>Subject:</b> {res.get('subject')}\n"
            f"🔢 <b>Code / Message:</b> <code>{res.get('code')}</code>"
        )
    else:
        txt = (
            f"📩 <b>Outlook / Hotmail Live Reader</b>\n"
            f"📧 <b>Email:</b> <code>{res.get('email', 'N/A')}</code>\n"
            f"⏳ <b>Status:</b> {res.get('error')}"
        )
    if live_on:
        txt += f"\n⏳ <i>লাইভ অটো-আপডেট চলছে (৬০ সেকেন্ড পর অটো-অফ হবে • {now_t})</i>"
    elif auto_stopped:
        txt += f"\n⏹ <i>৬০ সেকেন্ড পূর্ণ হওয়ায় অটো-আপডেট বন্ধ হয়েছে ({now_t})</i>"
    else:
        txt += f"\n⏹ <i>লাইভ অটো-আপডেট বন্ধ করা হয়েছে ({now_t})</i>"
    return txt


def build_live_mail_kb(key: str, code_val: Optional[str], live_on: bool = True) -> InlineKeyboardMarkup:
    row1 = [ikb_btn("🔄 Refresh Code", callback_data=f"live_ref:{key}", style="success")]
    if code_val and code_val != "N/A":
        row1.append(ikb_btn("📋 Copy Code", copy_text=code_val, style="primary"))
    if live_on:
        row1.append(ikb_btn("⏹ Off", callback_data=f"live_off:{key}", style="danger"))
    return InlineKeyboardMarkup([row1])


def build_live_2fa_text(secret: str, otp: str, rem: int, live_on: bool = True, auto_stopped: bool = False) -> str:
    now_t = datetime.datetime.now(BD_TZ).strftime("%I:%M:%S %p")
    txt = (
        f"🔐 <b>Live 2FA Authenticator</b>\n"
        f"🔑 <b>Key:</b> <code>{secret[:12]}...</code>\n"
        f"🔢 <b>2FA Code:</b> <code>{otp}</code>\n"
        f"⏱ <b>Time Remaining:</b> {rem}s"
    )
    if live_on:
        txt += f"\n⏳ <i>লাইভ অটো-আপডেট চলছে (৬০ সেকেন্ড পর অটো-অফ হবে • {now_t})</i>"
    elif auto_stopped:
        txt += f"\n⏹ <i>৬০ সেকেন্ড পূর্ণ হওয়ায় অটো-আপডেট বন্ধ হয়েছে ({now_t})</i>"
    else:
        txt += f"\n⏹ <i>অটো-আপডেট বন্ধ করা হয়েছে ({now_t})</i>"
    return txt


def build_live_2fa_kb(key: str, otp: str, live_on: bool = True) -> InlineKeyboardMarkup:
    row1 = [
        ikb_btn("🔄 Refresh", callback_data=f"live_ref:{key}", style="success"),
        ikb_btn("📋 Copy Code", copy_text=otp, style="primary"),
    ]
    if live_on:
        row1.append(ikb_btn("⏹ Off", callback_data=f"live_off:{key}", style="danger"))
    return InlineKeyboardMarkup([row1])


async def start_live_updater(bot, kind: str, val: str, chat_id: int, msg_id: int) -> str:
    key = uuid.uuid4().hex[:10]
    LIVE_META[key] = {
        "kind": kind,
        "val": val,
        "chat_id": chat_id,
        "msg_id": msg_id,
        "on": True,
        "expires_at": time.time() + 600,
    }

    async def _safe_edit(txt: str, kb: InlineKeyboardMarkup) -> None:
        try:
            await bot.edit_message_text(
                chat_id=chat_id,
                message_id=msg_id,
                text=txt,
                parse_mode=ParseMode.HTML,
                reply_markup=kb,
            )
        except RetryAfter as ra:
            await asyncio.sleep(min(float(ra.retry_after) + 0.5, 10.0))
        except Exception:
            pass

    async def _loop():
        last_res: Optional[Dict[str, Any]] = None
        last_otp: str = "000000"
        last_rem: int = 30
        try:
            # 60 seconds total window; adaptive interval under very high load
            elapsed = 0
            while elapsed < 60:
                step_sec = 10 if len(LIVE_UPDATERS) > 250 else 5
                await asyncio.sleep(step_sec)
                elapsed += step_sec
                meta = LIVE_META.get(key)
                if not meta or not meta.get("on"):
                    return
                if kind == "mail":
                    res = await fetch_hotmail_otp_details(val, retries=1)
                    last_res = res
                    txt = build_live_mail_text(res, live_on=True)
                    kb = build_live_mail_kb(key, res.get("code"), live_on=True)
                else:
                    otp, rem, _ = await fetch_2fa_code(val)
                    if not otp:
                        return
                    last_otp, last_rem = otp, rem
                    txt = build_live_2fa_text(val, otp, rem, live_on=True)
                    kb = build_live_2fa_kb(key, otp, live_on=True)
                await _safe_edit(txt, kb)

            # 60 seconds completed -> auto-stop and update message UI cleanly
            meta = LIVE_META.get(key)
            if meta and meta.get("on"):
                meta["on"] = False
                if kind == "mail":
                    res = last_res or await fetch_hotmail_otp_details(val, retries=1)
                    txt = build_live_mail_text(res, live_on=False, auto_stopped=True)
                    kb = build_live_mail_kb(key, res.get("code"), live_on=False)
                else:
                    otp, rem, _ = await fetch_2fa_code(val)
                    otp = otp or last_otp
                    rem = rem if otp else last_rem
                    txt = build_live_2fa_text(val, otp, rem, live_on=False, auto_stopped=True)
                    kb = build_live_2fa_kb(key, otp, live_on=False)
                await _safe_edit(txt, kb)
        finally:
            meta = LIVE_META.get(key)
            if meta:
                meta["on"] = False
            LIVE_UPDATERS.pop(key, None)

    LIVE_UPDATERS[key] = asyncio.create_task(_loop())
    return key


async def ask_groq_ai(
    user_question: str,
    bot_name: str,
    user_ctx: str = "",
    history: Optional[List[Dict[str, str]]] = None,
) -> str:
    if not GROQ_API_KEY:
        return "⚠️ AI Assistant এখনো কনফিগার করা হয়নি। Render Environment Variables-এ `GROQ_API_KEY` যোগ করুন।"

    system_prompt = (
        f"You are an intelligent, warm, friendly, and natural AI assistant inside '{bot_name}' on Telegram. "
        "Reply naturally in the user's language (Bangla, Banglish, or English) to ANY topic—casual chat, personal/playful questions, "
        "general knowledge, coding, study, writing, math, or advice. Never give robotic refusals on harmless questions. "
        "If the user asks about this bot, you also know it supports Work (Instagram/Facebook tasks with 2FA, Mail OTP, Cookies), "
        "File Submit (.xlsx), Balance & History, Withdraw (bKash, Nagad, Binance), and Referrals."
    )
    if user_ctx:
        system_prompt += f"\nCurrent user profile: {user_ctx}"

    messages = [{"role": "system", "content": system_prompt}]
    if history:
        for h in history[-10:]:
            role = "assistant" if h.get("role") == "assistant" else "user"
            messages.append({"role": role, "content": h.get("content", "")})
    messages.append({"role": "user", "content": user_question})

    sess = await get_http_session()
    url = "https://api.groq.com/openai/v1/chat/completions"
    headers = {
        "Authorization": f"Bearer {GROQ_API_KEY}",
        "Content-Type": "application/json",
    }

    models_to_try = []
    for m in (GROQ_MODEL, "llama-3.3-70b-versatile", "llama-3.1-8b-instant"):
        if m and m not in models_to_try:
            models_to_try.append(m)

    last_err = ""
    for m_name in models_to_try:
        payload = {
            "model": m_name,
            "messages": messages,
            "temperature": 0.75,
            "max_tokens": 1500,
        }
        try:
            async with sess.post(url, headers=headers, json=payload) as resp:
                if resp.status == 200:
                    data = await resp.json()
                    choices = data.get("choices") or []
                    if choices:
                        reply = ((choices[0].get("message") or {}).get("content") or "").strip()
                        if reply:
                            return reply
                raw_e = await resp.text()
                try:
                    ej = json.loads(raw_e)
                    err_m = str((ej.get("error") or {}).get("message") or raw_e)[:180]
                except Exception:
                    err_m = raw_e[:180]
                logger.warning(f"Groq API error ({m_name}) {resp.status}: {err_m}")
                if resp.status in (401, 403):
                    return f"❌ Groq API Key সমস্যা (Error {resp.status}): {err_m}"
                last_err = f"Code {resp.status}: {err_m}"
        except Exception as e:
            logger.warning(f"Groq connection error ({m_name}): {e}")
            last_err = str(e)[:180]

    return f"❌ Groq AI এরর: {last_err}"


async def check_fb_account_live(uid_or_link: str) -> Tuple[str, str]:
    uid = uid_or_link.strip().rstrip("/").split("/")[-1].split("?")[0]
    if "profile.php?id=" in uid_or_link:
        m = re.search(r"id=(\d+)", uid_or_link)
        if m:
            uid = m.group(1)
    url = f"https://graph.facebook.com/{uid}/picture?type=normal&redirect=false"
    try:
        sess = await get_http_session()
        async with sess.get(url) as resp:
            if resp.status == 200:
                data = await resp.json(content_type=None)
                pic_url = (data.get("data") or {}).get("url", "")
                if pic_url and "static.xx.fbcdn.net" not in pic_url:
                    return "LIVE 🟢", uid
                elif pic_url:
                    return "LIVE (Default Pic) 🟡", uid
            return "DEAD / LOCKED 🔴", uid
    except Exception as e:
        return f"ERROR ({e}) ⚠️", uid


async def check_ig_account_live(username: str) -> Tuple[str, str]:
    uname = username.strip().lstrip("@").split("/")[-1].split("?")[0]
    url = f"https://www.instagram.com/{uname}/"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    }
    try:
        sess = await get_http_session()
        async with sess.get(url, headers=headers, allow_redirects=True) as resp:
            if resp.status == 404:
                return "DEAD / NOT FOUND 🔴", uname
            body = await resp.text()
            if '"user_id"' in body or f'"username":"{uname.lower()}"' in body.lower() or f"(@{uname.lower()})" in body.lower():
                return "LIVE 🟢", uname
            if "Page Not Found" in body or "Sorry, this page isn't available" in body:
                return "DEAD / SUSPENDED 🔴", uname
            if resp.status == 200:
                return "LIVE / CHECKED 🟡", uname
            return f"STATUS {resp.status} ⚠️", uname
    except Exception as e:
        return f"ERROR ({e}) ⚠️", uname


# ==============================================================================
# STOCK, PASSWORD, SMART USERNAME POOL & VALIDATION HELPERS
# ==============================================================================
async def get_current_password() -> str:
    prefix = await get_setting("password_prefix", "succes@")
    reset_time_str = await get_setting("password_reset_time", "00:00")
    now_bd = datetime.datetime.now(BD_TZ)
    try:
        rh, rm = [int(x) for x in reset_time_str.split(":")]
    except Exception:
        rh, rm = 0, 0
    reset_dt_today = now_bd.replace(hour=rh, minute=rm, second=0, microsecond=0)
    effective_date = now_bd - datetime.timedelta(days=1) if now_bd < reset_dt_today else now_bd
    return f"{prefix}{effective_date.day}"


async def notify_admins_low_stock(bot, stock_type: str, remaining: int) -> None:
    if remaining in (50, 20, 10, 0):
        for aid in await get_all_admin_ids():
            try:
                await bot.send_message(
                    chat_id=aid,
                    text=f"⚠️ <b>Low Stock Alert!</b>\n📦 <b>{stock_type}</b> স্টকে মাত্র <b>{remaining}টি</b> বাকি আছে!",
                    parse_mode=ParseMode.HTML,
                )
            except Exception:
                pass


async def acquire_name_and_username(user_id: int, bot=None) -> Tuple[Optional[str], Optional[str], Optional[int], Optional[int], str]:
    mode = await get_setting("name_gen_mode", "stock_fallback")
    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    chosen_name: Optional[str] = None
    chosen_uname: Optional[str] = None
    name_sid: Optional[int] = None
    uname_sid: Optional[int] = None

    if mode in ("stock_fallback", "stock_only"):
        n_row = await db.fetchone("SELECT * FROM name_stock WHERE status = 'available' ORDER BY id ASC LIMIT 1")
        if n_row:
            await db.execute("UPDATE name_stock SET status = 'used', used_by = ?, used_at = ? WHERE id = ?", (user_id, now_str, n_row["id"]))
            chosen_name = n_row["full_name"]
            name_sid = n_row["id"]
            if bot:
                rem_n = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock WHERE status = 'available'"))["c"]
                asyncio.create_task(notify_admins_low_stock(bot, "Name Stock", rem_n))

        u_row = await db.fetchone("SELECT * FROM username_stock WHERE status = 'available' ORDER BY id ASC LIMIT 1")
        if u_row:
            await db.execute("UPDATE username_stock SET status = 'used', used_by = ?, used_at = ? WHERE id = ?", (user_id, now_str, u_row["id"]))
            chosen_uname = u_row["username"]
            uname_sid = u_row["id"]
            if bot:
                rem_u = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock WHERE status = 'available'"))["c"]
                asyncio.create_task(notify_admins_low_stock(bot, "Username Stock", rem_u))

        if mode == "stock_only" and (not chosen_name or not chosen_uname):
            if name_sid:
                await db.execute("UPDATE name_stock SET status = 'available', used_by = NULL WHERE id = ?", (name_sid,))
            if uname_sid:
                await db.execute("UPDATE username_stock SET status = 'available', used_by = NULL WHERE id = ?", (uname_sid,))
            return None, None, None, None, "❌ স্টকে Name বা Username শেষ হয়ে গেছে! অনুগ্রহ করে অ্যাডমিনকে জানান।"

    if not chosen_name or not chosen_uname:
        rec = await db.fetchone(
            "SELECT * FROM recycled_usernames WHERE last_user_id != ? ORDER BY id ASC LIMIT 1",
            (user_id,),
        )
        if rec:
            await db.execute("DELETE FROM recycled_usernames WHERE id = ?", (rec["id"],))
            if not chosen_name:
                chosen_name = rec["full_name"]
            if not chosen_uname:
                chosen_uname = rec["username"]
        else:
            for _ in range(15):
                fn = random.choice(FIRST_NAMES)
                ln = random.choice(LAST_NAMES)
                if not chosen_name:
                    chosen_name = f"{fn} {ln}"
                if not chosen_uname:
                    cand = f"{fn.lower()}{ln.lower()}{random.randint(100, 9999)}{random.choice('abcdefghijklmnopqrstuvwxyz')}"
                    exists = await db.fetchone("SELECT username FROM used_usernames WHERE username = ?", (cand,))
                    if not exists:
                        await db.execute("INSERT INTO used_usernames (username, created_at) VALUES (?, ?)", (cand, now_str))
                        chosen_uname = cand
                        break
            if not chosen_uname:
                chosen_uname = f"user{uuid.uuid4().hex[:10]}"
            if not chosen_name:
                chosen_name = "Alex Carter"

    return chosen_name, chosen_uname, name_sid, uname_sid, ""


async def acquire_hotmail_from_stock(user_id: int, bot=None, mail_type: Optional[str] = None) -> Optional[Dict[str, Any]]:
    mtype = mail_type or (await get_setting("mail_stock_mode", "mixed"))
    if mtype in ("mixed", "any", ""):
        row = await db.fetchone("SELECT * FROM hotmail_stock WHERE status = 'available' ORDER BY id ASC LIMIT 1")
    else:
        row = await db.fetchone("SELECT * FROM hotmail_stock WHERE status = 'available' AND mail_type = ? ORDER BY id ASC LIMIT 1", (mtype,))
    if not row:
        return None
    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    await db.execute("UPDATE hotmail_stock SET status = 'used', used_by = ?, used_at = ? WHERE id = ?", (user_id, now_str, row["id"]))
    if bot:
        rem = (await db.fetchone("SELECT COUNT(*) AS c FROM hotmail_stock WHERE status = 'available'"))["c"]
        asyncio.create_task(notify_admins_low_stock(bot, "Hotmail Stock", rem))
    return row


async def release_task_resources(task: Dict[str, Any], user_id: int) -> None:
    if task.get("name_stock_id"):
        await db.execute("UPDATE name_stock SET status = 'available', used_by = NULL, used_at = NULL WHERE id = ?", (task["name_stock_id"],))
    if task.get("uname_stock_id"):
        await db.execute("UPDATE username_stock SET status = 'available', used_by = NULL, used_at = NULL WHERE id = ?", (task["uname_stock_id"],))
    elif task.get("gen_username") and task.get("gen_name"):
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO recycled_usernames (username, full_name, last_user_id, created_at) VALUES (?, ?, ?, ?) ON CONFLICT DO NOTHING"
            if db.use_pg
            else "INSERT OR IGNORE INTO recycled_usernames (username, full_name, last_user_id, created_at) VALUES (?, ?, ?, ?)",
            (task["gen_username"], task["gen_name"], user_id, now_str),
        )
    if task.get("hotmail_stock_id"):
        await db.execute("UPDATE hotmail_stock SET status = 'available', used_by = NULL, used_at = NULL WHERE id = ?", (task["hotmail_stock_id"],))


UUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")
EMAIL_RE = re.compile(r"^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}$")
ALL_MAIL_DOMAINS = ("@hotmail.com", "@outlook.com", "@outlook.fr", "@live.com", "@msn.com")
GMAIL_DOMAINS = ("@gmail.com", "@googlemail.com")


def is_valid_cookies_format(val: str) -> bool:
    v = val.strip()
    if len(v) < 20:
        return False
    if v.startswith("[") or v.startswith("{"):
        try:
            parsed = json.loads(v)
            if isinstance(parsed, (list, dict)):
                return True
        except Exception:
            pass
    return any(k in v for k in ("c_user=", "xs=", "sessionid=", "ds_user_id=", "csrftoken=", "datr=", "sb="))


async def validate_step_input(validator_type: str, text: str, required_mail_type: str = "any") -> Tuple[bool, str, str]:
    val = text.strip()
    if validator_type == "hotmail_token":
        parts = [p.strip() for p in val.split("|")]
        if len(parts) < 4:
            return False, "❌ ভুল ফরম্যাট! মেইল ফুল টোকেনটি অবশ্যই `email|password|refresh_token|client_id` থাকতে হবে।", ""
        email = parts[0].lower()
        pwd = parts[1]
        refresh_token = parts[2]
        client_id = parts[3]
        if not any(email.endswith(d) for d in ALL_MAIL_DOMAINS) or "@" not in email:
            return False, "❌ ভ্যালিড Hotmail / Outlook / FR Outlook ইমেইল পাওয়া যায়নি!", ""
        if len(pwd) < 3:
            return False, "❌ পাসওয়ার্ড অংশটি সঠিক নয়!", ""
        if not refresh_token.startswith("M.") or len(refresh_token) < 40:
            return False, "❌ Refresh Token সঠিক নয়! সম্পূর্ণ ফুল টোকেন দিন।", ""
        if not UUID_RE.match(client_id):
            return False, "❌ Client ID (UUID) সঠিক নয়!", ""
        detected = detect_mail_type(val)
        if required_mail_type and required_mail_type != "any" and detected != required_mail_type:
            expected_lbl = MAIL_TYPE_LABELS.get(required_mail_type, required_mail_type)
            return False, f"❌ এই কাজে শুধুমাত্র <b>{expected_lbl}</b> গ্রহণযোগ্য! আপনি দিয়েছেন: <code>{MAIL_TYPE_LABELS.get(detected, detected)}</code>", ""
        return True, "", email
    elif validator_type == "mail_only_hotmail":
        email = val.lower()
        if not EMAIL_RE.match(email) or not any(email.endswith(d) for d in ALL_MAIL_DOMAINS):
            return False, "❌ ভ্যালিড Hotmail / Outlook / FR Outlook ইমেইল দিন (যেমন: <code>name@hotmail.com</code> বা <code>name@outlook.com</code>)!", ""
        return True, "", email
    elif validator_type == "mail_only_gmail":
        email = val.lower()
        if not EMAIL_RE.match(email) or not any(email.endswith(d) for d in GMAIL_DOMAINS):
            return False, "❌ ভ্যালিড Gmail অ্যাড্রেস দিন (যেমন: <code>example@gmail.com</code>)!", ""
        return True, "", email
    elif validator_type in ("2fa", "2fa_generate"):
        clean = re.sub(r"[\s\-]+", "", val).upper()
        if len(clean) < 8:
            return False, "❌ ভ্যালিড 2FA Secret Key দিন (কমপক্ষে ৮ অক্ষরের)।", ""
        otp, _, err = generate_local_totp(clean)
        if not otp:
            return False, f"❌ {err}", ""
        return True, "", ""
    elif validator_type == "cookies":
        if not is_valid_cookies_format(val):
            return False, "❌ ভ্যালিড Cookies ফরম্যাট নয়! (`c_user=...; xs=...` বা `sessionid=...` বা JSON দিন)", ""
        c_hash = hashlib.sha256(val.encode("utf-8")).hexdigest()
        dup = await db.fetchone("SELECT cookie_hash FROM used_cookies WHERE cookie_hash = ?", (c_hash,))
        if dup:
            return False, "🚫 <b>ডুপ্লিকেট Cookies!</b> এই Cookies-টি আগেও সাবমিট করা হয়েছে। নতুন একাউন্টের Cookies দিন।", ""
        return True, "", c_hash
    else:
        if len(val) < 2:
            return False, "❌ অনুগ্রহ করে সঠিক তথ্য দিন।", ""
        return True, "", ""


# ==============================================================================
# FORCE JOIN & BUTTON SWITCH / VISIBILITY / PHOTO HELPERS
# ==============================================================================
async def get_force_join_channels() -> List[Dict[str, str]]:
    raw = await get_setting("force_join_channels_json", "[]")
    try:
        return json.loads(raw) or []
    except Exception:
        return []


async def check_force_join(update: Update, context: ContextTypes.DEFAULT_TYPE) -> bool:
    uid = update.effective_user.id
    if await is_admin(uid):
        return True
    if await get_setting("force_join_active", "0") != "1":
        return True
    channels = await get_force_join_channels()
    if not channels:
        return True
    now_ts = time.time()
    if now_ts - _FJOIN_OK_CACHE.get(uid, 0) < 60:
        return True

    unjoined = []
    for ch_obj in channels:
        ch = ch_obj["channel"]
        try:
            member = await context.bot.get_chat_member(chat_id=ch, user_id=uid)
            if member.status not in ("member", "administrator", "creator"):
                unjoined.append(ch_obj)
        except Exception:
            continue

    if not unjoined:
        _FJOIN_OK_CACHE[uid] = now_ts
        return True

    fjoin_st = btn_style("inline_fjoin")
    btns = [[ikb_btn(f"📢 {c.get('label', 'Join Channel')}", url=c["link"], style=fjoin_st)] for c in unjoined]
    btns.append([ikb_btn("✅ Joined / Check Again", callback_data="fjoin:check", style=fjoin_st)])
    if update.effective_message:
        fj_msg = await get_setting("msg_fjoin", "📢 বটটি ব্যবহার করতে প্রথমে আমাদের অফিসিয়াল চ্যানেলে জয়েন করুন:")
        await reply_with_optional_photo(update.effective_message, fj_msg, "photo_fjoin", reply_markup=InlineKeyboardMarkup(btns))
    return False


async def get_main_btn_labels() -> Dict[str, str]:
    raw = await get_setting("main_btns_json", "{}")
    defaults = {
        "work": "💼 Work", "fsub": "📁 File Submit", "bal": "💰 Balance",
        "wd": "💸 Withdraw", "ref": "🎁 My Referral", "sup": "🆘 Support",
        "new": "🆕 I'm New", "ai": "🤖 AI Assistant"
    }
    try:
        defaults.update(json.loads(raw))
    except Exception:
        pass
    return defaults


async def get_btn_switches() -> Dict[str, int]:
    try:
        return json.loads(await get_setting("btn_switches_json", "{}"))
    except Exception:
        return {}


async def get_btn_visibility() -> Dict[str, int]:
    try:
        return json.loads(await get_setting("btn_visibility_json", "{}"))
    except Exception:
        return {}


async def get_btn_notices() -> Dict[str, str]:
    try:
        return json.loads(await get_setting("btn_notices_json", "{}"))
    except Exception:
        return {}


DEFAULT_MAIN_LAYOUT = [["work", "fsub"], ["bal", "wd"], ["ref", "sup"], ["new", "ai"]]


async def get_main_btn_layout() -> List[List[str]]:
    raw = await get_setting("main_btn_layout_json", "")
    try:
        layout = json.loads(raw) if raw else []
    except Exception:
        layout = []
    if not layout or not isinstance(layout, list):
        layout = [list(r) for r in DEFAULT_MAIN_LAYOUT]
    present = {k for r in layout for k in r}
    for k in ("work", "fsub", "bal", "wd", "ref", "sup", "new", "ai"):
        if k not in present:
            layout.append([k])
    return [r for r in layout if r]


async def main_keyboard(user_id: int) -> ReplyKeyboardMarkup:
    lbl = await get_main_btn_labels()
    vis = await get_btn_visibility()
    layout = await get_main_btn_layout()
    extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))

    rows = []
    for row_keys in layout:
        r = []
        for k in row_keys:
            if vis.get(k, 1) and k in lbl:
                r.append(kb_btn(lbl[k], style=btn_style(f"main_{k}")))
        if r:
            rows.append(r)

    for i in range(0, len(extra_btns), 2):
        rows.append([kb_btn(b["label"], style=btn_style("main_extra")) for b in extra_btns[i : i + 2]])

    if await is_admin(user_id):
        rows.append([kb_btn("⚙️ Admin Panel", style=btn_style("main_admin"))])

    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


async def work_categories_keyboard() -> ReplyKeyboardMarkup:
    cats = await get_active_categories()
    rows = [[kb_btn(f"{c.get('emoji', '📌')} {c['name']} Work ▸", style=btn_style("work_cat"))] for c in cats]
    rows.append([kb_btn("❌ Cancel", style=btn_style("cancel"))])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


async def work_subcategories_keyboard(cat_id: int) -> ReplyKeyboardMarkup:
    subs = await get_active_subcategories(cat_id)
    rows = [[kb_btn(f"{s['name']} • ৳{s['rate']:.0f}", style=btn_style("work_sub"))] for s in subs]
    rows.append([kb_btn("◀️ Work Menu ▸", style=btn_style("work_back")), kb_btn("❌ Cancel", style=btn_style("cancel"))])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


async def admin_panel_keyboard() -> InlineKeyboardMarkup:
    bot_active = (await get_setting("bot_active", "1")) == "1"
    fj_active = (await get_setting("force_join_active", "0")) == "1"
    status_label = "🟢 Bot Status: ON" if bot_active else "🔴 Bot Status: OFF"
    fj_label = "📢 Force Join: ON" if fj_active else "📢 Force Join: OFF"
    kb = [
        [
            ikb_btn(status_label, callback_data="adm:toggle_bot", style="success" if bot_active else "danger"),
            ikb_btn(fj_label, callback_data="adm:fjoin_mgr", style="primary"),
        ],
        [
            ikb_btn("📂 Pending Work", callback_data="adm:pending_files", style=btn_style("adm_pending")),
            ikb_btn("📤 Easy Work Report", callback_data="adm:easy_work_rep", style=btn_style("adm_easy_rep")),
        ],
        [
            ikb_btn("📁 Pending File Submit", callback_data="adm:pending_fsub", style="primary"),
            ikb_btn("📊 File Submit Report (.xlsx)", callback_data="adm:fsub_report_pick", style="primary"),
        ],
        [
            ikb_btn("🔐 2FA & Name Generator", callback_data="adm:gen_tools", style=btn_style("adm_gen_tools")),
            ikb_btn("🔍 Live Account Checker", callback_data="adm:live_checker", style=btn_style("adm_live_chk")),
        ],
        [
            ikb_btn("📦 Stock & Generator Mode", callback_data="adm:stock_mgr", style=btn_style("adm_stock")),
            ikb_btn("⏱ Timers & Auto-Close", callback_data="adm:timer_mgr", style="primary"),
        ],
        [
            ikb_btn("🛠 Work & Steps", callback_data="adm:work_mgr", style=btn_style("adm_work_mgr")),
            ikb_btn("📁 File Submit Cats", callback_data="adm:fsub_mgr", style=btn_style("adm_fsub_mgr")),
        ],
        [
            ikb_btn("💸 Pending Withdraws", callback_data="adm:pending_wds", style="primary"),
            ikb_btn("💰 Balance & Withdraw", callback_data="adm:bal_mgr", style="primary"),
        ],
        [
            ikb_btn("🎛 Button ON/OFF & Notice", callback_data="adm:btn_switches", style="primary"),
            ikb_btn("⌨️ Main Buttons & Hide", callback_data="adm:btn_mgr", style="primary"),
        ],
        [
            ikb_btn("🔑 Password Settings", callback_data="adm:pwd_mgr", style="primary"),
            ikb_btn("🎬 আমি নতুন (Guides)", callback_data="adm:guide_mgr", style="primary"),
        ],
        [
            ikb_btn("👥 User Directory", callback_data="adm:user_dir:0", style="primary"),
            ikb_btn("👁 View User Inbox", callback_data="adm:view_inbox_ask", style="primary"),
        ],
        [
            ikb_btn("📩 Send to User Inbox", callback_data="adm:inbox_upload", style="primary"),
            ikb_btn("📜 File History Report", callback_data="adm:file_history", style="primary"),
        ],
        [
            ikb_btn("📢 Broadcast", callback_data="adm:broadcast", style="primary"),
            ikb_btn("💸 Auto Payment Proof", callback_data="adm:tx_menu", style="primary"),
        ],
        [
            ikb_btn("📝 Edit Messages & Photos", callback_data="adm:edit_msgs", style="primary"),
            ikb_btn("🎨 Button Colors", callback_data="adm:color_mgr", style="primary"),
        ],
        [
            ikb_btn("👮 Manage Admins", callback_data="adm:admins", style="primary"),
            ikb_btn("🆘 Edit Support Link", callback_data="adm:edit_support", style="primary"),
        ],
        [
            ikb_btn("🗑 Delete User Data", callback_data="adm:del_user", style="danger"),
            ikb_btn("❌ Close Panel", callback_data="adm:close", style="danger"),
        ],
    ]
    return InlineKeyboardMarkup(kb)


def back_to_admin_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([[ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style=btn_style("adm_back"))]])


MSG_SLOTS: Dict[str, Tuple[str, Optional[str], str]] = {
    "welcome": ("👋 Welcome Message", "msg_welcome", "photo_welcome"),
    "support": ("💬 Support Message", "msg_support", "photo_support"),
    "ref_rules": ("⚠️ Referral Rules", "msg_ref_rules", "photo_ref_rules"),
    "work": ("💼 Work Menu", "msg_work", "photo_work"),
    "fsub": ("📁 File Submit Menu", "msg_fsub", "photo_fsub"),
    "bal": ("💰 Balance", "msg_bal", "photo_balance"),
    "wd": ("💸 Withdraw", "msg_wd", "photo_withdraw"),
    "ref": ("🎁 My Referral", "msg_ref", "photo_referral"),
    "new": ("🆕 I'm New", "msg_new", "photo_new"),
    "fjoin": ("📢 Force Join Message", "msg_fjoin", "photo_fjoin"),
    "maintenance": ("🔧 Maintenance Notice", "msg_maintenance", "photo_maintenance"),
}


async def reply_with_optional_photo(
    message,
    text: str,
    photo_key: str,
    reply_markup=None,
    parse_mode: Optional[str] = ParseMode.HTML,
) -> None:
    photo_id = await get_setting(photo_key, "")
    if photo_id:
        try:
            await message.reply_photo(
                photo=photo_id,
                caption=text[:1024],
                parse_mode=parse_mode,
                reply_markup=reply_markup,
            )
            return
        except Exception:
            pass
    await message.reply_text(text, parse_mode=parse_mode, reply_markup=reply_markup)


def classify_excel_color(cell) -> Optional[str]:
    fill = cell.fill
    if not fill or fill.fill_type in (None, "none"):
        return None
    fg = fill.fgColor
    if not fg:
        return None
    rgb = None
    if fg.type == "rgb" and fg.rgb:
        rgb = str(fg.rgb).upper()
    elif fg.type == "indexed" and fg.indexed is not None:
        if fg.indexed in (11, 17, 42, 50, 57):
            return "green"
        if fg.indexed in (10, 29, 45, 53):
            return "red"
    if not rgb or len(rgb) < 6:
        return None
    hex_str = rgb[-6:]
    if hex_str in ("000000", "FFFFFF"):
        return None
    try:
        r, g, b = int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16)
    except ValueError:
        return None
    if g > r + 25 and g > b + 20:
        return "green"
    if r > g + 30 and r > b + 30:
        return "red"
    return None


def _validate_token_part(field: str, val: str) -> bool:
    f = field.lower()
    v = val.strip()
    if not v:
        return False
    if f in ("uid", "username", "id"):
        return len(v) >= 3
    if f in ("pas", "pass", "password"):
        return len(v) >= 2
    if f in ("cookies", "cookie"):
        return is_valid_cookies_format(v)
    if f in ("2fa", "twofa"):
        return len(v.replace(" ", "")) >= 8
    if f in ("hotmail", "outlook", "fr_outlook", "fr", "recovery", "email", "mail"):
        return "@" in v and "." in v
    return len(v) >= 2


def parse_and_validate_fsub_excel(bio: io.BytesIO, required_format: str) -> Tuple[List[Tuple[str, str]], str]:
    try:
        wb = openpyxl.load_workbook(bio, data_only=True)
    except Exception:
        return [], "❌ ফাইলটি পড়া যায়নি! সঠিক <b>.xlsx</b> ফাইল দিন।"
    ws = wb.active
    fields = [x.strip().lower() for x in re.split(r"[\s|,]+", required_format.strip()) if x.strip()]
    if not fields:
        fields = ["uid"]

    raw_rows = []
    for r in ws.iter_rows(values_only=True):
        vals = [str(c).strip() if c is not None else "" for c in r]
        if any(vals):
            raw_rows.append(vals)

    if not raw_rows:
        return [], "❌ এক্সেল ফাইলটি খালি!"

    first_cell_low = raw_rows[0][0].lower()
    if first_cell_low in ("uid", "id", "username", "sl", "account", "email"):
        raw_rows = raw_rows[1:]
    if not raw_rows:
        return [], "❌ ফাইলে কোনো অ্যাকাউন্টের সারি পাওয়া যায়নি!"

    parsed: List[Tuple[str, str]] = []
    for row_idx, vals in enumerate(raw_rows):
        non_empty = [v for v in vals if v != ""]
        if len(non_empty) == 1 and ("|" in non_empty[0] or " " in non_empty[0]) and len(fields) > 1:
            sep = "|" if "|" in non_empty[0] else None
            parts = [x.strip() for x in (non_empty[0].split("|") if sep else non_empty[0].split(None, len(fields) - 1))]
        else:
            parts = vals[:len(fields)]
            while len(parts) < len(fields):
                parts.append("")

        for fi, fname in enumerate(fields):
            val = parts[fi] if fi < len(parts) else ""
            if fname in ("pas", "pass", "password"):
                if row_idx == 0 and not _validate_token_part(fname, val):
                    return [], f"❌ প্রথম সারিতে <b>Password</b> বাধ্যতামূলক! ফরম্যাট: <code>{required_format}</code>"
                continue
            if not _validate_token_part(fname, val):
                return [], f"❌ সারি {row_idx + 1}-এ <b>{fname}</b> অংশটি সঠিক নয়! ফরম্যাট: <code>{required_format}</code>"

        identifier = parts[0].strip()
        raw_line = " | ".join(parts)
        parsed.append((identifier, raw_line))

    return parsed, ""


# ==============================================================================
# BACKGROUND SCHEDULER (TASK EXPIRY, AUTO-CLOSE, AUTO PROOF, MEMORY CLEANUP)
# ==============================================================================
async def background_scheduler(application: Application) -> None:
    global _SUBS_CACHE
    await asyncio.sleep(10)
    last_tx_ts = time.time()
    while True:
        try:
            now_ts = time.time()
            now_bd = datetime.datetime.now(BD_TZ)
            hhmm = now_bd.strftime("%H:%M")

            # Prune expired LIVE_META entries to prevent unbounded memory growth
            expired_live_keys = [k for k, m in list(LIVE_META.items()) if now_ts > m.get("expires_at", now_ts + 600)]
            for k in expired_live_keys:
                if k not in LIVE_UPDATERS:
                    LIVE_META.pop(k, None)

            timeout_min = int(float(await get_setting("task_timeout_minutes", "15")))
            if timeout_min > 0:
                expired_uids = [
                    uid for uid, t in list(ACTIVE_TASKS.items())
                    if (now_ts - t.get("started_at", now_ts)) > (timeout_min * 60)
                ]
                for uid in expired_uids:
                    t = ACTIVE_TASKS.pop(uid, None)
                    if t:
                        await release_task_resources(t, uid)
                        for mid in t.get("msg_ids", []):
                            try:
                                await application.bot.delete_message(chat_id=uid, message_id=mid)
                            except Exception:
                                pass
                        try:
                            await application.bot.send_message(
                                chat_id=uid,
                                text=f"⏰ <b>সময় শেষ!</b> ({timeout_min} মিনিটের মধ্যে সাবমিট না করায় কাজটি অটো-ক্যান্সেল হয়েছে।)",
                                parse_mode=ParseMode.HTML,
                                reply_markup=await main_keyboard(uid),
                            )
                        except Exception:
                            pass

            bot_close_at = (await get_setting("bot_auto_close_at", "")).strip()
            if bot_close_at and bot_close_at == hhmm and (await get_setting("bot_active", "1")) == "1":
                await set_setting("bot_active", "0")
                await set_setting("bot_auto_close_at", "")
                for aid in await get_all_admin_ids():
                    try:
                        await application.bot.send_message(chat_id=aid, text=f"⏰ নির্ধারিত সময় ({hhmm}) হওয়ায় পুরো বট অটোমেটিক বন্ধ হয়েছে।")
                    except Exception:
                        pass

            subs_with_timer = await db.fetchall("SELECT * FROM subcategories WHERE is_active = 1 AND auto_close_at != ''")
            for s in subs_with_timer:
                if (s.get("auto_close_at") or "").strip() == hhmm:
                    await db.execute("UPDATE subcategories SET is_active = 0, auto_close_at = '' WHERE id = ?", (s["id"],))
                    _SUBS_CACHE.pop(s["category_id"], None)
                    for aid in await get_all_admin_ids():
                        try:
                            await application.bot.send_message(chat_id=aid, text=f"⏰ সময় ({hhmm}) শেষ হওয়ায় <b>{s['name']}</b> কাজটি অটোমেটিক বন্ধ হয়েছে।", parse_mode=ParseMode.HTML)
                        except Exception:
                            pass

            if (await get_setting("auto_tx_active", "0")) == "1":
                tx_ch = (await get_setting("auto_tx_channel", "")).strip()
                interval = int(float(await get_setting("auto_tx_interval", "300")))
                if tx_ch and (now_ts - last_tx_ts) >= max(60, interval):
                    last_tx_ts = now_ts
                    name = random.choice(TX_NAMES)
                    amt = f"{random.uniform(50.0, 1500.0):.2f}"
                    met = random.choice(TX_METHODS)
                    tx_id = f"TX{random.randint(10000000, 99999999)}"
                    now_time = now_bd.strftime("%I:%M:%S %p")
                    msg_txt = (
                        f"🏦 <b>পেমেন্ট সম্পন্ন হয়েছে (Payment Proof)</b>\n"
                        f"━━━━━━━━━━━━━━━━━━━━━━\n"
                        f"👤 <b>ইউজার:</b> <code>{name}</code>\n"
                        f"💳 <b>মাধ্যম:</b> <b>{met}</b>\n"
                        f"💰 <b>পরিমাণ:</b> <code>৳{amt}</code>\n"
                        f"🆔 <b>TrxID:</b> <code>{tx_id}</code>\n"
                        f"⏰ <b>সময়:</b> {now_time}"
                    )
                    try:
                        await application.bot.send_message(chat_id=tx_ch, text=msg_txt, parse_mode=ParseMode.HTML)
                    except Exception:
                        pass
        except Exception as e:
            logger.error(f"Background scheduler error: {e}")

        await asyncio.sleep(30)


# ==============================================================================
# START & ADMIN COMMANDS
# ==============================================================================
async def start_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_chat.type in ("group", "supergroup"):
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO bot_groups (chat_id, title, added_at) VALUES (?, ?, ?) ON CONFLICT (chat_id) DO UPDATE SET title = EXCLUDED.title"
            if db.use_pg
            else "INSERT OR REPLACE INTO bot_groups (chat_id, title, added_at) VALUES (?, ?, ?)",
            (update.effective_chat.id, update.effective_chat.title or "Group", now_str),
        )
        return

    context.user_data.clear()
    u = update.effective_user
    existing = await db.fetchone("SELECT user_id FROM users WHERE user_id = ?", (u.id,))
    usr = await ensure_user(update)

    if usr.get("is_banned") and not await is_admin(u.id):
        await update.message.reply_text(f"🚫 আপনি এই বট থেকে ব্যান হয়েছেন।\nকারণ: {usr.get('ban_reason') or 'Rule Violation'}")
        return

    if not existing and context.args:
        ref_arg = context.args[0].strip()
        if ref_arg.isdigit():
            ref_id = int(ref_arg)
            if ref_id != u.id:
                ref_user = await db.fetchone("SELECT user_id FROM users WHERE user_id = ?", (ref_id,))
                if ref_user:
                    await db.execute("UPDATE users SET referred_by = ? WHERE user_id = ?", (ref_id, u.id))
                    await db.execute("UPDATE users SET referral_count = referral_count + 1 WHERE user_id = ?", (ref_id,))
                    invalidate_user_cache(u.id)
                    invalidate_user_cache(ref_id)

    if await get_setting("bot_active", "1") != "1" and not await is_admin(u.id):
        m_txt = await get_setting("msg_maintenance", "🔧 বটের আপডেটের কাজ চলতেছে।")
        await reply_with_optional_photo(update.message, m_txt, "photo_maintenance")
        return

    if not await check_force_join(update, context):
        return

    log_activity_bg(u.id, "START", "/start")
    bot_name = context.bot.first_name or "Fast Account Bot"
    tpl = await get_setting("msg_welcome", "⭐ Welcome to {bot_name}!")
    welcome_text = tpl.replace("{bot_name}", f"<b>{bot_name}</b>")
    await reply_with_optional_photo(
        update.message,
        welcome_text,
        "photo_welcome",
        reply_markup=await main_keyboard(u.id),
    )


async def admin_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not await is_admin(update.effective_user.id):
        return
    context.user_data.clear()
    await update.message.reply_text(
        "⚙️ <b>Admin Control Panel</b>\nনিচ থেকে যেকোনো অপশন সিলেক্ট করুন:",
        parse_mode=ParseMode.HTML,
        reply_markup=await admin_panel_keyboard(),
    )


# ==============================================================================
# WORK & TASK FLOW (0-STEP REGISTER, 2FA LIVE, MAIL OTP LIVE, MAIL-ONLY, COOKIES)
# ==============================================================================
async def handle_work_menu(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    cats = await get_active_categories()
    if not cats:
        await update.message.reply_text("📋 এই মুহূর্তে কোনো কাজের ক্যাটাগরি চালু নেই।")
        return
    context.user_data["nav"] = "work_cats"
    w_msg = await get_setting("msg_work", "📝 Select work type:")
    await reply_with_optional_photo(update.message, w_msg, "photo_work", reply_markup=await work_categories_keyboard())


async def send_next_step_prompt(chat_id: int, context: ContextTypes.DEFAULT_TYPE, task: Dict[str, Any]) -> None:
    steps = task["steps"]
    idx = task["step_idx"]
    if not steps or idx >= len(steps):
        kb_rows = [[kb_btn("✅ Account Register", style="success")], [kb_btn("❌ Cancel", style=btn_style("cancel"))]]
        msg = await context.bot.send_message(
            chat_id=chat_id,
            text="📌 কাজ শেষ হলে নিচের <b>✅ Account Register</b> বাটনে চাপ দিয়ে অ্যাডমিন প্যানেলে জমা দিন:",
            parse_mode=ParseMode.HTML,
            reply_markup=ReplyKeyboardMarkup(kb_rows, resize_keyboard=True),
        )
        task["msg_ids"].append(msg.message_id)
        task["awaiting_register"] = True
        return

    step = steps[idx]
    kb_rows = [[kb_btn(f"🔑 {step['name']}", style=btn_style("work_step"))]]
    if step.get("validator") in ("hotmail_token", "hotmail_stock_otp"):
        kb_rows.append([kb_btn("📩 Get Hotmail Code", style="primary")])
    kb_rows.append([kb_btn("❌ Cancel", style=btn_style("cancel"))])

    msg = await context.bot.send_message(
        chat_id=chat_id,
        text=f"🔹 ধাপ {idx + 1}/{len(steps)}: নিচের <b>{step['name']}</b> বাটনে ট্যাপ করুন অথবা Cancel করুন।",
        parse_mode=ParseMode.HTML,
        reply_markup=ReplyKeyboardMarkup(kb_rows, resize_keyboard=True),
    )
    task["msg_ids"].append(msg.message_id)
    task["awaiting_button"] = True


async def finalize_user_work_submission(update: Update, context: ContextTypes.DEFAULT_TYPE, task: Dict[str, Any]) -> None:
    uid = update.effective_user.id
    chat_id = update.effective_chat.id
    ACTIVE_TASKS.pop(uid, None)
    for mid in task["msg_ids"]:
        try:
            await context.bot.delete_message(chat_id=chat_id, message_id=mid)
        except Exception:
            pass

    cat_id = task.get("cat_id")
    ret_kb = await work_subcategories_keyboard(cat_id) if cat_id else await main_keyboard(uid)
    await context.bot.send_message(chat_id=chat_id, text="⏳ আপনার কাজটি ভেরিফাই করে অ্যাডমিন প্যানেলে পাঠানো হচ্ছে...")

    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    sub_id = await db.execute_insert_returning_id(
        """
        INSERT INTO submissions (
            user_id, subcategory_id, subcategory_name, rate,
            gen_name, gen_username, gen_password, steps_data_json,
            token_fingerprint, status, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?)
        """,
        (
            uid,
            task["sub_id"],
            task["sub_name"],
            task["rate"],
            task["gen_name"],
            task["gen_username"],
            task["gen_password"],
            json.dumps(task["collected"], ensure_ascii=False),
            task.get("token_fingerprint", ""),
            now_str,
        ),
    )

    sub_meta = await db.fetchone("SELECT * FROM subcategories WHERE id = ?", (task["sub_id"],))
    if sub_meta and int(sub_meta.get("max_total_limit") or 0) > 0:
        cnt_row = await db.fetchone(
            "SELECT COUNT(*) AS c FROM submissions WHERE subcategory_id = ? AND status IN ('pending', 'received', 'approved')",
            (task["sub_id"],),
        )
        if cnt_row and cnt_row["c"] >= int(sub_meta["max_total_limit"]):
            await db.execute("UPDATE subcategories SET is_active = 0 WHERE id = ?", (task["sub_id"],))
            _SUBS_CACHE.pop(sub_meta["category_id"], None)
            for aid in await get_all_admin_ids():
                try:
                    await context.bot.send_message(
                        chat_id=aid,
                        text=f"🛑 <b>Work Limit Reached!</b>\n<b>{sub_meta['name']}</b> কাজের লিমিট ({sub_meta['max_total_limit']}টি) পূর্ণ হওয়ায় কাজটি বন্ধ হয়েছে।",
                        parse_mode=ParseMode.HTML,
                    )
                except Exception:
                    pass

    log_activity_bg(uid, "SUBMIT_TASK", f"#{sub_id} {task['sub_name']} (@{task['gen_username']})")
    sub_id_for_btn = task["sub_id"]
    context.user_data.pop("active_task", None)
    await context.bot.send_message(
        chat_id=chat_id,
        text="✅ Account Registered! আপনার কাজ অ্যাডমিন প্যানেলে পাঠানো হয়েছে।",
        reply_markup=ret_kb,
    )

    pending_cnt = (
        await db.fetchone("SELECT COUNT(*) AS cnt FROM submissions WHERE user_id = ? AND status = 'pending'", (uid,))
    )["cnt"]
    u = update.effective_user
    recv_kb = InlineKeyboardMarkup([
        [ikb_btn(f"📥 Receive ({pending_cnt}টি)", callback_data=f"adm:recv:{u.id}:{sub_id_for_btn}", style="success")]
    ])
    notif_text = (
        f"📥 <b>নতুন সাবমিশন!</b>\n"
        f"👤 ইউজার: {u.full_name} (<code>{u.id}</code>)\n"
        f"📂 কাজ: {task['sub_name']} (৳{task['rate']:.0f})\n"
        f"📦 মোট Pending: <b>{pending_cnt}টি</b>"
    )
    existing_notifs = await db.fetchall("SELECT * FROM work_admin_notifs WHERE user_id = ? AND sub_id = ?", (uid, sub_id_for_btn))
    if existing_notifs:
        for n in existing_notifs:
            try:
                await context.bot.edit_message_text(
                    chat_id=n["admin_id"],
                    message_id=n["message_id"],
                    text=notif_text,
                    parse_mode=ParseMode.HTML,
                    reply_markup=recv_kb,
                )
            except Exception:
                pass
    else:
        for adm_id in await get_all_admin_ids():
            try:
                sent_m = await context.bot.send_message(
                    chat_id=adm_id,
                    text=notif_text,
                    parse_mode=ParseMode.HTML,
                    reply_markup=recv_kb,
                )
                await db.execute(
                    "INSERT INTO work_admin_notifs (user_id, sub_id, admin_id, message_id) VALUES (?, ?, ?, ?)",
                    (uid, sub_id_for_btn, adm_id, sent_m.message_id),
                )
            except Exception:
                pass


async def handle_task_text(update: Update, context: ContextTypes.DEFAULT_TYPE, text: str) -> bool:
    task = context.user_data.get("active_task")
    if not task:
        return False

    uid = update.effective_user.id
    chat_id = update.effective_chat.id
    task["msg_ids"].append(update.message.message_id)

    if text in ("❌ Cancel", "Cancel"):
        ACTIVE_TASKS.pop(uid, None)
        await release_task_resources(task, uid)
        log_activity_bg(uid, "CANCEL_TASK", f"Cancelled @{task['gen_username']}")
        for mid in task["msg_ids"]:
            try:
                await context.bot.delete_message(chat_id=chat_id, message_id=mid)
            except Exception:
                pass
        context.user_data.pop("active_task", None)
        context.user_data.pop("nav", None)
        await update.message.reply_text(
            f"🗑️ Cancelled. Username <code>{task['gen_username']}</code> returned to pool.",
            parse_mode=ParseMode.HTML,
            reply_markup=await main_keyboard(uid),
        )
        return True

    if task.get("awaiting_register") and text == "✅ Account Register":
        await finalize_user_work_submission(update, context, task)
        return True

    if text == "📩 Get Hotmail Code":
        hm_token = task.get("hotmail_token_val") or task.get("collected", {}).get("Hotmail OTP") or task.get("collected", {}).get("Hotmail Set")
        if not hm_token:
            m = await update.message.reply_text("⚠️ প্রথমে মেইল ফুল টোকেন সাবমিট করুন অথবা স্টক থেকে মেইল নিন।")
            task["msg_ids"].append(m.message_id)
            return True
        wait_m = await update.message.reply_text("⏳ ইনবক্স চেক করা হচ্ছে...")
        res = await fetch_hotmail_otp_details(hm_token, retries=2)
        key = await start_live_updater(context.bot, "mail", hm_token, chat_id, wait_m.message_id)
        await wait_m.edit_text(
            build_live_mail_text(res, live_on=True),
            parse_mode=ParseMode.HTML,
            reply_markup=build_live_mail_kb(key, res.get("code"), live_on=True),
        )
        task["msg_ids"].append(wait_m.message_id)
        return True

    steps = task["steps"]
    idx = task["step_idx"]
    current_step = steps[idx]
    btn_label = f"🔑 {current_step['name']}"

    if task.get("awaiting_button"):
        if text in (btn_label, current_step["name"]):
            task["awaiting_button"] = False
            if current_step.get("validator") == "hotmail_stock_otp" and not task.get("hotmail_token_val"):
                req_mtype = current_step.get("mail_type") or None
                hm_row = await acquire_hotmail_from_stock(uid, context.bot, mail_type=req_mtype)
                if hm_row:
                    task["hotmail_stock_id"] = hm_row["id"]
                    task["hotmail_token_val"] = hm_row["raw_token"]
                    pmsg = await update.message.reply_text(
                        f"📧 <b>আপনার জন্য Mail:</b> <code>{hm_row['email']}</code>\n\n"
                        f"অ্যাকাউন্টে ইমেইলটি বসিয়ে কোড পাঠান, তারপর নিচের <b>📩 Get Hotmail Code</b> বাটনে চাপ দিন অথবা হয়ে গেলে <code>done</code> লিখুন:",
                        parse_mode=ParseMode.HTML,
                    )
                    task["msg_ids"].append(pmsg.message_id)
                    return True
            pmsg = await update.message.reply_text(current_step["prompt"], parse_mode=ParseMode.HTML)
            task["msg_ids"].append(pmsg.message_id)
            return True
        wmsg = await update.message.reply_text("⚠️ নিচের বাটনে ট্যাপ করে বর্তমান ধাপটি শেষ করুন অথবা ❌ Cancel করুন।")
        task["msg_ids"].append(wmsg.message_id)
        return True

    val_type = current_step.get("validator", "text")
    req_mtype = current_step.get("mail_type", "any")
    ok, err_msg, fingerprint = await validate_step_input(val_type, text, required_mail_type=req_mtype)
    if not ok:
        emsg = await update.message.reply_text(err_msg, parse_mode=ParseMode.HTML)
        task["msg_ids"].append(emsg.message_id)
        return True

    if val_type in ("2fa", "2fa_generate"):
        otp, rem, _ = await fetch_2fa_code(text)
        if otp:
            cmsg = await update.message.reply_text("⏳ 2FA লোড হচ্ছে...")
            key = await start_live_updater(context.bot, "2fa", text.strip(), chat_id, cmsg.message_id)
            await cmsg.edit_text(
                build_live_2fa_text(text.strip(), otp, rem, live_on=True),
                parse_mode=ParseMode.HTML,
                reply_markup=build_live_2fa_kb(key, otp, live_on=True),
            )
            task["msg_ids"].append(cmsg.message_id)

    if val_type == "hotmail_token":
        task["hotmail_token_val"] = text.strip()
        task["token_fingerprint"] = fingerprint
        omsg = await update.message.reply_text("⏳ মেইল ইনবক্স চেক করা হচ্ছে...")
        res = await fetch_hotmail_otp_details(text.strip(), retries=1)
        key = await start_live_updater(context.bot, "mail", text.strip(), chat_id, omsg.message_id)
        await omsg.edit_text(
            build_live_mail_text(res, live_on=True),
            parse_mode=ParseMode.HTML,
            reply_markup=build_live_mail_kb(key, res.get("code"), live_on=True),
        )
        task["msg_ids"].append(omsg.message_id)

    if val_type == "cookies" and fingerprint:
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO used_cookies (cookie_hash, user_id, created_at) VALUES (?, ?, ?) ON CONFLICT DO NOTHING"
            if db.use_pg
            else "INSERT OR IGNORE INTO used_cookies (cookie_hash, user_id, created_at) VALUES (?, ?, ?)",
            (fingerprint, uid, now_str),
        )

    task["collected"][current_step["name"]] = text.strip()
    task["step_idx"] += 1

    if task["step_idx"] < len(steps):
        await send_next_step_prompt(chat_id, context, task)
        return True

    await finalize_user_work_submission(update, context, task)
    return True


# ==============================================================================
# USER MENU HANDLERS (BALANCE + HISTORY INSIDE BALANCE, REFERRAL, WITHDRAW)
# ==============================================================================
async def handle_balance(update: Update) -> None:
    uid = update.effective_user.id
    invalidate_user_cache(uid)
    u = await ensure_user(update)
    u_rate = float(await get_setting("usdt_rate", "124"))
    usdt_bal = (u["balance"] / u_rate) if u_rate > 0 else 0.0
    in_review = (
        await db.fetchone("SELECT COUNT(*) AS cnt FROM submissions WHERE user_id = ? AND status IN ('pending', 'received')", (uid,))
    )["cnt"]
    btpl = await get_setting(
        "msg_bal",
        "💰 <b>Your Balance</b>\n\n💵 <b>Total Balance:</b> ৳{balance} (${usdt_bal} USDT)\n⏳ <b>Pending Withdraw:</b> ৳{pending}\n📈 <b>Total Income:</b> ৳{income}\n✅ <b>Completed Jobs:</b> {completed}\n🔍 <b>In Review Jobs:</b> {in_review}",
    )
    text = (
        btpl.replace("{balance}", f"{u['balance']:.2f}")
        .replace("{usdt_bal}", f"{usdt_bal:.2f}")
        .replace("{pending}", f"{u['pending_withdraw']:.2f}")
        .replace("{income}", f"{u['total_income']:.2f}")
        .replace("{completed}", str(u["completed_jobs"]))
        .replace("{in_review}", str(in_review))
    )
    hist_kb = InlineKeyboardMarkup([
        [ikb_btn("⏳ চলমান সাবমিশন (Live)", callback_data="uhist:live", style="primary")],
        [ikb_btn("📜 অতীতের সব সাবমিশন", callback_data="uhist:all", style="primary")],
        [ikb_btn("💸 উইথড্র হিস্ট্রি", callback_data="uhist:wd", style="primary")],
    ])
    await reply_with_optional_photo(update.message, text, "photo_balance", reply_markup=hist_kb)


async def handle_referral(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    uid = update.effective_user.id
    invalidate_user_cache(uid)
    u = await ensure_user(update)
    link = f"https://t.me/{context.bot.username}?start={uid}"
    rtpl = await get_setting("msg_ref", "🎁 <b>Refer & Earn</b>\n\n👥 <b>Total Refer:</b> {ref_count}\n💵 <b>Total Refer Income:</b> ৳{ref_earn}\n\n🔗 <b>Your referral link:</b>\n<code>{link}</code>")
    text = (
        rtpl.replace("{ref_count}", str(u["referral_count"]))
        .replace("{ref_earn}", f"{u['referral_earnings']:.2f}")
        .replace("{link}", link)
    )
    kb = InlineKeyboardMarkup([
        [ikb_btn("📤 Forward This Message", switch_inline_query=f"Join & earn easily! {link}", style=btn_style("inline_ref_fwd"))],
        [
            ikb_btn("🏆 Team Leaderboard", callback_data="ref:leaderboard", style=btn_style("inline_ref_lb")),
            ikb_btn("⚠️ Rules", callback_data="ref:rules", style=btn_style("inline_ref_rules")),
        ],
    ])
    await reply_with_optional_photo(update.message, text, "photo_referral", reply_markup=kb)


async def handle_withdraw_start(update: Update) -> None:
    uid = update.effective_user.id
    invalidate_user_cache(uid)
    u = await ensure_user(update)
    min_w = float(await get_setting("min_withdraw", "50"))
    fee = float(await get_setting("withdraw_fee", "5"))
    u_rate = float(await get_setting("usdt_rate", "124"))
    if u["balance"] < min_w:
        await update.message.reply_text(
            f"❌ আপনার ব্যালেন্সে পর্যাপ্ত টাকা নেই।\nসর্বনিম্ন উইথড্র: <b>৳{min_w:.0f}</b> (বর্তমান ব্যালেন্স: ৳{u['balance']:.2f})",
            parse_mode=ParseMode.HTML,
        )
        return
    wm_st = btn_style("inline_wd_method")
    kb = InlineKeyboardMarkup([
        [
            ikb_btn("bKash", callback_data="wd:method:bKash", style=wm_st),
            ikb_btn("Nagad", callback_data="wd:method:Nagad", style=wm_st),
            ikb_btn("Binance", callback_data="wd:method:Binance", style=wm_st),
        ],
        [ikb_btn("❌ Cancel", callback_data="wd:cancel", style=btn_style("cancel"))],
    ])
    wtpl = await get_setting("msg_wd", "💸 <b>উইথড্র মেথড বেছে নিন (সর্বনিম্ন ৳{min_w})</b>")
    w_text = wtpl.replace("{min_w}", f"{min_w:.0f}").replace("{fee}", f"{fee:.0f}").replace("{usdt_rate}", f"{u_rate:.0f}")
    await reply_with_optional_photo(update.message, w_text, "photo_withdraw", reply_markup=kb)


async def handle_file_submit_menu(update: Update) -> None:
    cats = await db.fetchall("SELECT * FROM file_submit_categories WHERE is_active = 1 ORDER BY id ASC")
    if not cats:
        await update.message.reply_text("👤 এই মুহূর্তে কোনো File Submit ক্যাটাগরি চালু নেই।")
        return
    rows = [[kb_btn(f"📁 {c['name']} Submit ▸", style=btn_style("fsub_cat"))] for c in cats]
    rows.append([kb_btn("❌ Cancel", style=btn_style("cancel"))])
    fsub_msg = await get_setting("msg_fsub", "📁 আপনি কোন ক্যাটাগরির ফাইল সাবমিট করতে চান তা নির্বাচন করুন:")
    await reply_with_optional_photo(update.message, fsub_msg, "photo_fsub", reply_markup=ReplyKeyboardMarkup(rows, resize_keyboard=True))


async def handle_guide_menu(update: Update) -> None:
    guides = await db.fetchall("SELECT * FROM guide_categories WHERE is_active = 1 ORDER BY id ASC")
    if not guides:
        await update.message.reply_text("ℹ️ এই মুহূর্তে কোনো গাইডলাইন যুক্ত নেই।")
        return
    kb = [[ikb_btn(f"🎬 {g['name']}", callback_data=f"guide:view:{g['id']}", style=btn_style("inline_guide"))] for g in guides]
    new_msg = await get_setting("msg_new", "🆕 আপনি কোন কাজের নিয়ম ও ভিডিও দেখতে চান?")
    await reply_with_optional_photo(update.message, new_msg, "photo_new", reply_markup=InlineKeyboardMarkup(kb))


# ==============================================================================
# CALLBACK ROUTER
# ==============================================================================
async def callback_router(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    data = query.data
    uid = query.from_user.id

    if data.startswith("copy_fb:"):
        val = data.split(":", 1)[1]
        await query.answer(f"কপি করার জন্য: {val}", show_alert=True)
        return

    await query.answer()

    if data == "fjoin:check":
        _FJOIN_OK_CACHE.pop(uid, None)
        if await check_force_join(update, context):
            await query.edit_message_text("✅ ধন্যবাদ! চ্যানেল জয়েন ভেরিফাই হয়েছে। এখন /start দিন।")
        return

    if data.startswith("live_off:"):
        key = data.split(":", 1)[1]
        meta = LIVE_META.get(key)
        if meta:
            meta["on"] = False
            if meta["kind"] == "mail":
                res = await fetch_hotmail_otp_details(meta["val"], retries=1)
                txt = build_live_mail_text(res, live_on=False)
                kb = build_live_mail_kb(key, res.get("code"), live_on=False)
            else:
                otp, rem, _ = await fetch_2fa_code(meta["val"])
                txt = build_live_2fa_text(meta["val"], otp or "000000", rem, live_on=False)
                kb = build_live_2fa_kb(key, otp or "000000", live_on=False)
            try:
                await query.edit_message_text(txt, parse_mode=ParseMode.HTML, reply_markup=kb)
            except Exception:
                pass
        return

    if data.startswith("live_ref:"):
        key = data.split(":", 1)[1]
        meta = LIVE_META.get(key)
        if meta:
            is_on = bool(meta.get("on"))
            if meta["kind"] == "mail":
                res = await fetch_hotmail_otp_details(meta["val"], retries=1)
                txt = build_live_mail_text(res, live_on=is_on)
                kb = build_live_mail_kb(key, res.get("code"), live_on=is_on)
            else:
                otp, rem, _ = await fetch_2fa_code(meta["val"])
                txt = build_live_2fa_text(meta["val"], otp or "000000", rem, live_on=is_on)
                kb = build_live_2fa_kb(key, otp or "000000", live_on=is_on)
            try:
                await query.edit_message_text(txt, parse_mode=ParseMode.HTML, reply_markup=kb)
            except Exception:
                pass
        else:
            await query.answer("⏱ সেশন মেয়াদ শেষ হয়েছে। নতুন করে কোড নিন।", show_alert=True)
        return

    # User History inside Balance
    if data.startswith("uhist:"):
        htype = data.split(":")[1]
        back_kb = InlineKeyboardMarkup([[ikb_btn("⬅️ Balance-এ ফিরুন", callback_data="uhist:back", style="primary")]])
        if htype == "back":
            u = await ensure_user(update)
            u_rate = float(await get_setting("usdt_rate", "124"))
            usdt_bal = (u["balance"] / u_rate) if u_rate > 0 else 0.0
            in_review = (await db.fetchone("SELECT COUNT(*) AS cnt FROM submissions WHERE user_id = ? AND status IN ('pending', 'received')", (uid,)))["cnt"]
            btpl = await get_setting("msg_bal", "💰 <b>Balance:</b> ৳{balance}")
            text = (
                btpl.replace("{balance}", f"{u['balance']:.2f}")
                .replace("{usdt_bal}", f"{usdt_bal:.2f}")
                .replace("{pending}", f"{u['pending_withdraw']:.2f}")
                .replace("{income}", f"{u['total_income']:.2f}")
                .replace("{completed}", str(u["completed_jobs"]))
                .replace("{in_review}", str(in_review))
            )
            hist_kb = InlineKeyboardMarkup([
                [ikb_btn("⏳ চলমান সাবমিশন (Live)", callback_data="uhist:live", style="primary")],
                [ikb_btn("📜 অতীতের সব সাবমিশন", callback_data="uhist:all", style="primary")],
                [ikb_btn("💸 উইথড্র হিস্ট্রি", callback_data="uhist:wd", style="primary")],
            ])
            await query.edit_message_text(text, parse_mode=ParseMode.HTML, reply_markup=hist_kb)
            return
        elif htype == "live":
            subs = await db.fetchall("SELECT * FROM submissions WHERE user_id = ? AND status IN ('pending', 'received') ORDER BY id DESC LIMIT 15", (uid,))
            fsubs = await db.fetchall("SELECT * FROM file_submissions WHERE user_id = ? AND status IN ('pending', 'received') ORDER BY id DESC LIMIT 10", (uid,))
            if not subs and not fsubs:
                await query.edit_message_text("⏳ বর্তমানে আপনার কোনো চলমান কাজ বা ফাইল রিভিউতে নেই।", reply_markup=back_kb)
                return
            lines = ["⏳ <b>চলমান সাবমিশন (Live):</b>\n"]
            for s in subs:
                st = "🟡 পেন্ডিং" if s["status"] == "pending" else "🟠 রিসিভড (রিভিউতে)"
                lines.append(f"• Work #{s['id']} ({s['subcategory_name']}) — {st}")
            for fs in fsubs:
                st = "🟡 পেন্ডিং" if fs["status"] == "pending" else "🟠 রিসিভড"
                lines.append(f"• File #{fs['id']} ({fs['category_name']} - {fs['total_rows']}টি) — {st}")
            await query.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=back_kb)
            return
        elif htype == "all":
            subs = await db.fetchall("SELECT * FROM submissions WHERE user_id = ? ORDER BY id DESC LIMIT 15", (uid,))
            if not subs:
                await query.edit_message_text("📜 কোনো অতীত সাবমিশন পাওয়া যায়নি।", reply_markup=back_kb)
                return
            lines = ["📜 <b>সর্বশেষ ১৫টি সাবমিশন:</b>\n"]
            for s in subs:
                st_map = {"pending": "🟡 পেন্ডিং", "received": "🟠 রিভিউতে", "approved": "🟢 অ্যাপ্রুভ", "rejected": "🔴 রিজেক্ট"}
                lines.append(f"• #{s['id']} | {s['subcategory_name']} | <code>{s['gen_username']}</code> | {st_map.get(s['status'], s['status'])}")
            await query.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=back_kb)
            return
        elif htype == "wd":
            wds = await db.fetchall("SELECT * FROM withdrawals WHERE user_id = ? ORDER BY id DESC LIMIT 15", (uid,))
            if not wds:
                await query.edit_message_text("💸 কোনো উইথড্র হিস্ট্রি পাওয়া যায়নি।", reply_markup=back_kb)
                return
            lines = ["💸 <b>উইথড্র হিস্ট্রি:</b>\n"]
            for w in wds:
                st_map = {"pending": "🟡 পেন্ডিং", "paid": "🟢 পেইড", "rejected": "🔴 রিজেক্ট"}
                lines.append(f"• #{w['id']} | {w['method']} (`{w['account_number']}`) | ৳{w['net_amount']:.0f} | {st_map.get(w['status'], w['status'])}")
            await query.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=back_kb)
            return

    if await get_setting("bot_active", "1") != "1" and not await is_admin(uid):
        await query.message.reply_text("🔧 বটের আপডেটের কাজ চলতেছে।")
        return

    if data == "ref:rules":
        bonus = float(await get_setting("referral_bonus", "3"))
        rtpl = await get_setting("msg_ref_rules", "⚠️ <b>Referral Rules</b>\n\n• প্রতি কাজের জন্য আপনি ৳{bonus} বোনাস পাবেন!")
        await reply_with_optional_photo(query.message, rtpl.replace("{bonus}", f"{bonus:.0f}"), "photo_ref_rules")
        return

    if data == "ref:leaderboard":
        top = await db.fetchall("SELECT full_name, referral_count, referral_earnings FROM users WHERE referral_count > 0 ORDER BY referral_count DESC LIMIT 10")
        if not top:
            await query.message.reply_text("🏆 এখনো কোনো রেফারেল লিডারবোর্ড তৈরি হয়নি।")
            return
        lines = ["🏆 <b>Team Leaderboard</b>\n"] + [
            f"{i+1}. {r['full_name']} — {r['referral_count']} refers (৳{r['referral_earnings']:.0f})"
            for i, r in enumerate(top)
        ]
        await query.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)
        return

    if data.startswith("guide:view:"):
        gid = int(data.split(":")[2])
        g = await db.fetchone("SELECT * FROM guide_categories WHERE id = ?", (gid,))
        if not g:
            return
        if g.get("video_file_id"):
            await query.message.reply_video(video=g["video_file_id"], caption=g.get("guide_text") or g["name"])
        else:
            await query.message.reply_text(g.get("guide_text") or "গাইডলাইন পাওয়া যায়নি।")
        return

    if data == "wd:cancel":
        context.user_data.pop("wd_data", None)
        context.user_data.pop("state", None)
        await query.edit_message_text("❌ উইথড্র বাতিল করা হয়েছে।")
        return

    if data.startswith("wd:method:"):
        method = data.split(":")[2]
        context.user_data["wd_data"] = {"method": method}
        context.user_data["state"] = "wd_account"
        prompt = "আপনার Binance Pay ID / UID দিন:" if method == "Binance" else f"আপনার {method} নম্বরটি দিন:"
        await query.edit_message_text(f"💳 মেথড: <b>{method}</b>\n{prompt}", parse_mode=ParseMode.HTML)
        return

    if data.startswith("wd_adm:"):
        if not await is_admin(uid):
            return
        _, action, wd_id_str = data.split(":")
        wd_id = int(wd_id_str)
        wd = await db.fetchone("SELECT * FROM withdrawals WHERE id = ?", (wd_id,))
        if not wd or wd["status"] != "pending":
            await query.edit_message_text("ℹ️ এই উইথড্র রিকোয়েস্ট আগেই প্রসেস করা হয়েছে।")
            return
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        if action == "paid":
            await db.execute("UPDATE withdrawals SET status = 'paid', processed_at = ? WHERE id = ?", (now_str, wd_id))
            await db.execute("UPDATE users SET pending_withdraw = MAX(0, pending_withdraw - ?) WHERE user_id = ?", (wd["requested_amount"], wd["user_id"]))
            invalidate_user_cache(wd["user_id"])
            await query.edit_message_text(
                f"✅ <b>Paid!</b> \n👤 UID: <code>{wd['user_id']}</code> | {wd['method']}: <code>{wd['account_number']}</code>\n💵 পাঠানো হয়েছে: ৳{wd['net_amount']:.2f}",
                parse_mode=ParseMode.HTML,
            )
            try:
                await context.bot.send_message(
                    chat_id=wd["user_id"],
                    text=f"✅ আপনার ৳{wd['net_amount']:.2f} ({wd['method']} - {wd['account_number']}) উইথড্র পেমেন্ট সম্পন্ন হয়েছে!",
                )
            except Exception:
                pass
        elif action == "reject":
            await db.execute("UPDATE withdrawals SET status = 'rejected', processed_at = ? WHERE id = ?", (now_str, wd_id))
            await db.execute(
                "UPDATE users SET balance = balance + ?, pending_withdraw = MAX(0, pending_withdraw - ?) WHERE user_id = ?",
                (wd["requested_amount"], wd["requested_amount"], wd["user_id"]),
            )
            invalidate_user_cache(wd["user_id"])
            await query.edit_message_text("❌ <b>Rejected & Refunded</b>", parse_mode=ParseMode.HTML)
            try:
                await context.bot.send_message(
                    chat_id=wd["user_id"],
                    text=f"❌ আপনার ৳{wd['requested_amount']:.2f} উইথড্র রিকোয়েস্ট রিজেক্ট করা হয়েছে এবং ব্যালেন্সে ফেরত দেওয়া হয়েছে।",
                )
            except Exception:
                pass
        return

    if data.startswith("adm:"):
        if not await is_admin(uid):
            return
        await handle_admin_callback(query, context, data)


# ==============================================================================
# ADMIN CALLBACK HANDLER & GENERATOR HELPERS
# ==============================================================================
async def build_gen_tools_view() -> Tuple[str, InlineKeyboardMarkup]:
    n_tot = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock"))["c"]
    n_used = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock WHERE status = 'used'"))["c"]
    u_tot = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock"))["c"]
    u_used = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock WHERE status = 'used'"))["c"]
    h_rem = (await db.fetchone("SELECT COUNT(*) AS c FROM hotmail_stock WHERE status = 'available'"))["c"]

    kb = [
        [ikb_btn("👤 Name Generator (FB / IG)", callback_data="adm:gen_name_pick", style="success")],
        [ikb_btn("🆔 Username Generator (Continuous)", callback_data="adm:gen_uname_pick", style="success")],
        [ikb_btn("🔐 2FA Code Generator (Continuous)", callback_data="adm:adm_2fa_ask", style="primary")],
        [ikb_btn("📩 Mail OTP Reader (Continuous)", callback_data="adm:adm_hm_otp_ask", style="primary")],
        [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
    ]
    txt = (
        "🔐 <b>Admin 2FA & Name Generator</b>\n\n"
        f"👤 <b>Name Stock:</b> মোট {n_tot} | ইউজড {n_used} | বাকি <b>{n_tot - n_used}</b>\n"
        f"🆔 <b>Username Stock:</b> মোট {u_tot} | ইউজড {u_used} | বাকি <b>{u_tot - u_used}</b>\n"
        f"📧 <b>Mail Stock বাকি:</b> <b>{h_rem}টি</b>\n\n"
        "💡 যেকোনো অপশনে একবার ঢুকলে <b>❌ Cancel</b> না করা পর্যন্ত একের পর এক কোড বা নাম নিতে পারবেন।"
    )
    return txt, InlineKeyboardMarkup(kb)


def build_fb_name_menu_kb(src_mode: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [ikb_btn("👤 Name (First + Last আলাদা)", callback_data=f"adm:gen_cont:fb_name:{src_mode}", style="success")],
        [ikb_btn("⬅️ Back", callback_data=f"adm:gen_name_plat:{src_mode}", style="primary")],
    ])


def build_ig_name_menu_kb(src_mode: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [ikb_btn("👤 Only Name", callback_data=f"adm:gen_cont:ig_name:{src_mode}", style="success")],
        [ikb_btn("🆔 Name + Username", callback_data=f"adm:gen_cont:ig_both:{src_mode}", style="success")],
        [ikb_btn("⬅️ Back", callback_data=f"adm:gen_name_plat:{src_mode}", style="primary")],
    ])


def build_uname_pick_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [ikb_btn("📦 স্টকের (Uploaded Stock) নেব", callback_data="adm:gen_cont:uname:stock", style="success")],
        [ikb_btn("🤖 বটের অটো-জেনারেটেড নেব", callback_data="adm:gen_cont:uname:auto", style="primary")],
        [ikb_btn("⬅️ Back", callback_data="adm:gen_tools", style="primary")],
    ])


async def send_admin_gen_item_message(target_msg, uid: int, kind: str, src_mode: str, include_kb: bool = False) -> None:
    res = await _pop_admin_gen_item_v2(uid, kind, src_mode)
    reply_kb = ReplyKeyboardMarkup(
        [[kb_btn("➡️ Next", style="success"), kb_btn("❌ Cancel", style="danger")]],
        resize_keyboard=True,
    ) if include_kb else None

    if not res["ok"]:
        await target_msg.reply_text(
            f"⚠️ {res['error']}\n\nআগের পেজে ফিরে যেতে <b>❌ Cancel</b> চাপুন।",
            parse_mode=ParseMode.HTML,
            reply_markup=reply_kb,
        )
        return

    if kind == "fb_name":
        first_n = res["first_name"]
        last_n = res["last_name"]
        text = (
            f"📘 <b>Facebook Name</b> ({res['meta']})\n\n"
            f"🔹 <b>First Name:</b> <code>{first_n}</code>\n"
            f"🔹 <b>Last Name:</b> <code>{last_n or first_n}</code>"
        )
        inline_rows = [[
            ikb_btn("📋 Copy First", copy_text=first_n, style="primary"),
            ikb_btn("📋 Copy Last", copy_text=last_n or first_n, style="primary"),
        ]]
        await target_msg.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=reply_kb)
        await target_msg.reply_text("👆 এক ক্লিকে আলাদাভাবে কপি করতে নিচের বাটন ব্যবহার করুন:", reply_markup=InlineKeyboardMarkup(inline_rows))
    elif kind == "ig_name":
        full_n = res["full_name"]
        text = f"📸 <b>Instagram Name</b> ({res['meta']})\n\n👤 <b>Name:</b> <code>{full_n}</code>"
        await target_msg.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=reply_kb)
    elif kind == "ig_both":
        full_n = res["full_name"]
        uname = res["username"]
        text = (
            f"📸 <b>Instagram Name + Username</b> ({res['meta']})\n\n"
            f"👤 <b>Name:</b> <code>{full_n}</code>\n"
            f"🆔 <b>Username:</b> <code>{uname}</code>"
        )
        await target_msg.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=reply_kb)
    else:
        uname = res["username"]
        text = f"🆔 <b>Username</b> ({res['meta']})\n\n<code>{uname}</code>"
        await target_msg.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=reply_kb)


async def _pop_admin_gen_item_v2(uid: int, kind: str, src_mode: str) -> Dict[str, Any]:
    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    full_name = ""
    uname = ""
    meta_parts = []

    need_name = kind in ("fb_name", "ig_name", "ig_both")
    need_uname = kind in ("uname", "ig_both")

    if need_name:
        if src_mode == "stock":
            row = await db.fetchone("SELECT * FROM name_stock WHERE status = 'available' ORDER BY id ASC LIMIT 1")
            if not row:
                return {"ok": False, "error": "Name Stock খালি! নতুন Name আপলোড করুন অথবা Auto মোড ব্যবহার করুন।"}
            await db.execute("UPDATE name_stock SET status = 'used', used_by = ?, used_at = ? WHERE id = ?", (uid, now_str, row["id"]))
            tot = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock"))["c"]
            used = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock WHERE status = 'used'"))["c"]
            full_name = row["full_name"].strip()
            meta_parts.append(f"Name Stock: {used}/{tot} | বাকি {tot - used}")
        else:
            full_name = f"{random.choice(FIRST_NAMES)} {random.choice(LAST_NAMES)}"
            meta_parts.append("Auto Generated")

    if need_uname:
        if src_mode == "stock":
            row = await db.fetchone("SELECT * FROM username_stock WHERE status = 'available' ORDER BY id ASC LIMIT 1")
            if not row:
                return {"ok": False, "error": "Username Stock খালি! নতুন Username আপলোড করুন অথবা Auto মোড ব্যবহার করুন।"}
            await db.execute("UPDATE username_stock SET status = 'used', used_by = ?, used_at = ? WHERE id = ?", (uid, now_str, row["id"]))
            tot = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock"))["c"]
            used = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock WHERE status = 'used'"))["c"]
            uname = row["username"].strip()
            meta_parts.append(f"User Stock: {used}/{tot} | বাকি {tot - used}")
        else:
            uname = f"{random.choice(FIRST_NAMES).lower()}{random.choice(LAST_NAMES).lower()}{random.randint(100, 9999)}"
            if "Auto Generated" not in meta_parts:
                meta_parts.append("Auto Generated")

    parts = full_name.split() if full_name else []
    first_name = parts[0] if parts else ""
    last_name = " ".join(parts[1:]) if len(parts) > 1 else ""

    return {
        "ok": True,
        "full_name": full_name,
        "first_name": first_name,
        "last_name": last_name,
        "username": uname,
        "meta": " • ".join(meta_parts),
    }


async def handle_admin_callback(query, context: ContextTypes.DEFAULT_TYPE, data: str) -> None:
    global _CATS_CACHE, _ADMINS_CACHE
    uid = query.from_user.id
    parts = data.split(":")
    action = parts[1]

    if action == "close":
        context.user_data.pop("state", None)
        try:
            await query.message.delete()
        except Exception:
            await query.edit_message_text("✅ Admin Panel closed.")
        return

    if action == "home":
        context.user_data.pop("state", None)
        await query.edit_message_text(
            "⚙️ <b>Admin Control Panel</b>\nনিচ থেকে যেকোনো অপশন সিলেক্ট করুন:",
            parse_mode=ParseMode.HTML,
            reply_markup=await admin_panel_keyboard(),
        )
        return

    if action == "toggle_bot":
        cur = await get_setting("bot_active", "1")
        await set_setting("bot_active", "0" if cur == "1" else "1")
        await query.edit_message_reply_markup(reply_markup=await admin_panel_keyboard())
        return

    # --------------------------------------------------------------------------
    # CONTINUOUS ADMIN 2FA, NAME GENERATOR (FB/IG) & HOTMAIL OTP TOOL
    # --------------------------------------------------------------------------
    if action == "gen_tools":
        txt, kb = await build_gen_tools_view()
        await query.edit_message_text(txt, parse_mode=ParseMode.HTML, reply_markup=kb)
        return

    if action == "gen_name_pick":
        kb = [
            [ikb_btn("📦 স্টকের (Uploaded Stock) নেব", callback_data="adm:gen_name_plat:stock", style="success")],
            [ikb_btn("🤖 বটের অটো-জেনারেটেড নেব", callback_data="adm:gen_name_plat:auto", style="primary")],
            [ikb_btn("⬅️ Back", callback_data="adm:gen_tools", style="primary")],
        ]
        await query.edit_message_text("👤 <b>Name Generator</b>\nকোন সোর্স থেকে নাম নিতে চান?", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "gen_name_plat":
        src_mode = parts[2]
        src_lbl = "📦 Stock" if src_mode == "stock" else "🤖 Auto"
        kb = [
            [ikb_btn("📘 Facebook", callback_data=f"adm:gen_fb_menu:{src_mode}", style="primary")],
            [ikb_btn("📸 Instagram", callback_data=f"adm:gen_ig_menu:{src_mode}", style="success")],
            [ikb_btn("⬅️ Back", callback_data="adm:gen_name_pick", style="primary")],
        ]
        await query.edit_message_text(f"👤 <b>Name Generator ({src_lbl})</b>\nকোন প্ল্যাটফর্মের জন্য নাম নেবেন?", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "gen_fb_menu":
        src_mode = parts[2]
        await query.edit_message_text(
            "📘 <b>Facebook Name Generator</b>\nনিচের বাটনে ক্লিক করলে নামটি <b>First Name</b> এবং <b>Last Name</b> দুটি ভাগে আসবে:",
            parse_mode=ParseMode.HTML,
            reply_markup=build_fb_name_menu_kb(src_mode),
        )
        return

    if action == "gen_ig_menu":
        src_mode = parts[2]
        await query.edit_message_text(
            "📸 <b>Instagram Name Generator</b>\nশুধু নাম নাকি নাম + ইউজারনেম নিতে চান?",
            parse_mode=ParseMode.HTML,
            reply_markup=build_ig_name_menu_kb(src_mode),
        )
        return

    if action == "gen_uname_pick":
        await query.edit_message_text("🆔 <b>Username Generator</b>\nকোন সোর্স থেকে ইউজারনেম নিতে চান?", parse_mode=ParseMode.HTML, reply_markup=build_uname_pick_kb())
        return

    if action == "gen_cont":
        kind, src_mode = parts[2], parts[3]
        context.user_data["state"] = f"adm_cont_gen:{kind}:{src_mode}"
        await send_admin_gen_item_message(query.message, uid, kind, src_mode, include_kb=True)
        return

    if action == "adm_2fa_ask":
        context.user_data["state"] = "adm_2fa_secret"
        await query.message.reply_text(
            "🔐 <b>Continuous 2FA Mode চালু!</b>\nএকটির পর একটি 2FA Key পেস্ট করুন (আগের পেজে ফিরতে ❌ Cancel চাপুন):",
            parse_mode=ParseMode.HTML,
            reply_markup=ReplyKeyboardMarkup([[kb_btn("❌ Cancel", style="danger")]], resize_keyboard=True),
        )
        return

    if action == "adm_hm_otp_ask":
        context.user_data["state"] = "adm_hm_otp_token"
        await query.message.reply_text(
            "📩 <b>Continuous Mail OTP Reader চালু!</b>\nযেকোনো Hotmail / Outlook / FR Outlook টোকেন পেস্ট করুন (আগের পেজে ফিরতে ❌ Cancel চাপুন):",
            parse_mode=ParseMode.HTML,
            reply_markup=ReplyKeyboardMarkup([[kb_btn("❌ Cancel", style="danger")]], resize_keyboard=True),
        )
        return

    # --------------------------------------------------------------------------
    # EASY WORK REPORT (PASTE APPROVED LIST OR UPLOAD COLORED EXCEL)
    # --------------------------------------------------------------------------
    if action == "easy_work_rep":
        batches = await db.fetchall("SELECT b.*, u.full_name FROM batches b LEFT JOIN users u ON b.user_id = u.user_id WHERE b.status = 'received' ORDER BY b.id DESC LIMIT 15")
        kb = [
            [ikb_btn("📤 Upload Colored Excel (.xlsx)", callback_data="adm:upload_report", style="primary")],
        ]
        for b in batches:
            kb.append([ikb_btn(f"✅ Batch #{b['id']} | {b['full_name'] or b['user_id']} ({b['subcategory_name']} - {b['total_count']}টি)", callback_data=f"adm:easy_batch:{b['id']}", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text(
            "📤 <b>Easy Work Report</b>\n\n"
            "নিচ থেকে যে ব্যাচের রিপোর্ট দেবেন তা সিলেক্ট করুন—তারপর শুধু <b>Approved হওয়া UID/Username</b> গুলো দিলেই বট বাকিগুলো অটোমেটিক Red ধরে কালারফুল ফাইল ও ব্যালেন্স পাঠিয়ে দেবে!\n"
            "অথবা সরাসরি কালার করা `.xlsx` ফাইলও আপলোড করতে পারেন:",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "easy_batch":
        bid = int(parts[2])
        b = await db.fetchone("SELECT * FROM batches WHERE id = ?", (bid,))
        if not b:
            return
        context.user_data["state"] = f"adm_easy_batch_input:{bid}"
        await query.edit_message_text(
            f"📋 <b>Batch #{bid}</b> ({b['subcategory_name']} — মোট {b['total_count']}টি)\n\n"
            f"এবার শুধুমাত্র <b>Approved</b> হওয়া আইডিগুলোর <b>Username বা UID</b> প্রতি লাইনে ১টি করে লিখে পাঠান (অথবা `.txt` / `.xlsx` ফাইল দিন):\n"
            f"💡 <i>বাকি সব আইডি অটোমেটিক Rejected (লাল) হিসেবে ধরা হবে।</i>\n"
            f"(সবগুলো রিজেক্ট করতে <code>none</code> লিখুন, সবগুলো অ্যাপ্রুভ করতে <code>all</code> লিখুন)",
            parse_mode=ParseMode.HTML,
            reply_markup=back_to_admin_kb(),
        )
        return

    # --------------------------------------------------------------------------
    # LIVE ACCOUNT CHECKER (FB / IG)
    # --------------------------------------------------------------------------
    if action == "live_checker":
        kb = [
            [ikb_btn("📘 Check Facebook UID / Link", callback_data="adm:chk_fb", style="primary")],
            [ikb_btn("📸 Check Instagram Username", callback_data="adm:chk_ig", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text("🔍 <b>Live Account Checker</b>\nএকসাথে একাধিক আইডি অথবা `.txt` ফাইল দিয়ে লাইভ স্ট্যাটাস চেক করুন:", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action in ("chk_fb", "chk_ig"):
        context.user_data["state"] = f"adm_{action}"
        label = "Facebook UID / Link" if action == "chk_fb" else "Instagram Username"
        await query.edit_message_text(f"🔍 <b>{label}</b> লিখুন (প্রতি লাইনে ১টি বা `.txt` ফাইল):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # STOCK & GENERATOR MODE MANAGER
    # --------------------------------------------------------------------------
    if action == "stock_mgr":
        mode = await get_setting("name_gen_mode", "stock_fallback")
        m_mode = await get_setting("mail_stock_mode", "mixed")
        mode_labels = {
            "auto": "🤖 Auto Generate Only",
            "stock_fallback": "📦 Stock First (Fallback Auto)",
            "stock_only": "🔒 Uploaded Stock Only",
        }
        n_tot = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock"))["c"]
        n_rem = (await db.fetchone("SELECT COUNT(*) AS c FROM name_stock WHERE status = 'available'"))["c"]
        u_tot = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock"))["c"]
        u_rem = (await db.fetchone("SELECT COUNT(*) AS c FROM username_stock WHERE status = 'available'"))["c"]
        h_tot = (await db.fetchone("SELECT COUNT(*) AS c FROM hotmail_stock"))["c"]
        h_rem = (await db.fetchone("SELECT COUNT(*) AS c FROM hotmail_stock WHERE status = 'available'"))["c"]

        kb = [
            [ikb_btn(f"🔄 Name Mode: {mode_labels.get(mode, mode)}", callback_data="adm:toggle_name_mode", style="success")],
            [ikb_btn(f"📧 Mail Mode: {'🔀 Mixed' if m_mode == 'mixed' else MAIL_TYPE_LABELS.get(m_mode, m_mode)}", callback_data="adm:pick_mail_mode", style="success")],
            [
                ikb_btn(f"➕ Names ({n_rem}/{n_tot})", callback_data="adm:up_stock:name", style="primary"),
                ikb_btn("🗑 Clear", callback_data="adm:clr_stock:name", style="danger"),
            ],
            [
                ikb_btn(f"➕ Usernames ({u_rem}/{u_tot})", callback_data="adm:up_stock:uname", style="primary"),
                ikb_btn("🗑 Clear", callback_data="adm:clr_stock:uname", style="danger"),
            ],
            [
                ikb_btn(f"➕ Mail Stock ({h_rem}/{h_tot})", callback_data="adm:up_stock:hotmail", style="primary"),
                ikb_btn("🗑 Clear", callback_data="adm:clr_stock:hotmail", style="danger"),
            ],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text(
            "📦 <b>Stock & Generator Mode Manager</b>\n\n"
            "আপলোড করা মেইলের ধরন (Hotmail, Recovery Hotmail, Outlook, Recovery Outlook, FR Outlook, Recovery FR Outlook) অটো ডিটেক্ট হয়।",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "pick_mail_mode":
        kb = [[ikb_btn("🔀 Mixed (সব ধরনের মেইল মিক্স করে দেবে)", callback_data="adm:set_mail_mode:mixed", style="success")]]
        for k, lbl in MAIL_TYPE_LABELS.items():
            if k == "any":
                continue
            cnt = (await db.fetchone("SELECT COUNT(*) AS c FROM hotmail_stock WHERE status = 'available' AND mail_type = ?", (k,)))["c"]
            kb.append([ikb_btn(f"{lbl} (বাকি: {cnt}টি)", callback_data=f"adm:set_mail_mode:{k}", style="primary")])
        kb.append([ikb_btn("⬅️ Back", callback_data="adm:stock_mgr", style="primary")])
        await query.edit_message_text("📧 স্টক থেকে কোন ধরনের মেইল যাবে তা সিলেক্ট করুন:", reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "set_mail_mode":
        await set_setting("mail_stock_mode", parts[2])
        await handle_admin_callback(query, context, "adm:stock_mgr")
        return

    if action == "toggle_name_mode":
        cur = await get_setting("name_gen_mode", "stock_fallback")
        order = ["stock_fallback", "auto", "stock_only"]
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "stock_fallback"
        await set_setting("name_gen_mode", nxt)
        await handle_admin_callback(query, context, "adm:stock_mgr")
        return

    if action == "up_stock":
        stype = parts[2]
        context.user_data["state"] = f"adm_up_stock:{stype}"
        hints = {
            "name": "👤 প্রতি লাইনে ১টি করে <b>Name</b> লিখে পাঠান অথবা `.txt` ফাইল দিন:",
            "uname": "🆔 প্রতি লাইনে ১টি করে <b>Username</b> লিখে পাঠান অথবা `.txt` ফাইল দিন:",
            "hotmail": "📧 প্রতি লাইনে ১টি করে <code>email|password|refresh_token|client_id[|recovery]</code> পাঠান অথবা `.txt` ফাইল দিন:",
        }
        await query.edit_message_text(hints[stype], parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "clr_stock":
        stype = parts[2]
        tbl = {"name": "name_stock", "uname": "username_stock", "hotmail": "hotmail_stock"}[stype]
        await db.execute(f"DELETE FROM {tbl}")
        await query.answer("স্টক ক্লিয়ার হয়েছে!", show_alert=True)
        await handle_admin_callback(query, context, "adm:stock_mgr")
        return

    # --------------------------------------------------------------------------
    # TIMERS & AUTO-CLOSE
    # --------------------------------------------------------------------------
    if action == "timer_mgr":
        t_min = await get_setting("task_timeout_minutes", "15")
        b_close = await get_setting("bot_auto_close_at", "") or "OFF"
        kb = [
            [ikb_btn(f"⏳ Task Reset Timer: {t_min} মিনিট", callback_data="adm:set_task_timeout", style="primary")],
            [ikb_btn(f"⏰ Global Bot Auto-Close: {b_close}", callback_data="adm:set_bot_autoclose", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text("⏱ <b>Timers & Auto-Close Settings</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "set_task_timeout":
        context.user_data["state"] = "adm_set_task_timeout"
        await query.edit_message_text("কত মিনিট পর আনকমপ্লিট কাজ রিসেট হবে লিখুন (যেমন: <code>15</code>, বন্ধ করতে <code>0</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "set_bot_autoclose":
        context.user_data["state"] = "adm_set_bot_autoclose"
        await query.edit_message_text("বাংলাদেশ সময় (যেমন: <code>23:30</code> বা <code>off</code>) লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # BUTTON ON/OFF SWITCHES & NOTICES
    # --------------------------------------------------------------------------
    if action == "btn_switches":
        sw = await get_btn_switches()
        lbls = await get_main_btn_labels()
        kb = []
        for k in ("work", "fsub", "bal", "wd", "ref", "sup", "new", "ai"):
            is_on = sw.get(k, 1) == 1
            kb.append([
                ikb_btn(f"{'🟢' if is_on else '🔴'} {lbls.get(k, k)}", callback_data=f"adm:sw_tog:{k}", style="success" if is_on else "danger"),
                ikb_btn("✍️ নোটিশ এডিট", callback_data=f"adm:sw_notice:{k}", style="primary"),
            ])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("🎛 <b>Button ON/OFF & Closed Notice</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "sw_tog":
        k = parts[2]
        sw = await get_btn_switches()
        sw[k] = 0 if sw.get(k, 1) == 1 else 1
        await set_setting("btn_switches_json", json.dumps(sw))
        await handle_admin_callback(query, context, "adm:btn_switches")
        return

    if action == "sw_notice":
        k = parts[2]
        context.user_data["state"] = f"adm_sw_notice:{k}"
        cur = (await get_btn_notices()).get(k, "")
        await query.edit_message_text(f"বর্তমান নোটিশ:\n<code>{cur}</code>\n\nনতুন অফ-নোটিশ লিখে পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # EDIT MESSAGES & PHOTOS
    # --------------------------------------------------------------------------
    if action == "edit_msgs":
        kb = []
        for skey, (slabel, _, pkey) in MSG_SLOTS.items():
            has_p = "🖼 " if await get_setting(pkey, "") else ""
            kb.append([ikb_btn(f"{has_p}{slabel}", callback_data=f"adm:mslot:{skey}", style="primary")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("📝 <b>Edit Bot Messages & Photos</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "mslot":
        skey = parts[2]
        slabel, mkey, pkey = MSG_SLOTS[skey]
        has_photo = bool(await get_setting(pkey, ""))
        kb = []
        if mkey:
            kb.append([ikb_btn("✏️ Edit Text", callback_data=f"adm:emsg:{mkey}", style="primary")])
        kb.append([ikb_btn("🖼 Set / Change Photo", callback_data=f"adm:mphoto:{skey}", style="success")])
        if has_photo:
            kb.append([ikb_btn("🗑 Remove Photo", callback_data=f"adm:mphoto_del:{skey}", style="danger")])
        kb.append([ikb_btn("⬅️ Back", callback_data="adm:edit_msgs", style="primary")])
        cur_txt = f"\n\n<b>বর্তমান টেক্সট:</b>\n<code>{await get_setting(mkey, '')}</code>" if mkey else ""
        await query.edit_message_text(f"⚙️ <b>{slabel}</b>\n📷 Photo: <b>{'✅ Set' if has_photo else '❌ None'}</b>{cur_txt}", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "mphoto":
        context.user_data["state"] = f"adm_mphoto:{parts[2]}"
        await query.edit_message_text("🖼 আপনার ফটো (Photo) এখানে পাঠান:", reply_markup=back_to_admin_kb())
        return

    if action == "mphoto_del":
        skey = parts[2]
        _, _, pkey = MSG_SLOTS[skey]
        await set_setting(pkey, "")
        await handle_admin_callback(query, context, f"adm:mslot:{skey}")
        return

    if action == "emsg":
        mkey = parts[2]
        context.user_data["state"] = f"adm_emsg:{mkey}"
        cur_val = await get_setting(mkey, "")
        await query.edit_message_text(f"বর্তমান মেসেজ:\n<code>{cur_val}</code>\n\nনতুন মেসেজটি লিখে পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # FORCE JOIN MANAGER
    # --------------------------------------------------------------------------
    if action == "fjoin_mgr":
        fj_active = (await get_setting("force_join_active", "0")) == "1"
        channels = await get_force_join_channels()
        kb = [[ikb_btn(f"{'🟢 Turn OFF' if fj_active else '🔴 Turn ON'} Force Join", callback_data="adm:fjoin_tog", style="primary")]]
        for idx, c in enumerate(channels):
            kb.append([
                ikb_btn(f"✏️ {c.get('label', c['channel'])}", callback_data=f"adm:fjoin_edit:{idx}", style="primary"),
                ikb_btn("🗑 Delete", callback_data=f"adm:fjoin_del:{idx}", style="danger"),
            ])
        kb.append([ikb_btn("➕ Add Channel Link", callback_data="adm:fjoin_add", style="primary")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        ch_txt = "\n".join([f"{i+1}. <b>{c.get('label','Channel')}</b>: <code>{c['channel']}</code>" for i, c in enumerate(channels)]) or "কোনো চ্যানেল যুক্ত নেই।"
        await query.edit_message_text(f"📢 <b>Force Join Channels ({len(channels)}টি)</b>\n\n{ch_txt}", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "fjoin_tog":
        cur = await get_setting("force_join_active", "0")
        await set_setting("force_join_active", "0" if cur == "1" else "1")
        await handle_admin_callback(query, context, "adm:fjoin_mgr")
        return

    if action == "fjoin_add":
        context.user_data["state"] = "adm_fjoin_add"
        await query.edit_message_text("ফরম্যাট: <code>@channel | https://t.me/link | Button Name</code>", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "fjoin_edit":
        context.user_data["state"] = f"adm_fjoin_edit:{parts[2]}"
        await query.edit_message_text("ফরম্যাট: <code>@channel | https://t.me/link | Button Name</code>", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "fjoin_del":
        idx = int(parts[2])
        channels = await get_force_join_channels()
        if 0 <= idx < len(channels):
            channels.pop(idx)
            await set_setting("force_join_channels_json", json.dumps(channels, ensure_ascii=False))
        await handle_admin_callback(query, context, "adm:fjoin_mgr")
        return

    # --------------------------------------------------------------------------
    # PENDING WORK, PENDING FILE SUBMIT & REPORTS
    # --------------------------------------------------------------------------
    if action == "pending_files":
        rows = await db.fetchall(
            """
            SELECT s.user_id, s.subcategory_id, s.subcategory_name, COUNT(*) AS cnt, u.full_name
            FROM submissions s
            LEFT JOIN users u ON s.user_id = u.user_id
            WHERE s.status = 'pending'
            GROUP BY s.user_id, s.subcategory_id, s.subcategory_name, u.full_name
            ORDER BY cnt DESC
            """
        )
        if not rows:
            await query.edit_message_text("📂 কোনো পেন্ডিং Work সাবমিশন নেই।", reply_markup=back_to_admin_kb())
            return
        kb = [
            [ikb_btn(f"📥 Receive: {r['full_name'] or r['user_id']} ({r['subcategory_name']} - {r['cnt']}টি)", callback_data=f"adm:recv:{r['user_id']}:{r['subcategory_id']}", style="success")]
            for r in rows
        ]
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("📂 <b>Pending Work Submissions</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "recv":
        target_uid, sub_id = int(parts[2]), int(parts[3])
        subs = await db.fetchall(
            "SELECT * FROM submissions WHERE user_id = ? AND subcategory_id = ? AND status = 'pending' ORDER BY id ASC",
            (target_uid, sub_id),
        )
        if not subs:
            await query.edit_message_text("❌ কোনো পেন্ডিং কাজ পাওয়া যায়নি।", reply_markup=back_to_admin_kb())
            return

        sub_meta = await db.fetchone("SELECT * FROM subcategories WHERE id = ?", (sub_id,))
        step_names = [s["name"] for s in json.loads(sub_meta["steps_json"])] if sub_meta else []
        for s in subs:
            for k in json.loads(s["steps_data_json"]).keys():
                if k not in step_names:
                    step_names.append(k)

        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        batch_id = await db.execute_insert_returning_id(
            "INSERT INTO batches (user_id, subcategory_id, subcategory_name, rate, total_count, status, received_at) VALUES (?, ?, ?, ?, ?, 'received', ?)",
            (target_uid, sub_id, subs[0]["subcategory_name"], subs[0]["rate"], len(subs), now_str),
        )
        await db.execute(
            "UPDATE submissions SET status = 'received', batch_id = ? WHERE user_id = ? AND subcategory_id = ? AND status = 'pending'",
            (batch_id, target_uid, sub_id),
        )
        notifs = await db.fetchall("SELECT * FROM work_admin_notifs WHERE user_id = ? AND sub_id = ?", (target_uid, sub_id))
        for n in notifs:
            if n["message_id"] != query.message.message_id:
                try:
                    await context.bot.delete_message(chat_id=n["admin_id"], message_id=n["message_id"])
                except Exception:
                    pass
        await db.execute("DELETE FROM work_admin_notifs WHERE user_id = ? AND sub_id = ?", (target_uid, sub_id))

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Submissions"
        headers = ["SL", "Submission_ID", "Name", "Username", "Password"] + step_names + ["Status"]
        ws.append(headers)
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center")

        for idx, s in enumerate(subs, start=1):
            sdata = json.loads(s["steps_data_json"])
            row_vals = [idx, s["id"], s.get("gen_name", ""), s["gen_username"], s["gen_password"]] + [sdata.get(st, "") for st in step_names] + ["PENDING"]
            ws.append(row_vals)

        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        await query.message.reply_document(
            document=bio,
            filename=f"batch_{batch_id}_user_{target_uid}.xlsx",
            caption=f"📊 <b>Batch #{batch_id} Received!</b> ({len(subs)}টি)\nচেক শেষে <b>Easy Work Report</b> থেকে Approved লিস্ট দিলেই রিপোর্ট চলে যাবে।",
            parse_mode=ParseMode.HTML,
        )
        try:
            await context.bot.send_message(
                chat_id=target_uid,
                text=f"📥 আপনার <b>{len(subs)}টি</b> ({subs[0]['subcategory_name']}) কাজ অ্যাডমিন রিসিভ করেছেন।",
                parse_mode=ParseMode.HTML,
            )
        except Exception:
            pass
        try:
            await query.message.delete()
        except Exception:
            await query.edit_message_text("✅ রিসিভ সম্পন্ন হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if action == "upload_report":
        context.user_data["state"] = "adm_upload_report"
        await query.edit_message_text("📤 সবুজ ও লাল কালার করা Work রিপোর্ট <b>.xlsx</b> ফাইলটি পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "pending_fsub":
        rows = await db.fetchall("SELECT * FROM file_submissions WHERE status IN ('pending', 'received') ORDER BY id DESC LIMIT 20")
        if not rows:
            await query.edit_message_text("📁 কোনো পেন্ডিং File Submit ফাইল নেই।", reply_markup=back_to_admin_kb())
            return
        kb = []
        for r in rows:
            st_ic = "🟡" if r["status"] == "pending" else "🟠"
            kb.append([ikb_btn(f"{st_ic} #{r['id']} | {r['category_name']} ({r['total_rows']}টি) - UID {r['user_id']}", callback_data=f"adm:fsub_view:{r['id']}", style="primary")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("📁 <b>Pending File Submit List:</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "fsub_view":
        fsid = int(parts[2])
        fs = await db.fetchone("SELECT * FROM file_submissions WHERE id = ?", (fsid,))
        if not fs:
            return
        kb = [
            [ikb_btn("📥 Export .xlsx for Checking", callback_data=f"adm:fsub_export:{fsid}", style="success")],
            [ikb_btn("✅ Easy Report (Approved UID দিন)", callback_data=f"adm:fsub_easy:{fsid}", style="success")],
            [ikb_btn("📊 Upload Colored Report (.xlsx)", callback_data=f"adm:fsub_rep_cat:{fs['category_id']}", style="primary")],
            [ikb_btn("⬅️ Back", callback_data="adm:pending_fsub", style="primary")],
        ]
        await query.edit_message_text(
            f"📁 <b>File Submit #{fs['id']}</b>\n👤 UID: <code>{fs['user_id']}</code>\n📂 Category: <b>{fs['category_name']}</b>\n📊 Accounts: {fs['total_rows']}\n⚡ Status: {fs['status']}",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "fsub_easy":
        fsid = int(parts[2])
        context.user_data["state"] = f"adm_easy_fsub_input:{fsid}"
        await query.edit_message_text(
            f"📋 <b>File Submit #{fsid} Easy Report</b>\n\n"
            f"শুধুমাত্র <b>Approved</b> হওয়া UID/Email গুলো প্রতি লাইনে ১টি করে লিখুন (বা `.txt` ফাইল দিন, বা `all`/`none` লিখুন):",
            parse_mode=ParseMode.HTML,
            reply_markup=back_to_admin_kb(),
        )
        return

    if action == "fsub_export":
        fsid = int(parts[2])
        fs = await db.fetchone("SELECT * FROM file_submissions WHERE id = ?", (fsid,))
        rows = await db.fetchall("SELECT * FROM file_submit_rows WHERE fsub_id = ? ORDER BY id ASC", (fsid,))
        if not fs or not rows:
            return
        await db.execute("UPDATE file_submissions SET status = 'received' WHERE id = ?", (fsid,))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["UID", "Raw_Data", "User_ID"])
        for r in rows:
            ws.append([r["identifier"], r["raw_line"], r["user_id"]])
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        await query.message.reply_document(document=bio, filename=f"fsub_{fsid}_{fs['category_name']}.xlsx")
        return

    if action == "fsub_recv":
        fsub_id = int(parts[2])
        fs = await db.fetchone("SELECT * FROM file_submissions WHERE id = ?", (fsub_id,))
        if not fs:
            return
        await db.execute("UPDATE file_submissions SET status = 'received' WHERE id = ?", (fsub_id,))
        await db.execute("UPDATE file_submit_rows SET status = 'received' WHERE fsub_id = ? AND status = 'pending'", (fsub_id,))
        try:
            await query.edit_message_reply_markup(reply_markup=None)
        except Exception:
            pass
        try:
            await context.bot.send_message(chat_id=fs["user_id"], text=f"📥 আপনার <b>{fs['category_name']}</b> ফাইলটি ({fs['total_rows']}টি অ্যাকাউন্ট) অ্যাডমিন রিসিভ করেছেন!", parse_mode=ParseMode.HTML)
        except Exception:
            pass
        return

    if action == "fsub_report_pick":
        cats = await db.fetchall("SELECT * FROM file_submit_categories ORDER BY id ASC")
        kb = [[ikb_btn(f"📊 {c['name']}", callback_data=f"adm:fsub_rep_cat:{c['id']}", style="primary")] for c in cats]
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("📊 কোন ক্যাটাগরির <b>.xlsx</b> রিপোর্ট আপলোড করবেন?", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "fsub_rep_cat":
        context.user_data["state"] = f"adm_fsub_report:{parts[2]}"
        await query.edit_message_text("📤 সবুজ (Ok) ও লাল (Back) কালার করা <b>.xlsx</b> রিপোর্ট ফাইলটি পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # WORK & STEPS MANAGER
    # --------------------------------------------------------------------------
    if action == "work_mgr":
        cats = await db.fetchall("SELECT * FROM categories ORDER BY id ASC")
        kb = [[ikb_btn(f"{'🟢' if c['is_active'] else '🔴'} {c.get('emoji','📌')} {c['name']}", callback_data=f"adm:cat:{c['id']}", style="primary")] for c in cats]
        kb.append([ikb_btn("➕ Add Main Category", callback_data="adm:add_cat", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("🛠 <b>Work Categories Manager</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "add_cat":
        context.user_data["state"] = "adm_add_cat"
        await query.edit_message_text("নতুন ক্যাটাগরি লিখুন (যেমন: <code>📘 | Facebook</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "cat":
        cat_id = int(parts[2])
        cat = await db.fetchone("SELECT * FROM categories WHERE id = ?", (cat_id,))
        subs = await db.fetchall("SELECT * FROM subcategories WHERE category_id = ? ORDER BY id ASC", (cat_id,))
        kb = [[
            ikb_btn(f"{'🟢 ON' if cat['is_active'] else '🔴 OFF'} Toggle", callback_data=f"adm:cat_tog:{cat_id}", style="primary"),
            ikb_btn("✏️ Rename", callback_data=f"adm:cat_ren:{cat_id}", style="primary"),
            ikb_btn("🗑 Delete", callback_data=f"adm:cat_del:{cat_id}", style="danger"),
        ]]
        for s in subs:
            kb.append([ikb_btn(f"{'🟢' if s['is_active'] else '🔴'} {s['name']} (৳{s['rate']:.0f})", callback_data=f"adm:sub:{s['id']}", style="primary")])
        kb.append([ikb_btn("➕ Add Subcategory", callback_data=f"adm:add_sub:{cat_id}", style="success")])
        kb.append([ikb_btn("⬅️ Back", callback_data="adm:work_mgr", style="primary")])
        await query.edit_message_text(f"📂 Category: <b>{cat['name']}</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "cat_ren":
        context.user_data["state"] = f"adm_cat_ren:{parts[2]}"
        await query.edit_message_text("নতুন নাম লিখুন (যেমন: <code>📸 | Instagram</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "cat_tog":
        cat_id = int(parts[2])
        cat = await db.fetchone("SELECT is_active FROM categories WHERE id = ?", (cat_id,))
        await db.execute("UPDATE categories SET is_active = ? WHERE id = ?", (0 if cat["is_active"] else 1, cat_id))
        _CATS_CACHE = None
        await handle_admin_callback(query, context, f"adm:cat:{cat_id}")
        return

    if action == "cat_del":
        cat_id = int(parts[2])
        await db.execute("DELETE FROM subcategories WHERE category_id = ?", (cat_id,))
        await db.execute("DELETE FROM categories WHERE id = ?", (cat_id,))
        _CATS_CACHE = None
        _SUBS_CACHE.pop(cat_id, None)
        await handle_admin_callback(query, context, "adm:work_mgr")
        return

    if action == "add_sub":
        context.user_data["state"] = f"adm_add_sub:{parts[2]}"
        await query.edit_message_text("<code>Name | Rate</code> ফরম্যাটে লিখুন (যেমন: <code>USA Instagram | 5</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "sub":
        sub_id = int(parts[2])
        sub = await db.fetchone("SELECT * FROM subcategories WHERE id = ?", (sub_id,))
        steps = json.loads(sub["steps_json"])
        step_txt = "\n".join([f"{i+1}. <b>{st['name']}</b> ({st.get('validator','text')} | {st.get('mail_type','any')})" for i, st in enumerate(steps)]) or "⚠️ <b>০টি স্টেপ (সরাসরি Account Register হবে)</b>"
        max_lim = int(sub.get("max_total_limit") or 0)
        d_lim = int(sub.get("daily_user_limit") or 0)
        ac_time = sub.get("auto_close_at") or "OFF"

        kb = [
            [
                ikb_btn(f"{'🟢 ON' if sub['is_active'] else '🔴 OFF'} Toggle", callback_data=f"adm:sub_tog:{sub_id}", style="primary"),
                ikb_btn("✏️ Rename", callback_data=f"adm:sub_ren:{sub_id}", style="primary"),
                ikb_btn("💲 Rate", callback_data=f"adm:sub_rate:{sub_id}", style="primary"),
            ],
            [
                ikb_btn(f"🔢 Total Limit: {max_lim or '∞'}", callback_data=f"adm:sub_lim:{sub_id}", style="primary"),
                ikb_btn(f"👤 Daily Limit: {d_lim or '∞'}", callback_data=f"adm:sub_dlim:{sub_id}", style="primary"),
            ],
            [ikb_btn(f"⏰ Auto-Close Time: {ac_time}", callback_data=f"adm:sub_ac:{sub_id}", style="primary")],
            [
                ikb_btn("➕ Add Step", callback_data=f"adm:step_add_pick:{sub_id}", style="success"),
                ikb_btn("🗑 Remove Last Step", callback_data=f"adm:step_pop:{sub_id}", style="danger"),
            ],
            [ikb_btn("🗑 Delete Subcategory", callback_data=f"adm:sub_del:{sub_id}", style="danger")],
            [ikb_btn("⬅️ Back", callback_data=f"adm:cat:{sub['category_id']}", style="primary")],
        ]
        await query.edit_message_text(f"📌 <b>{sub['name']}</b> | Rate: <b>৳{sub['rate']:.0f}</b>\n\n<b>Steps:</b>\n{step_txt}", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "sub_tog":
        sub_id = int(parts[2])
        sub = await db.fetchone("SELECT category_id, is_active FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET is_active = ? WHERE id = ?", (0 if sub["is_active"] else 1, sub_id))
        _SUBS_CACHE.pop(sub["category_id"], None)
        await handle_admin_callback(query, context, f"adm:sub:{sub_id}")
        return

    if action == "sub_ren":
        context.user_data["state"] = f"adm_sub_ren:{parts[2]}"
        await query.edit_message_text("নতুন নাম লিখুন:", reply_markup=back_to_admin_kb())
        return

    if action == "sub_rate":
        context.user_data["state"] = f"adm_sub_rate:{parts[2]}"
        await query.edit_message_text("নতুন রেট (টাকায়) লিখুন:", reply_markup=back_to_admin_kb())
        return

    if action == "sub_lim":
        context.user_data["state"] = f"adm_sub_lim:{parts[2]}"
        await query.edit_message_text("সর্বোচ্চ কতটি কাজ নেওয়ার পর কাজটি অটো-অফ হবে লিখুন (যেমন: <code>1000</code>, আনলিমিটেড রাখতে <code>0</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "sub_dlim":
        context.user_data["state"] = f"adm_sub_dlim:{parts[2]}"
        await query.edit_message_text("একজন ইউজার দিনে সর্বোচ্চ কয়টি কাজ করতে পারবে লিখুন (আনলিমিটেড রাখতে <code>0</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "sub_ac":
        context.user_data["state"] = f"adm_sub_ac:{parts[2]}"
        await query.edit_message_text("কোন সময়ে অটো-অফ হবে লিখুন (যেমন: <code>22:00</code> অথবা <code>off</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "step_add_pick":
        sub_id = parts[2]
        kb = [
            [ikb_btn("🔐 2FA Live Code (2fa_generate)", callback_data=f"adm:step_add:{sub_id}:2fa_generate:any", style="success")],
            [ikb_btn("📧 Mail (User Token + OTP)", callback_data=f"adm:step_mail_pick:{sub_id}:hotmail_token", style="success")],
            [ikb_btn("📦 Mail (Bot Stock + OTP)", callback_data=f"adm:step_mail_pick:{sub_id}:hotmail_stock_otp", style="primary")],
            [ikb_btn("📩 Hotmail/Outlook (No OTP • শুধু মেইল)", callback_data=f"adm:step_add:{sub_id}:mail_only_hotmail:any", style="success")],
            [ikb_btn("📨 Gmail (No OTP • শুধু মেইল)", callback_data=f"adm:step_add:{sub_id}:mail_only_gmail:any", style="success")],
            [ikb_btn("🍪 Cookies + Dup Check (cookies)", callback_data=f"adm:step_add:{sub_id}:cookies:any", style="primary")],
            [ikb_btn("📝 Normal Text (text)", callback_data=f"adm:step_add:{sub_id}:text:any", style="primary")],
            [ikb_btn("⬅️ Back", callback_data=f"adm:sub:{sub_id}", style="primary")],
        ]
        await query.edit_message_text("➕ নতুন স্টেপের ধরন (Type) সিলেক্ট করুন:", reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "step_mail_pick":
        sub_id, vtype = parts[2], parts[3]
        kb = [[ikb_btn(lbl, callback_data=f"adm:step_add:{sub_id}:{vtype}:{mkey}", style="primary")] for mkey, lbl in MAIL_TYPE_LABELS.items()]
        kb.append([ikb_btn("⬅️ Back", callback_data=f"adm:step_add_pick:{sub_id}", style="primary")])
        await query.edit_message_text("📧 কোন ধরনের মেইল গ্রহণ করবে তা সিলেক্ট করুন:", reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "step_add":
        sub_id, vtype, mtype = parts[2], parts[3], parts[4]
        context.user_data["state"] = f"adm_step_add:{sub_id}:{vtype}:{mtype}"
        await query.edit_message_text(
            f"Type: <code>{vtype}</code> ({mtype})\nএবার <code>Button Name | Prompt Message</code> লিখে পাঠান:\nউদাহরণ: <code>Gmail Submit | আপনার Gmail দিন:</code>",
            parse_mode=ParseMode.HTML,
            reply_markup=back_to_admin_kb(),
        )
        return

    if action == "step_pop":
        sub_id = int(parts[2])
        sub = await db.fetchone("SELECT category_id, steps_json FROM subcategories WHERE id = ?", (sub_id,))
        steps = json.loads(sub["steps_json"])
        if steps:
            steps.pop()
            await db.execute("UPDATE subcategories SET steps_json = ? WHERE id = ?", (json.dumps(steps, ensure_ascii=False), sub_id))
            _SUBS_CACHE.pop(sub["category_id"], None)
        await handle_admin_callback(query, context, f"adm:sub:{sub_id}")
        return

    if action == "sub_del":
        sub_id = int(parts[2])
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("DELETE FROM subcategories WHERE id = ?", (sub_id,))
        _SUBS_CACHE.pop(sub["category_id"], None)
        await handle_admin_callback(query, context, f"adm:cat:{sub['category_id']}")
        return

    # --------------------------------------------------------------------------
    # FILE SUBMIT CATEGORIES + INTERACTIVE STEP-BY-STEP FORMAT BUILDER
    # --------------------------------------------------------------------------
    if action == "fsub_mgr":
        cats = await db.fetchall("SELECT * FROM file_submit_categories ORDER BY id ASC")
        kb = [[ikb_btn(f"{'🟢' if c['is_active'] else '🔴'} {c['name']} (৳{c['rate']:.0f})", callback_data=f"adm:fsub_cat:{c['id']}", style="primary")] for c in cats]
        kb.append([ikb_btn("➕ Add File Submit Category", callback_data="adm:fsub_add", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("📁 <b>File Submit Categories</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "fsub_cat":
        cid = int(parts[2])
        c = await db.fetchone("SELECT * FROM file_submit_categories WHERE id = ?", (cid,))
        kb = [
            [
                ikb_btn(f"{'🟢 ON' if c['is_active'] else '🔴 OFF'} Toggle", callback_data=f"adm:fsub_tog:{cid}", style="primary"),
                ikb_btn("✏️ Rename", callback_data=f"adm:fsub_edit:{cid}:name", style="primary"),
                ikb_btn("🗑 Delete", callback_data=f"adm:fsub_del:{cid}", style="danger"),
            ],
            [
                ikb_btn(f"🕒 Time: {c['cutoff_time']}", callback_data=f"adm:fsub_edit:{cid}:cutoff_time", style="primary"),
                ikb_btn(f"৳ Rate: {c['rate']:.0f}", callback_data=f"adm:fsub_edit:{cid}:rate", style="primary"),
            ],
            [
                ikb_btn(f"💲 USDT: {c['usdt_rate']:.4f}", callback_data=f"adm:fsub_edit:{cid}:usdt_rate", style="primary"),
                ikb_btn(f"📋 Report Col: {c['report_col']}", callback_data=f"adm:fsub_edit:{cid}:report_col", style="primary"),
            ],
            [ikb_btn(f"🖍 Format Builder: {c['required_format']}", callback_data=f"adm:fsub_fmt:{cid}", style="success")],
            [ikb_btn("⬅️ Back", callback_data="adm:fsub_mgr", style="primary")],
        ]
        await query.edit_message_text(f"📁 <b>{c['name']}</b>\n• Time: {c['cutoff_time']}\n• Rate: ৳{c['rate']:.0f}\n• Format: <code>{c['required_format']}</code>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "fsub_fmt":
        cid = int(parts[2])
        c = await db.fetchone("SELECT * FROM file_submit_categories WHERE id = ?", (cid,))
        cur_fmt = c["required_format"] if c else ""
        fields = ["uid", "email", "password", "2fa", "cookies", "hotmail", "outlook", "fr_outlook"]
        row_btns = [ikb_btn(f"➕ {f.upper()}", callback_data=f"adm:fsub_fadd:{cid}:{f}", style="primary") for f in fields]
        kb = [row_btns[i:i+3] for i in range(0, len(row_btns), 3)]
        kb.append([
            ikb_btn("🗑 Clear Format", callback_data=f"adm:fsub_fclr:{cid}", style="danger"),
            ikb_btn("✍️ Custom Type", callback_data=f"adm:fsub_edit:{cid}:required_format", style="primary"),
        ])
        kb.append([ikb_btn("⬅️ Back", callback_data=f"adm:fsub_cat:{cid}", style="primary")])
        await query.edit_message_text(
            f"🖍 <b>Step-by-Step Format Builder ({c['name']})</b>\n\nবর্তমান ফরম্যাট: <code>{cur_fmt or '(খালি)'}</code>\n\nনিচের বাটনে চাপ দিয়ে ফরম্যাটে ফিল্ড যোগ করুন:",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "fsub_fadd":
        cid, fld = int(parts[2]), parts[3]
        c = await db.fetchone("SELECT required_format FROM file_submit_categories WHERE id = ?", (cid,))
        cur = (c["required_format"] or "").strip()
        new_fmt = f"{cur} {fld}".strip() if cur else fld
        await db.execute("UPDATE file_submit_categories SET required_format = ? WHERE id = ?", (new_fmt, cid))
        await handle_admin_callback(query, context, f"adm:fsub_fmt:{cid}")
        return

    if action == "fsub_fclr":
        cid = int(parts[2])
        await db.execute("UPDATE file_submit_categories SET required_format = '' WHERE id = ?", (cid,))
        await handle_admin_callback(query, context, f"adm:fsub_fmt:{cid}")
        return

    if action == "fsub_tog":
        cid = int(parts[2])
        c = await db.fetchone("SELECT is_active FROM file_submit_categories WHERE id = ?", (cid,))
        await db.execute("UPDATE file_submit_categories SET is_active = ? WHERE id = ?", (0 if c["is_active"] else 1, cid))
        await handle_admin_callback(query, context, f"adm:fsub_cat:{cid}")
        return

    if action == "fsub_del":
        await db.execute("DELETE FROM file_submit_categories WHERE id = ?", (int(parts[2]),))
        await handle_admin_callback(query, context, "adm:fsub_mgr")
        return

    if action == "fsub_edit":
        cid, field = parts[2], parts[3]
        context.user_data["state"] = f"adm_fsub_edit:{cid}:{field}"
        await query.edit_message_text(f"<b>{field}</b>-এর নতুন মান লিখে পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "fsub_add":
        context.user_data["state"] = "adm_fsub_add"
        await query.edit_message_text("নতুন File Submit ক্যাটাগরির নাম লিখুন (যেমন: <code>TikTok</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    # --------------------------------------------------------------------------
    # PENDING WITHDRAWS, BALANCE, PASSWORD, BUTTONS, GUIDES, USERS, ETC.
    # --------------------------------------------------------------------------
    if action == "pending_wds":
        wds = await db.fetchall("SELECT * FROM withdrawals WHERE status = 'pending' ORDER BY id ASC LIMIT 15")
        if not wds:
            await query.edit_message_text("💸 বর্তমানে কোনো পেন্ডিং উইথড্র রিকোয়েস্ট নেই।", reply_markup=back_to_admin_kb())
            return
        kb = [[ikb_btn(f"#{w['id']} | UID {w['user_id']} | ৳{w['net_amount']:.0f} ({w['method']})", callback_data=f"adm:wd_view:{w['id']}", style="primary")] for w in wds]
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("💸 <b>Pending Withdrawals:</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "wd_view":
        wid = int(parts[2])
        w = await db.fetchone("SELECT * FROM withdrawals WHERE id = ?", (wid,))
        if not w:
            return
        kb = InlineKeyboardMarkup([
            [
                ikb_btn("✅ Paid", callback_data=f"wd_adm:paid:{wid}", style="success"),
                ikb_btn("❌ Reject & Refund", callback_data=f"wd_adm:reject:{wid}", style="danger"),
            ],
            [ikb_btn("⬅️ Back", callback_data="adm:pending_wds", style="primary")],
        ])
        await query.edit_message_text(f"💸 <b>Withdraw #{w['id']}</b>\n👤 UID: <code>{w['user_id']}</code>\n💳 {w['method']}: <code>{w['account_number']}</code>\n💵 পেমেন্ট: <b>৳{w['net_amount']:.2f}</b>", parse_mode=ParseMode.HTML, reply_markup=kb)
        return

    if action == "bal_mgr":
        min_w = await get_setting("min_withdraw", "50")
        fee = await get_setting("withdraw_fee", "5")
        u_rate = await get_setting("usdt_rate", "124")
        ref_b = await get_setting("referral_bonus", "3")
        kb = [
            [ikb_btn(f"📉 Min Withdraw: ৳{min_w}", callback_data="adm:set_min_wd", style="primary")],
            [ikb_btn(f"💸 Withdraw Fee: ৳{fee}", callback_data="adm:set_wd_fee", style="primary")],
            [ikb_btn(f"💲 USDT Rate: ৳{u_rate}", callback_data="adm:set_usdt_rate", style="primary")],
            [ikb_btn(f"🎁 Referral Bonus: ৳{ref_b}", callback_data="adm:set_ref_bonus", style="primary")],
            [ikb_btn("💳 Edit User Balance (UID)", callback_data="adm:edit_user_bal", style="success")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text("💰 <b>Balance & Withdraw Settings</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action in ("set_min_wd", "set_wd_fee", "set_usdt_rate", "set_ref_bonus", "edit_user_bal"):
        context.user_data["state"] = f"adm_{action}"
        prompts = {
            "set_min_wd": "নতুন Minimum Withdraw লিখুন:",
            "set_wd_fee": "নতুন Withdraw Fee লিখুন:",
            "set_usdt_rate": "নতুন $1 USDT = কত টাকা লিখুন:",
            "set_ref_bonus": "নতুন Referral Bonus লিখুন:",
            "edit_user_bal": "<code>UID | Amount</code> লিখুন (যেমন: <code>12345 | 50</code> বা <code>12345 | -20</code>):",
        }
        await query.edit_message_text(prompts[action], parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "pwd_mgr":
        cur_pwd = await get_current_password()
        prefix = await get_setting("password_prefix", "succes@")
        rtime = await get_setting("password_reset_time", "00:00")
        kb = [
            [ikb_btn(f"✏️ Prefix: {prefix}", callback_data="adm:set_pwd_prefix", style="primary")],
            [ikb_btn(f"⏰ Reset Time (BD): {rtime}", callback_data="adm:set_pwd_time", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text(f"🔑 <b>Auto Password Settings</b>\nবর্তমান: <code>{cur_pwd}</code>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "set_pwd_prefix":
        context.user_data["state"] = "adm_set_pwd_prefix"
        await query.edit_message_text("নতুন Prefix লিখুন (যেমন: <code>succes@</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "set_pwd_time":
        context.user_data["state"] = "adm_set_pwd_time"
        await query.edit_message_text("বাংলাদেশ সময় লিখুন (যেমন: <code>00:00</code>):", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "btn_mgr":
        lbls = await get_main_btn_labels()
        vis = await get_btn_visibility()
        extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))
        kb = []
        for k, v in lbls.items():
            v_ic = "👁" if vis.get(k, 1) else "🙈"
            kb.append([
                ikb_btn(f"✏️ {v}", callback_data=f"adm:mbtn_edit:{k}", style="primary"),
                ikb_btn(f"{v_ic} Show/Hide", callback_data=f"adm:mbtn_vis:{k}", style="success" if vis.get(k, 1) else "danger"),
            ])
        for i, b in enumerate(extra_btns):
            kb.append([ikb_btn(f"🗑 Remove Extra: {b['label']}", callback_data=f"adm:btn_del:{i}", style="danger")])
        kb.append([ikb_btn("📐 বাটন সাজান (Up/Down/Left/Right)", callback_data="adm:btn_layout", style="success")])
        kb.append([ikb_btn("➕ Add Extra Main Button", callback_data="adm:btn_add", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("⌨️ <b>Main Keyboard Buttons Manager</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "btn_layout":
        layout = await get_main_btn_layout()
        lbls = await get_main_btn_labels()
        kb = []
        for row_keys in layout:
            kb.append([ikb_btn(lbls.get(k, k), callback_data=f"adm:lay_pick:{k}", style="primary") for k in row_keys])
        kb.append([ikb_btn("🔄 ডিফল্ট লেআউট রিসেট", callback_data="adm:lay_reset", style="danger")])
        kb.append([ikb_btn("⬅️ Back", callback_data="adm:btn_mgr", style="primary")])
        await query.edit_message_text(
            "📐 <b>Main Keyboard Layout Manager</b>\nযে বাটনটি উপরে, নিচে, ডানে বা বামে সরাতে চান তার ওপর ক্লিক করুন:",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "lay_reset":
        await set_setting("main_btn_layout_json", json.dumps(DEFAULT_MAIN_LAYOUT))
        await handle_admin_callback(query, context, "adm:btn_layout")
        return

    if action == "lay_pick":
        k = parts[2]
        lbls = await get_main_btn_labels()
        kb = [
            [ikb_btn("⬆️ উপরে (Up)", callback_data=f"adm:lay_mv:{k}:up", style="success")],
            [
                ikb_btn("⬅️ বামে (Left)", callback_data=f"adm:lay_mv:{k}:left", style="primary"),
                ikb_btn("➡️ ডানে (Right)", callback_data=f"adm:lay_mv:{k}:right", style="primary"),
            ],
            [ikb_btn("⬇️ নিচে (Down)", callback_data=f"adm:lay_mv:{k}:down", style="success")],
            [ikb_btn("🆕 আলাদা রো-তে নিন (New Row)", callback_data=f"adm:lay_mv:{k}:split", style="primary")],
            [ikb_btn("⬅️ লেআউট তালিকায় ফিরুন", callback_data="adm:btn_layout", style="primary")],
        ]
        await query.edit_message_text(
            f"📐 বাটন সরান: <b>{lbls.get(k, k)}</b>\nকোন দিকে সরাতে চান সিলেক্ট করুন:",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup(kb),
        )
        return

    if action == "lay_mv":
        k, direction = parts[2], parts[3]
        layout = await get_main_btn_layout()
        r_idx, c_idx = -1, -1
        for ri, row in enumerate(layout):
            if k in row:
                r_idx, c_idx = ri, row.index(k)
                break
        if r_idx != -1:
            if direction == "left" and c_idx > 0:
                layout[r_idx][c_idx], layout[r_idx][c_idx - 1] = layout[r_idx][c_idx - 1], layout[r_idx][c_idx]
            elif direction == "right" and c_idx < len(layout[r_idx]) - 1:
                layout[r_idx][c_idx], layout[r_idx][c_idx + 1] = layout[r_idx][c_idx + 1], layout[r_idx][c_idx]
            elif direction == "up" and r_idx > 0:
                layout[r_idx].pop(c_idx)
                layout[r_idx - 1].append(k)
            elif direction == "down":
                layout[r_idx].pop(c_idx)
                if r_idx + 1 < len(layout):
                    layout[r_idx + 1].append(k)
                else:
                    layout.append([k])
            elif direction == "split":
                if len(layout[r_idx]) > 1:
                    layout[r_idx].pop(c_idx)
                    layout.insert(r_idx + 1, [k])
            layout = [r for r in layout if r]
            await set_setting("main_btn_layout_json", json.dumps(layout))
        await handle_admin_callback(query, context, f"adm:lay_pick:{k}")
        return

    if action == "mbtn_vis":
        bkey = parts[2]
        vis = await get_btn_visibility()
        vis[bkey] = 0 if vis.get(bkey, 1) == 1 else 1
        await set_setting("btn_visibility_json", json.dumps(vis))
        await handle_admin_callback(query, context, "adm:btn_mgr")
        return

    if action == "mbtn_edit":
        context.user_data["state"] = f"adm_mbtn_edit:{parts[2]}"
        await query.edit_message_text("বাটনের নতুন নাম (ইমোজিসহ) লিখুন:", reply_markup=back_to_admin_kb())
        return

    if action == "btn_add":
        context.user_data["state"] = "adm_btn_add"
        await query.edit_message_text("<code>Button Name | Reply Text</code> ফরম্যাটে লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "btn_del":
        idx = int(parts[2])
        extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))
        if 0 <= idx < len(extra_btns):
            extra_btns.pop(idx)
            await set_setting("extra_buttons_json", json.dumps(extra_btns, ensure_ascii=False))
        await handle_admin_callback(query, context, "adm:btn_mgr")
        return

    if action == "guide_mgr":
        guides = await db.fetchall("SELECT * FROM guide_categories ORDER BY id ASC")
        kb = [[ikb_btn(f"🎬 {g['name']}", callback_data=f"adm:guide_edit:{g['id']}", style="primary")] for g in guides]
        kb.append([ikb_btn("➕ Add Guide Category", callback_data="adm:guide_add", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("🎬 <b>আমি নতুন (Guide Manager)</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "guide_add":
        context.user_data["state"] = "adm_guide_add"
        await query.edit_message_text("নতুন গাইড ক্যাটাগরির নাম লিখুন:", reply_markup=back_to_admin_kb())
        return

    if action == "guide_edit":
        context.user_data["state"] = f"adm_guide_upload:{parts[2]}"
        await query.edit_message_text("টিউটোরিয়াল <b>Video</b> অথবা <b>Text</b> পাঠান:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "user_dir":
        page = int(parts[2]) if len(parts) > 2 else 0
        limit = 10
        offset = page * limit
        users = await db.fetchall("SELECT * FROM users ORDER BY joined_at DESC LIMIT ? OFFSET ?", (limit, offset))
        total_u = (await db.fetchone("SELECT COUNT(*) AS cnt FROM users"))["cnt"]
        lines = [f"👥 <b>User Directory</b> (মোট: {total_u} জন)\n"]
        kb = []
        for u in users:
            b_ic = "🚫" if u.get("is_banned") else "✅"
            lines.append(f"{b_ic} <code>{u['user_id']}</code> | {u['full_name']} | ৳{u['balance']:.1f}")
            kb.append([ikb_btn(f"👁 {u['full_name']} ({u['user_id']})", callback_data=f"adm:view_inbox:{u['user_id']}", style="primary")])
        nav = []
        if page > 0:
            nav.append(ikb_btn("⬅️ Prev", callback_data=f"adm:user_dir:{page-1}", style="primary"))
        if offset + limit < total_u:
            nav.append(ikb_btn("Next ➡️", callback_data=f"adm:user_dir:{page+1}", style="primary"))
        if nav:
            kb.append(nav)
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "view_inbox_ask":
        context.user_data["state"] = "adm_view_inbox_uid"
        await query.edit_message_text("👁 যে ইউজারের ইনবক্স ও লাইভ অ্যাক্টিভিটি দেখতে চান তার <b>UID</b> লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "view_inbox":
        tuid = int(parts[2])
        usr = await db.fetchone("SELECT * FROM users WHERE user_id = ?", (tuid,))
        logs = await db.fetchall("SELECT * FROM activity_logs WHERE user_id = ? ORDER BY id DESC LIMIT 15", (tuid,))
        is_ban = bool(usr and usr.get("is_banned"))
        header = f"👁 <b>User Profile & Activity</b>\n👤 {usr['full_name'] if usr else tuid} (<code>{tuid}</code>)\n💰 Balance: ৳{usr['balance']:.2f} | Status: {'🚫 BANNED' if is_ban else '🟢 Active'}\n\n"
        log_lines = [f"• [{l['created_at'][11:16]}] <b>{l['action_type']}</b>: {l['detail']}" for l in reversed(logs)] or ["কোনো অ্যাক্টিভিটি নেই।"]
        kb = [
            [ikb_btn("👤 Open Telegram Chat", url=f"tg://user?id={tuid}", style="primary")],
            [ikb_btn("📩 Send Message / File", callback_data=f"adm:inbox_direct:{tuid}", style="primary")],
            [ikb_btn("✅ Unban User" if is_ban else "🚫 Ban User", callback_data=f"adm:ban_tog:{tuid}", style="success" if is_ban else "danger")],
            [ikb_btn("🔄 Refresh", callback_data=f"adm:view_inbox:{tuid}", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text(header + "\n".join(log_lines), parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "ban_tog":
        tuid = int(parts[2])
        usr = await db.fetchone("SELECT is_banned FROM users WHERE user_id = ?", (tuid,))
        new_b = 0 if (usr and usr.get("is_banned")) else 1
        await db.execute("UPDATE users SET is_banned = ?, ban_reason = ? WHERE user_id = ?", (new_b, "Admin Action" if new_b else "", tuid))
        invalidate_user_cache(tuid)
        await handle_admin_callback(query, context, f"adm:view_inbox:{tuid}")
        return

    if action == "inbox_direct":
        context.user_data["inbox_target_uid"] = int(parts[2])
        context.user_data["state"] = "adm_inbox_file"
        await query.edit_message_text("এবার ইউজারের ইনবক্সে পাঠানোর জন্য ফাইল, ছবি বা মেসেজ দিন:", reply_markup=back_to_admin_kb())
        return

    if action == "inbox_upload":
        context.user_data["state"] = "adm_inbox_uid"
        await query.edit_message_text("📩 ইউজারের <b>User ID (UID)</b> লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "file_history":
        batches = await db.fetchall("SELECT * FROM batches ORDER BY id DESC LIMIT 15")
        if not batches:
            await query.edit_message_text("📜 কোনো ফাইল হিস্ট্রি নেই।", reply_markup=back_to_admin_kb())
            return
        lines = ["📜 <b>Recent File History</b>\n"] + [
            f"• UID: <code>{b['user_id']}</code> | {b['subcategory_name']} | ✅{b['approved_count']} ❌{b['rejected_count']}"
            for b in batches
        ]
        await query.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "del_user":
        context.user_data["state"] = "adm_del_user"
        await query.edit_message_text("যার ডেটা ডিলিট করতে চান তার <b>UID</b> লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "admins":
        adm_rows = await db.fetchall("SELECT user_id, admin_name FROM admins")
        kb = []
        for a in adm_rows:
            aid = a["user_id"]
            if aid == OWNER_ID:
                kb.append([ikb_btn(f"👑 Owner: {aid}", callback_data="adm:noop", style="primary")])
            else:
                kb.append([ikb_btn(f"🗑 Remove {a.get('admin_name','Admin')} ({aid})", callback_data=f"adm:adm_del:{aid}", style="danger")])
        kb.append([ikb_btn("➕ Add Admin (UID | Name)", callback_data="adm:adm_add", style="success")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("👮 <b>Manage Admins</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "adm_add":
        context.user_data["state"] = "adm_add_admin"
        await query.edit_message_text("নতুন অ্যাডমিনের <code>UID | Name</code> (বা শুধু UID) লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "adm_del":
        target_aid = int(parts[2])
        if target_aid != OWNER_ID:
            await db.execute("DELETE FROM admins WHERE user_id = ?", (target_aid,))
            _ADMINS_CACHE = None
        await handle_admin_callback(query, context, "adm:admins")
        return

    if action == "broadcast":
        context.user_data["state"] = "adm_bc_msg"
        await query.edit_message_text("📢 সব ইউজার ও গ্রুপে পাঠানোর জন্য মেসেজ (বা ছবি/ভিডিও) দিন:", reply_markup=back_to_admin_kb())
        return

    if action == "tx_menu":
        tx_on = (await get_setting("auto_tx_active", "0")) == "1"
        tx_ch = await get_setting("auto_tx_channel", "") or "Not Set"
        kb = [
            [ikb_btn(f"{'🟢 Auto Proof: ON' if tx_on else '🔴 Auto Proof: OFF'}", callback_data="adm:tx_tog", style="success" if tx_on else "danger")],
            [ikb_btn(f"📢 Target Channel: {tx_ch}", callback_data="adm:tx_set_ch", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ]
        await query.edit_message_text("💸 <b>Auto Payment Proof Settings</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "tx_tog":
        cur = await get_setting("auto_tx_active", "0")
        await set_setting("auto_tx_active", "0" if cur == "1" else "1")
        await handle_admin_callback(query, context, "adm:tx_menu")
        return

    if action == "tx_set_ch":
        context.user_data["state"] = "adm_tx_ch"
        await query.edit_message_text("চ্যানেল আইডি (যেমন: <code>-1001234567890</code> বা <code>@channel</code>) লিখুন:", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if action == "color_mgr":
        kb = [[ikb_btn(glabel, callback_data=f"adm:clr_grp:{gkey}", style="primary")] for gkey, (glabel, _) in BTN_COLOR_GROUPS.items()]
        kb.append([ikb_btn("🔄 Reset All Colors to Default", callback_data="adm:clr_reset", style="danger")])
        kb.append([ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")])
        await query.edit_message_text("🎨 <b>Button Color Manager</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "clr_grp":
        gkey = parts[2]
        glabel, items = BTN_COLOR_GROUPS[gkey]
        kb = [[ikb_btn(f"{style_badge(btn_style(bkey))} {blabel}", callback_data=f"adm:clr_pick:{gkey}:{bkey}", style=btn_style(bkey))] for bkey, blabel in items]
        kb.append([ikb_btn("⬅️ Back", callback_data="adm:color_mgr", style="primary")])
        await query.edit_message_text(f"🎨 <b>{glabel}</b>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "clr_pick":
        gkey, bkey = parts[2], parts[3]
        cur_st = btn_style(bkey)
        kb = [
            [
                ikb_btn("🔵 Blue", callback_data=f"adm:clr_set:{gkey}:{bkey}:primary", style="primary"),
                ikb_btn("🟢 Green", callback_data=f"adm:clr_set:{gkey}:{bkey}:success", style="success"),
                ikb_btn("🔴 Red", callback_data=f"adm:clr_set:{gkey}:{bkey}:danger", style="danger"),
                ikb_btn("⚪ Default", callback_data=f"adm:clr_set:{gkey}:{bkey}:default", style="default"),
            ],
            [ikb_btn("⬅️ Back", callback_data=f"adm:clr_grp:{gkey}", style="primary")],
        ]
        await query.edit_message_text(f"🎨 Current: {style_badge(cur_st)} <code>{cur_st}</code>", parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(kb))
        return

    if action == "clr_set":
        gkey, bkey, new_st = parts[2], parts[3], parts[4]
        try:
            custom = json.loads(await get_setting("btn_styles_json", "{}"))
        except Exception:
            custom = {}
        custom[bkey] = new_st
        await set_setting("btn_styles_json", json.dumps(custom, ensure_ascii=False))
        await handle_admin_callback(query, context, f"adm:clr_grp:{gkey}")
        return

    if action == "clr_reset":
        await set_setting("btn_styles_json", "{}")
        await handle_admin_callback(query, context, "adm:color_mgr")
        return

    if action == "edit_support":
        context.user_data["state"] = "adm_edit_support"
        cur_sup = await get_setting("support_link", "")
        await query.edit_message_text(f"বর্তমান লিংক: {cur_sup}\nনতুন লিংক দিন:", reply_markup=back_to_admin_kb())
        return


# ==============================================================================
# MESSAGE & STATE HANDLERS
# ==============================================================================
async def message_handler(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    if update.effective_chat.type in ("group", "supergroup"):
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO bot_groups (chat_id, title, added_at) VALUES (?, ?, ?) ON CONFLICT (chat_id) DO UPDATE SET title = EXCLUDED.title"
            if db.use_pg
            else "INSERT OR REPLACE INTO bot_groups (chat_id, title, added_at) VALUES (?, ?, ?)",
            (update.effective_chat.id, update.effective_chat.title or "Group", now_str),
        )
        return

    uid = update.effective_user.id
    usr = await ensure_user(update)

    if usr.get("is_banned") and not await is_admin(uid):
        await update.message.reply_text(f"🚫 আপনি এই বট থেকে ব্যান হয়েছেন।\nকারণ: {usr.get('ban_reason') or 'Rule Violation'}")
        return

    if await get_setting("bot_active", "1") != "1" and not await is_admin(uid):
        m_txt = await get_setting("msg_maintenance", "🔧 বটের আপডেটের কাজ চলতেছে।")
        await reply_with_optional_photo(update.message, m_txt, "photo_maintenance")
        return

    if not await check_force_join(update, context):
        return

    text = (update.message.text or "").strip()

    if context.user_data.get("active_task") and text:
        if await handle_task_text(update, context, text):
            return

    state = context.user_data.get("state", "")
    if state:
        await handle_stateful_message(update, context, state)
        return

    lbl = await get_main_btn_labels()
    sw = await get_btn_switches()
    notices = await get_btn_notices()

    if text in ("◀️ Work Menu ▸", lbl["work"], "💼 Work", "Work"):
        if not await is_admin(uid) and sw.get("work", 1) == 0:
            await update.message.reply_text(notices.get("work", "⚠️ এই অপশনটি সাময়িকভাবে বন্ধ আছে।"))
            return
        log_activity_bg(uid, "MENU", text)
        await handle_work_menu(update, context)
        return

    if text in ("❌ Cancel", "Cancel"):
        context.user_data.pop("nav", None)
        await update.message.reply_text("Back to main menu.", reply_markup=await main_keyboard(uid))
        return

    cats = await get_active_categories()
    for c in cats:
        btn_lbl = f"{c.get('emoji', '📌')} {c['name']} Work ▸"
        if text == btn_lbl:
            log_activity_bg(uid, "SELECT_CAT", c["name"])
            subs = await get_active_subcategories(c["id"])
            if not subs:
                await update.message.reply_text("❌ এই ক্যাটাগরিতে কোনো কাজ চালু নেই।")
                return
            context.user_data["nav"] = f"cat:{c['id']}"
            await update.message.reply_text(
                f"{c.get('emoji', '📸')} Select {c['name']} work:",
                reply_markup=await work_subcategories_keyboard(c["id"]),
            )
            return

    for c in cats:
        subs = await get_active_subcategories(c["id"])
        for s in subs:
            sub_lbl = f"{s['name']} • ৳{s['rate']:.0f}"
            if text == sub_lbl:
                d_lim = int(s.get("daily_user_limit") or 0)
                if d_lim > 0 and not await is_admin(uid):
                    today_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d")
                    d_cnt = (await db.fetchone(
                        "SELECT COUNT(*) AS c FROM submissions WHERE user_id = ? AND subcategory_id = ? AND created_at LIKE ?",
                        (uid, s["id"], f"{today_str}%"),
                    ))["c"]
                    if d_cnt >= d_lim:
                        await update.message.reply_text(f"❌ আজকে এই কাজের আপনার দৈনিক লিমিট ({d_lim}টি) শেষ হয়েছে!")
                        return

                steps = json.loads(s["steps_json"])
                gen_name, gen_username, n_sid, u_sid, err = await acquire_name_and_username(uid, context.bot)
                if err:
                    await update.message.reply_text(err)
                    return

                gen_password = await get_current_password()
                log_activity_bg(uid, "START_TASK", f"{s['name']} -> @{gen_username}")
                step_hint = f"নিচের <b>{steps[0]['name']}</b> বাটনে চাপ দিন।" if steps else "কাজ শেষ হলে <b>✅ Account Register</b> বাটনে চাপ দিন।"
                info_text = (
                    f"👤 Name:- <code>{gen_name}</code>\n"
                    f"🆔 Username:- <code>{gen_username}</code>\n"
                    f"🔐 Password:- <code>{gen_password}</code>\n\n"
                    f"📱 উপরের টেক্সটে ট্যাপ করে কপি করুন। {c['name']}-এ কাজ করে {step_hint}\n\n"
                    f"💰 Rate: ৳{s['rate']:.0f}"
                )
                info_msg = await update.message.reply_text(info_text, parse_mode=ParseMode.HTML)
                task = {
                    "cat_id": c["id"],
                    "sub_id": s["id"],
                    "sub_name": s["name"],
                    "rate": float(s["rate"]),
                    "steps": steps,
                    "step_idx": 0,
                    "collected": {},
                    "gen_name": gen_name,
                    "gen_username": gen_username,
                    "gen_password": gen_password,
                    "name_stock_id": n_sid,
                    "uname_stock_id": u_sid,
                    "started_at": time.time(),
                    "msg_ids": [update.message.message_id, info_msg.message_id],
                    "awaiting_button": bool(steps),
                    "awaiting_register": not bool(steps),
                }
                context.user_data["active_task"] = task
                ACTIVE_TASKS[uid] = task
                await send_next_step_prompt(update.effective_chat.id, context, task)
                return

    if text.startswith("📁 ") and text.endswith(" Submit ▸"):
        cat_name = text[2:-9].strip()
        cat = await db.fetchone("SELECT * FROM file_submit_categories WHERE name = ? AND is_active = 1", (cat_name,))
        if not cat:
            await update.message.reply_text("❌ এই ক্যাটাগরিটি বর্তমানে বন্ধ আছে।", reply_markup=await main_keyboard(uid))
            return
        context.user_data["state"] = f"user_fsub:{cat['id']}"
        await update.message.reply_text(
            f"📸 <b>Category:</b> {cat['name']}\n"
            f"🕒 <b>আজকের শেষ সময়:</b> {cat['cutoff_time']}\n"
            f"💲 <b>Per Account Rate:</b> {cat['rate']:.0f} ৳ ({cat['usdt_rate']:.4f} USDT)\n\n"
            f"🖍 <b>Required Format:</b>\n<code>{cat['required_format']}</code>\n\n"
            f"<i>উপরের ফরম্যাট অনুযায়ী আপনার .xlsx ফাইলটি এখানে সাবমিট করুন।</i>",
            parse_mode=ParseMode.HTML,
            reply_markup=ReplyKeyboardMarkup([[kb_btn("❌ Cancel", style=btn_style("cancel"))]], resize_keyboard=True),
        )
        return

    btn_map = [
        ((lbl["fsub"], "📁 File Submit", "File Submit"), "fsub", handle_file_submit_menu),
        ((lbl["bal"], "💰 Balance", "Balance"), "bal", handle_balance),
        ((lbl["wd"], "💸 Withdraw", "Withdraw"), "wd", handle_withdraw_start),
    ]
    for triggers, sw_key, fn in btn_map:
        if text in triggers:
            if not await is_admin(uid) and sw.get(sw_key, 1) == 0:
                await update.message.reply_text(notices.get(sw_key, "⚠️ এই অপশনটি সাময়িকভাবে বন্ধ আছে।"))
                return
            log_activity_bg(uid, "MENU", sw_key.upper())
            await fn(update)
            return

    if text in (lbl["ref"], "🎁 My Referral", "My Referral"):
        if not await is_admin(uid) and sw.get("ref", 1) == 0:
            await update.message.reply_text(notices.get("ref", "⚠️ অপশনটি বন্ধ আছে।"))
            return
        log_activity_bg(uid, "MENU", "My Referral")
        await handle_referral(update, context)
    elif text in (lbl["sup"], "🆘 Support", "Support"):
        if not await is_admin(uid) and sw.get("sup", 1) == 0:
            await update.message.reply_text(notices.get("sup", "⚠️ সাপোর্ট সাময়িকভাবে বন্ধ আছে।"))
            return
        log_activity_bg(uid, "MENU", "Support")
        sup = await get_setting("support_link", "https://t.me/Talha_juba098")
        sup_msg = await get_setting("msg_support", "💬 <b>Customer Support</b>")
        await reply_with_optional_photo(
            update.message,
            sup_msg,
            "photo_support",
            reply_markup=InlineKeyboardMarkup([[ikb_btn("📞 Contact Support", url=sup, style=btn_style("inline_support"))]]),
        )
    elif text in (lbl["new"], "🆕 I'm New", "🆕 আমি নতুন", "আমি নতুন"):
        if not await is_admin(uid) and sw.get("new", 1) == 0:
            await update.message.reply_text(notices.get("new", "⚠️ অপশনটি বন্ধ আছে।"))
            return
        log_activity_bg(uid, "MENU", "আমি নতুন")
        await handle_guide_menu(update)
    elif text in (lbl.get("ai", "🤖 AI Assistant"), "🤖 AI Assistant", "AI Assistant"):
        if not await is_admin(uid) and sw.get("ai", 1) == 0:
            await update.message.reply_text(notices.get("ai", "⚠️ AI Assistant সাময়িকভাবে বন্ধ আছে।"))
            return
        context.user_data["state"] = "user_ai_chat"
        await update.message.reply_text(
            "🤖 <b>Groq AI Assistant চালু হয়েছে!</b>\nআপনার যেকোনো প্রশ্ন বা কথা লিখুন—আর অন্য কোনো কাজে যেতে চাইলে নিচের যেকোনো বাটনে চাপ দিন:",
            parse_mode=ParseMode.HTML,
            reply_markup=await main_keyboard(uid),
        )
    elif text == "⚙️ Admin Panel" and await is_admin(uid):
        await admin_cmd(update, context)
    else:
        extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))
        for b in extra_btns:
            if text == b["label"]:
                log_activity_bg(uid, "CUSTOM_BTN", text)
                await update.message.reply_text(b["reply"])
                return
        log_activity_bg(uid, "MESSAGE", text)


async def handle_stateful_message(update: Update, context: ContextTypes.DEFAULT_TYPE, state: str) -> None:
    global _CATS_CACHE, _ADMINS_CACHE
    uid = update.effective_user.id
    msg = update.message
    text = (msg.text or "").strip()

    if text in ("❌ Cancel", "Cancel") and not state.startswith("adm_emsg:"):
        context.user_data.pop("state", None)
        context.user_data.pop("wd_data", None)

        # Keep admin inside Admin Panel and step back to the exact previous page!
        if state.startswith("adm_") and await is_admin(uid):
            await msg.reply_text("🔙 আগের পেজে ফিরে আসা হয়েছে।", reply_markup=await main_keyboard(uid))
            if state.startswith("adm_cont_gen:"):
                _, kind, src_mode = state.split(":", 2)
                if kind == "fb_name":
                    await msg.reply_text("📘 <b>Facebook Name Generator</b>", parse_mode=ParseMode.HTML, reply_markup=build_fb_name_menu_kb(src_mode))
                elif kind in ("ig_name", "ig_both"):
                    await msg.reply_text("📸 <b>Instagram Name Generator</b>", parse_mode=ParseMode.HTML, reply_markup=build_ig_name_menu_kb(src_mode))
                else:
                    await msg.reply_text("🆔 <b>Username Generator</b>", parse_mode=ParseMode.HTML, reply_markup=build_uname_pick_kb())
            elif state in ("adm_2fa_secret", "adm_hm_otp_token"):
                txt, kb = await build_gen_tools_view()
                await msg.reply_text(txt, parse_mode=ParseMode.HTML, reply_markup=kb)
            else:
                await msg.reply_text(
                    "⚙️ <b>Admin Control Panel</b>",
                    parse_mode=ParseMode.HTML,
                    reply_markup=await admin_panel_keyboard(),
                )
            return

        await msg.reply_text("বাতিল করা হয়েছে।", reply_markup=await main_keyboard(uid))
        return

    if state == "user_ai_chat":
        lbl = await get_main_btn_labels()
        extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))
        extra_labels = {b["label"] for b in extra_btns}
        menu_triggers = {
            lbl["work"], lbl["fsub"], lbl["bal"], lbl["wd"], lbl["ref"], lbl["sup"], lbl["new"],
            lbl.get("ai", "🤖 AI Assistant"), "💼 Work", "📁 File Submit", "💰 Balance",
            "💸 Withdraw", "🎁 My Referral", "🆘 Support", "🆕 I'm New", "🆕 আমি নতুন",
            "🤖 AI Assistant", "⚙️ Admin Panel", "◀️ Work Menu ▸"
        } | extra_labels
        if text in menu_triggers:
            context.user_data.pop("state", None)
            await message_handler(update, context)
            return
        wait_m = await msg.reply_text("🤖 চিন্তা করছি...")
        bot_name = context.bot.first_name or "Fast Account Bot"
        u_info = await ensure_user(update)
        u_ctx = f"Name={u_info.get('full_name')}, Balance={u_info.get('balance', 0):.2f} BDT, CompletedJobs={u_info.get('completed_jobs', 0)}"
        hist = context.user_data.get("ai_history", [])
        ans = await ask_groq_ai(text, bot_name, user_ctx=u_ctx, history=hist)
        hist.append({"role": "user", "content": text})
        hist.append({"role": "assistant", "content": ans})
        context.user_data["ai_history"] = hist[-12:]
        await wait_m.edit_text(ans[:4000])
        return

    if state == "wd_account":
        context.user_data["wd_data"]["account"] = text
        context.user_data["state"] = "wd_amount"
        min_w = float(await get_setting("min_withdraw", "50"))
        await msg.reply_text(f"💵 কত টাকা উইথড্র করতে চান লিখুন (সর্বনিম্ন ৳{min_w:.0f}):")
        return

    if state == "wd_amount":
        try:
            amount = float(text)
        except ValueError:
            await msg.reply_text("❌ সঠিক সংখ্যা লিখুন (যেমন: 50):")
            return
        min_w = float(await get_setting("min_withdraw", "50"))
        fee = float(await get_setting("withdraw_fee", "5"))
        invalidate_user_cache(uid)
        u = await ensure_user(update)
        if amount < min_w:
            await msg.reply_text(f"❌ সর্বনিম্ন উইথড্র ৳{min_w:.0f}।")
            return
        if amount > u["balance"]:
            await msg.reply_text(f"❌ আপনার ব্যালেন্সে পর্যাপ্ত টাকা নেই (ব্যালেন্স: ৳{u['balance']:.2f})।")
            return
        net = max(0.0, amount - fee)
        wd_data = context.user_data.pop("wd_data")
        context.user_data.pop("state", None)

        await db.execute("UPDATE users SET balance = balance - ?, pending_withdraw = pending_withdraw + ? WHERE user_id = ?", (amount, amount, uid))
        invalidate_user_cache(uid)
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        wd_id = await db.execute_insert_returning_id(
            "INSERT INTO withdrawals (user_id, method, account_number, requested_amount, fee, net_amount, status, created_at) VALUES (?, ?, ?, ?, ?, ?, 'pending', ?)",
            (uid, wd_data["method"], wd_data["account"], amount, fee, net, now_str),
        )
        log_activity_bg(uid, "WITHDRAW", f"#WD-{wd_id} ৳{amount} via {wd_data['method']}")
        await msg.reply_text(
            f"✅ <b>উইথড্র রিকোয়েস্ট সম্পন্ন!</b> \n"
            f"• মেথড: {wd_data['method']}\n• অ্যাকাউন্ট: <code>{wd_data['account']}</code>\n"
            f"• রিকোয়েস্ট: ৳{amount:.2f} | ফি: ৳{fee:.2f}\n• <b>আপনি পাবেন: ৳{net:.2f}</b>",
            parse_mode=ParseMode.HTML,
        )
        adm_kb = InlineKeyboardMarkup([[
            ikb_btn("✅ Paid", callback_data=f"wd_adm:paid:{wd_id}", style="success"),
            ikb_btn("❌ Reject & Refund", callback_data=f"wd_adm:reject:{wd_id}", style="danger"),
        ]])
        for adm_id in await get_all_admin_ids():
            try:
                await context.bot.send_message(
                    chat_id=adm_id,
                    text=f"💸 <b>নতুন উইথড্র রিকোয়েস্ট!</b>\n👤 {update.effective_user.full_name} (<code>{uid}</code>)\n💳 {wd_data['method']}: <code>{wd_data['account']}</code>\n📊 ৳{amount:.2f} - ৳{fee:.2f} = <b>৳{net:.2f}</b>",
                    parse_mode=ParseMode.HTML,
                    reply_markup=adm_kb,
                )
            except Exception:
                pass
        return

    if state.startswith("user_fsub:"):
        cat_id = int(state.split(":", 1)[1])
        cat = await db.fetchone("SELECT * FROM file_submit_categories WHERE id = ?", (cat_id,))
        if not cat:
            context.user_data.pop("state", None)
            await msg.reply_text("❌ ক্যাটাগরি পাওয়া যায়নি।", reply_markup=await main_keyboard(uid))
            return
        fname = (msg.document.file_name or "").lower() if msg.document else ""
        if not msg.document or not fname.endswith(".xlsx"):
            await msg.reply_text("❌ অনুগ্রহ করে সঠিক ফরম্যাটের একটি <b>.xlsx</b> এক্সেল ফাইল পাঠান অথবা ❌ Cancel চাপুন।", parse_mode=ParseMode.HTML)
            return

        scan_msg = await msg.reply_text(f"🔄 Scanning your file for Category: <code>{cat['name']}</code>...", parse_mode=ParseMode.HTML)
        tg_file = await msg.document.get_file()
        bio = io.BytesIO()
        await tg_file.download_to_memory(out=bio)
        bio.seek(0)

        parsed_rows, err_reason = parse_and_validate_fsub_excel(bio, cat["required_format"])
        if err_reason:
            await scan_msg.edit_text(err_reason, parse_mode=ParseMode.HTML)
            return

        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        fsub_id = await db.execute_insert_returning_id(
            "INSERT INTO file_submissions (user_id, category_id, category_name, rate, total_rows, file_id, file_name, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, 'pending', ?)",
            (uid, cat["id"], cat["name"], float(cat["rate"]), len(parsed_rows), msg.document.file_id, msg.document.file_name or "file.xlsx", now_str),
        )
        for ident, raw_line in parsed_rows:
            await db.execute(
                "INSERT INTO file_submit_rows (fsub_id, user_id, category_id, category_name, rate, identifier, raw_line, status, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, 'pending', ?)",
                (fsub_id, uid, cat["id"], cat["name"], float(cat["rate"]), ident, raw_line, now_str),
            )

        log_activity_bg(uid, "FILE_SUBMIT", f"{cat['name']}: {len(parsed_rows)} rows")
        context.user_data.pop("state", None)

        await scan_msg.edit_text(
            f"✅ <b>File Submission Report</b> ✅\n\n"
            f"📁 <b>Category:</b> {cat['name']}\n"
            f"📊 <b>Total Accounts Found:</b> {len(parsed_rows)}\n\n"
            f"💰 রিপোর্ট আসলে শীঘ্রই ব্যালেন্স আপনার একাউন্টে যোগ হয়ে যাবে।",
            parse_mode=ParseMode.HTML,
        )
        await msg.reply_text("📋 ফাইলটি অ্যাডমিন রিভিউয়ের জন্য পাঠানো হয়েছে।", reply_markup=await main_keyboard(uid))

        recv_kb = InlineKeyboardMarkup([[ikb_btn("📥 Receive File", callback_data=f"adm:fsub_recv:{fsub_id}", style="primary")]])
        for adm_id in await get_all_admin_ids():
            try:
                await context.bot.send_document(
                    chat_id=adm_id,
                    document=msg.document.file_id,
                    caption=f"📁 <b>New File Submit</b>\n👤 {update.effective_user.full_name} (<code>{uid}</code>)\n📂 <b>{cat['name']}</b> | মোট: <b>{len(parsed_rows)}টি</b>",
                    parse_mode=ParseMode.HTML,
                    reply_markup=recv_kb,
                )
            except Exception:
                pass
        return

    if not await is_admin(uid):
        context.user_data.pop("state", None)
        return

    # --- Admin Continuous & Stateful Handlers ---
    if state.startswith("adm_cont_gen:"):
        _, kind, src_mode = state.split(":", 2)
        await send_admin_gen_item_message(msg, uid, kind, src_mode, include_kb=False)
        return

    if state == "adm_2fa_secret":
        otp, rem, err = await fetch_2fa_code(text)
        if otp:
            sent = await msg.reply_text("⏳ 2FA লোড হচ্ছে...")
            key = await start_live_updater(context.bot, "2fa", text.strip(), msg.chat_id, sent.message_id)
            await sent.edit_text(
                build_live_2fa_text(text.strip(), otp, rem, live_on=True),
                parse_mode=ParseMode.HTML,
                reply_markup=build_live_2fa_kb(key, otp, live_on=True),
            )
        else:
            await msg.reply_text(f"❌ {err}")
        return

    if state == "adm_hm_otp_token":
        wait_m = await msg.reply_text("⏳ মেইল ইনবক্স চেক করা হচ্ছে...")
        res = await fetch_hotmail_otp_details(text, retries=1)
        key = await start_live_updater(context.bot, "mail", text.strip(), msg.chat_id, wait_m.message_id)
        await wait_m.edit_text(
            build_live_mail_text(res, live_on=True),
            parse_mode=ParseMode.HTML,
            reply_markup=build_live_mail_kb(key, res.get("code"), live_on=True),
        )
        return

    if state.startswith("adm_easy_batch_input:"):
        bid = int(state.split(":")[1])
        context.user_data.pop("state", None)
        approved_set = await _extract_approved_set(msg, text)
        await process_easy_work_report(msg, context, bid, approved_set)
        return

    if state.startswith("adm_easy_fsub_input:"):
        fsid = int(state.split(":")[1])
        context.user_data.pop("state", None)
        approved_set = await _extract_approved_set(msg, text)
        await process_easy_fsub_report(msg, context, fsid, approved_set)
        return

    if state in ("adm_chk_fb", "adm_chk_ig"):
        context.user_data.pop("state", None)
        lines: List[str] = []
        if msg.document:
            tg_file = await msg.document.get_file()
            bio = io.BytesIO()
            await tg_file.download_to_memory(out=bio)
            lines = [x.strip() for x in bio.getvalue().decode("utf-8", errors="ignore").splitlines() if x.strip()]
        else:
            lines = [x.strip() for x in text.splitlines() if x.strip()]

        if not lines:
            await msg.reply_text("❌ কোনো আইডি/ইউজারনেম পাওয়া যায়নি।", reply_markup=back_to_admin_kb())
            return

        wait_m = await msg.reply_text(f"🔍 {len(lines)}টি আইডি চেক করা হচ্ছে...")
        is_fb = state == "adm_chk_fb"
        tasks = [check_fb_account_live(x) if is_fb else check_ig_account_live(x) for x in lines[:30]]
        results = await asyncio.gather(*tasks)
        out_lines = [f"🔍 <b>Live Account Check Result ({len(results)}টি):</b>\n"]
        for status_lbl, ident in results:
            out_lines.append(f"• <code>{ident}</code> → {status_lbl}")
        await wait_m.edit_text("\n".join(out_lines), parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_up_stock:"):
        stype = state.split(":")[1]
        context.user_data.pop("state", None)
        if msg.document:
            tg_file = await msg.document.get_file()
            bio = io.BytesIO()
            await tg_file.download_to_memory(out=bio)
            lines = [x.strip() for x in bio.getvalue().decode("utf-8", errors="ignore").splitlines() if x.strip()]
        else:
            lines = [x.strip() for x in text.splitlines() if x.strip()]

        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        added = 0
        for ln in lines:
            if stype == "name":
                await db.execute("INSERT INTO name_stock (full_name, status, created_at) VALUES (?, 'available', ?)", (ln, now_str))
                added += 1
            elif stype == "uname":
                await db.execute(
                    "INSERT INTO username_stock (username, status, created_at) VALUES (?, 'available', ?) ON CONFLICT DO NOTHING"
                    if db.use_pg
                    else "INSERT OR IGNORE INTO username_stock (username, status, created_at) VALUES (?, 'available', ?)",
                    (ln.lstrip("@"), now_str),
                )
                added += 1
            elif stype == "hotmail" and "|" in ln:
                em = ln.split("|")[0].strip()
                mtype = detect_mail_type(ln)
                await db.execute("INSERT INTO hotmail_stock (email, mail_type, raw_token, status, created_at) VALUES (?, ?, ?, 'available', ?)", (em, mtype, ln, now_str))
                added += 1
        await msg.reply_text(f"✅ সফলভাবে <b>{added}টি</b> আইটেম স্টকে যুক্ত হয়েছে!", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_task_timeout":
        await set_setting("task_timeout_minutes", str(int(float(text))))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ Task Reset Timer আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_bot_autoclose":
        val = "" if text.lower() == "off" else text
        await set_setting("bot_auto_close_at", val)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ Global Auto-Close Timer: {val or 'OFF'}", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sw_notice:"):
        k = state.split(":")[1]
        notices = await get_btn_notices()
        notices[k] = text
        await set_setting("btn_notices_json", json.dumps(notices, ensure_ascii=False))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ অফ-নোটিশ আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_view_inbox_uid":
        if not text.isdigit():
            await msg.reply_text("❌ সঠিক UID দিন।")
            return
        tuid = int(text)
        context.user_data.pop("state", None)
        usr = await db.fetchone("SELECT * FROM users WHERE user_id = ?", (tuid,))
        logs = await db.fetchall("SELECT * FROM activity_logs WHERE user_id = ? ORDER BY id DESC LIMIT 15", (tuid,))
        header = f"👁 <b>User Inbox & Activity</b>\n👤 {usr['full_name'] if usr else tuid} (<code>{tuid}</code>)\n\n"
        log_lines = [f"• [{l['created_at'][11:16]}] <b>{l['action_type']}</b>: {l['detail']}" for l in reversed(logs)] or ["কোনো অ্যাক্টিভিটি নেই।"]
        kb = InlineKeyboardMarkup([
            [ikb_btn("👤 Open Telegram Chat", url=f"tg://user?id={tuid}", style="primary")],
            [ikb_btn("📩 Send Message / File", callback_data=f"adm:inbox_direct:{tuid}", style="primary")],
            [ikb_btn("⬅️ Back to Admin Panel", callback_data="adm:home", style="primary")],
        ])
        await msg.reply_text(header + "\n".join(log_lines), parse_mode=ParseMode.HTML, reply_markup=kb)
        return

    if state == "adm_bc_msg":
        context.user_data["bc_msg_id"] = msg.message_id
        context.user_data["bc_chat_id"] = msg.chat_id
        context.user_data["state"] = "adm_bc_btn"
        await msg.reply_text("🔗 বাটন দিতে চাইলে <code>Button Text | https://example.com</code> লিখুন, নাহলে <code>skip</code> লিখুন:", parse_mode=ParseMode.HTML)
        return

    if state == "adm_bc_btn":
        bc_msg_id = context.user_data.pop("bc_msg_id")
        bc_chat_id = context.user_data.pop("bc_chat_id")
        context.user_data.pop("state", None)
        kb = None
        if text.lower() != "skip" and "|" in text:
            b_lbl, b_url = [x.strip() for x in text.split("|", 1)]
            kb = InlineKeyboardMarkup([[ikb_btn(b_lbl, url=b_url, style="primary")]])
        users = await db.fetchall("SELECT user_id FROM users")
        groups = await db.fetchall("SELECT chat_id FROM bot_groups")
        targets = [u["user_id"] for u in users] + [g["chat_id"] for g in groups]
        sent = 0
        for tid in targets:
            try:
                await context.bot.copy_message(chat_id=tid, from_chat_id=bc_chat_id, message_id=bc_msg_id, reply_markup=kb)
                sent += 1
            except Exception:
                pass
        await msg.reply_text(f"📢 ব্রডকাস্ট সম্পন্ন! পাঠানো হয়েছে: <b>{sent}টি</b> চ্যাট/গ্রুপে।", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state == "adm_tx_ch":
        await set_setting("auto_tx_channel", text)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ টার্গেট চ্যানেল সেভ হয়েছে: {text}", reply_markup=back_to_admin_kb())
        return

    if state == "adm_fjoin_add" or state.startswith("adm_fjoin_edit:"):
        p = [x.strip() for x in text.split("|")]
        if len(p) < 2:
            await msg.reply_text("❌ ফরম্যাট: <code>@channel | https://t.me/link | Button Name</code>", parse_mode=ParseMode.HTML)
            return
        entry = {"channel": p[0], "link": p[1], "label": p[2] if len(p) >= 3 else f"Join {p[0]}"}
        channels = await get_force_join_channels()
        if state == "adm_fjoin_add":
            channels.append(entry)
        else:
            idx = int(state.split(":")[1])
            if 0 <= idx < len(channels):
                channels[idx] = entry
        await set_setting("force_join_channels_json", json.dumps(channels, ensure_ascii=False))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ Force Join চ্যানেল আপডেট হয়েছে!", reply_markup=back_to_admin_kb())
        return

    if state == "adm_upload_report":
        if not msg.document or not (msg.document.file_name or "").lower().endswith(".xlsx"):
            await msg.reply_text("❌ ভ্যালিড `.xlsx` ফাইল পাঠান।")
            return
        tg_file = await msg.document.get_file()
        bio = io.BytesIO()
        await tg_file.download_to_memory(out=bio)
        bio.seek(0)
        await process_admin_report_excel(msg, context, bio)
        context.user_data.pop("state", None)
        return

    if state == "adm_inbox_uid":
        if not text.isdigit():
            await msg.reply_text("❌ সঠিক UID দিন।")
            return
        context.user_data["inbox_target_uid"] = int(text)
        context.user_data["state"] = "adm_inbox_file"
        await msg.reply_text("এবার পাঠানোর জন্য ফাইল, ছবি বা মেসেজ দিন:")
        return

    if state == "adm_inbox_file":
        target_uid = context.user_data.pop("inbox_target_uid")
        context.user_data.pop("state", None)
        try:
            await msg.copy(chat_id=target_uid)
            await msg.reply_text(f"✅ UID <code>{target_uid}</code>-এ পাঠানো হয়েছে!", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        except Exception as e:
            await msg.reply_text(f"❌ পাঠানো যায়নি: {e}", reply_markup=back_to_admin_kb())
        return

    if state == "adm_add_cat":
        emoji, cname = [x.strip() for x in text.split("|", 1)] if "|" in text else ("📌", text)
        await db.execute("INSERT INTO categories (name, emoji, is_active) VALUES (?, ?, 1)", (cname, emoji))
        _CATS_CACHE = None
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ ক্যাটাগরি <b>{emoji} {cname}</b> যুক্ত হয়েছে।", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_cat_ren:"):
        cid = int(state.split(":")[1])
        if "|" in text:
            em, cname = [x.strip() for x in text.split("|", 1)]
            await db.execute("UPDATE categories SET name = ?, emoji = ? WHERE id = ?", (cname, em, cid))
        else:
            await db.execute("UPDATE categories SET name = ? WHERE id = ?", (text, cid))
        _CATS_CACHE = None
        context.user_data.pop("state", None)
        await msg.reply_text("✅ ক্যাটাগরি আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_add_sub:"):
        cat_id = int(state.split(":")[1])
        sname, srate_str = [x.strip() for x in text.split("|", 1)]
        default_steps = [{"name": "Submit Details", "prompt": "কাজের তথ্য দিন:", "validator": "text"}]
        await db.execute(
            "INSERT INTO subcategories (category_id, name, rate, steps_json, is_active) VALUES (?, ?, ?, ?, 1)",
            (cat_id, sname, float(srate_str), json.dumps(default_steps, ensure_ascii=False)),
        )
        _SUBS_CACHE.pop(cat_id, None)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ সাব-ক্যাটাগরি <b>{sname}</b> যুক্ত হয়েছে।", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sub_ren:"):
        sub_id = int(state.split(":")[1])
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET name = ? WHERE id = ?", (text, sub_id))
        if sub:
            _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ নাম আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sub_rate:"):
        sub_id = int(state.split(":")[1])
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET rate = ? WHERE id = ?", (float(text), sub_id))
        if sub:
            _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ রেট আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sub_lim:"):
        sub_id = int(state.split(":")[1])
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET max_total_limit = ? WHERE id = ?", (int(float(text)), sub_id))
        if sub:
            _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ টোটাল লিমিট সেভ হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sub_dlim:"):
        sub_id = int(state.split(":")[1])
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET daily_user_limit = ? WHERE id = ?", (int(float(text)), sub_id))
        if sub:
            _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ ডেইলি ইউজার লিমিট সেভ হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_sub_ac:"):
        sub_id = int(state.split(":")[1])
        val = "" if text.lower() == "off" else text
        sub = await db.fetchone("SELECT category_id FROM subcategories WHERE id = ?", (sub_id,))
        await db.execute("UPDATE subcategories SET auto_close_at = ? WHERE id = ?", (val, sub_id))
        if sub:
            _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ Auto-Close Time: {val or 'OFF'}", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_step_add:"):
        _, sub_id_str, vtype, mtype = state.split(":", 3)
        sub_id = int(sub_id_str)
        parts = [x.strip() for x in text.split("|", 1)]
        bname = parts[0]
        bprompt = parts[1] if len(parts) > 1 else f"{bname} দিন:"
        sub = await db.fetchone("SELECT category_id, steps_json FROM subcategories WHERE id = ?", (sub_id,))
        steps = json.loads(sub["steps_json"])
        steps.append({"name": bname, "prompt": bprompt, "validator": vtype, "mail_type": mtype})
        await db.execute("UPDATE subcategories SET steps_json = ? WHERE id = ?", (json.dumps(steps, ensure_ascii=False), sub_id))
        _SUBS_CACHE.pop(sub["category_id"], None)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ নতুন স্টেপ <b>{bname}</b> ({vtype}) যুক্ত হয়েছে।", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_min_wd":
        await set_setting("min_withdraw", str(float(text)))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ Minimum Withdraw আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_wd_fee":
        await set_setting("withdraw_fee", str(float(text)))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ Withdraw Fee আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_usdt_rate":
        await set_setting("usdt_rate", str(float(text)))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ USDT Rate আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_ref_bonus":
        await set_setting("referral_bonus", str(float(text)))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ Referral Bonus আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_edit_user_bal":
        p = [x.strip() for x in text.split("|")]
        tuid, amt = int(p[0]), float(p[1])
        await db.execute("UPDATE users SET balance = balance + ? WHERE user_id = ?", (amt, tuid))
        invalidate_user_cache(tuid)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ UID {tuid}-এর ব্যালেন্সে {amt:+.2f} আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_pwd_prefix":
        await set_setting("password_prefix", text)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ নতুন পাসওয়ার্ড: <code>{await get_current_password()}</code>", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state == "adm_set_pwd_time":
        await set_setting("password_reset_time", text)
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ রিসেট টাইম আপডেট হয়েছে ({text})।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_btn_add":
        p = [x.strip() for x in text.split("|", 1)]
        extra_btns = json.loads(await get_setting("extra_buttons_json", "[]"))
        extra_btns.append({"label": p[0], "reply": p[1]})
        await set_setting("extra_buttons_json", json.dumps(extra_btns, ensure_ascii=False))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ নতুন বাটন যুক্ত হয়েছে!", reply_markup=back_to_admin_kb())
        return

    if state == "adm_guide_add":
        await db.execute("INSERT INTO guide_categories (name, guide_text, video_file_id, is_active) VALUES (?, ?, '', 1)", (text, "গাইডলাইন"))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ গাইড ক্যাটাগরি যুক্ত হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_guide_upload:"):
        gid = int(state.split(":")[1])
        if msg.video:
            await db.execute("UPDATE guide_categories SET video_file_id = ?, guide_text = ? WHERE id = ?", (msg.video.file_id, msg.caption or "", gid))
        else:
            await db.execute("UPDATE guide_categories SET guide_text = ? WHERE id = ?", (text, gid))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ গাইড আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_fsub_add":
        await db.execute(
            "INSERT INTO file_submit_categories (name, cutoff_time, rate, usdt_rate, required_format, report_col, is_active) VALUES (?, '10:00 PM', 5.0, 0.0394, 'Uid pas cookies', 'UID', 1)",
            (text,),
        )
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ File Submit ক্যাটাগরি <b>{text}</b> যুক্ত হয়েছে।", parse_mode=ParseMode.HTML, reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_fsub_edit:"):
        _, cid_str, field = state.split(":", 2)
        cid = int(cid_str)
        val: Any = float(text) if field in ("rate", "usdt_rate") else text
        await db.execute(f"UPDATE file_submit_categories SET {field} = ? WHERE id = ?", (val, cid))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ আপডেট হয়েছে!", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_fsub_report:"):
        cid = int(state.split(":", 1)[1])
        if not msg.document or not (msg.document.file_name or "").lower().endswith(".xlsx"):
            await msg.reply_text("❌ ভ্যালিড `.xlsx` ফাইল পাঠান।")
            return
        tg_file = await msg.document.get_file()
        bio = io.BytesIO()
        await tg_file.download_to_memory(out=bio)
        bio.seek(0)
        await process_admin_fsub_report_excel(msg, context, bio, cid)
        context.user_data.pop("state", None)
        return

    if state == "adm_del_user":
        tuid = int(text)
        for tbl in ("activity_logs", "submissions", "withdrawals", "file_submissions", "file_submit_rows", "users"):
            await db.execute(f"DELETE FROM {tbl} WHERE user_id = ?", (tuid,))
        invalidate_user_cache(tuid)
        context.user_data.pop("state", None)
        await msg.reply_text(f"🗑 UID {tuid}-এর সব ডেটা মুছে ফেলা হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state == "adm_add_admin":
        p = [x.strip() for x in text.split("|", 1)]
        aid = int(p[0])
        aname = p[1] if len(p) > 1 else "Admin"
        now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
        await db.execute(
            "INSERT INTO admins (user_id, admin_name, added_by, created_at) VALUES (?, ?, ?, ?) ON CONFLICT (user_id) DO UPDATE SET admin_name = EXCLUDED.admin_name"
            if db.use_pg
            else "INSERT OR REPLACE INTO admins (user_id, admin_name, added_by, created_at) VALUES (?, ?, ?, ?)",
            (aid, aname, uid, now_str),
        )
        _ADMINS_CACHE = None
        context.user_data.pop("state", None)
        await msg.reply_text(f"✅ {aname} ({aid}) কে অ্যাডমিন করা হয়েছে।", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_mphoto:"):
        skey = state.split(":", 1)[1]
        if not msg.photo:
            await msg.reply_text("❌ সরাসরি ফটো (Photo) পাঠান।")
            return
        _, _, pkey = MSG_SLOTS[skey]
        await set_setting(pkey, msg.photo[-1].file_id)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ ফটো সেট হয়েছে!", reply_markup=InlineKeyboardMarkup([[ikb_btn("⬅️ Back", callback_data=f"adm:mslot:{skey}", style="primary")]]))
        return

    if state.startswith("adm_emsg:"):
        mkey = state.split(":", 1)[1]
        new_txt = (msg.caption or text).strip()
        if new_txt:
            await set_setting(mkey, new_txt)
        if msg.photo:
            for _, mk, pk in MSG_SLOTS.values():
                if mk == mkey:
                    await set_setting(pk, msg.photo[-1].file_id)
                    break
        context.user_data.pop("state", None)
        await msg.reply_text("✅ মেসেজ আপডেট হয়েছে!", reply_markup=back_to_admin_kb())
        return

    if state.startswith("adm_mbtn_edit:"):
        bkey = state.split(":", 1)[1]
        lbls = await get_main_btn_labels()
        lbls[bkey] = text
        await set_setting("main_btns_json", json.dumps(lbls, ensure_ascii=False))
        context.user_data.pop("state", None)
        await msg.reply_text("✅ বাটনের নাম আপডেট হয়েছে!", reply_markup=back_to_admin_kb())
        return

    if state == "adm_edit_support":
        await set_setting("support_link", text)
        context.user_data.pop("state", None)
        await msg.reply_text("✅ সাপোর্ট লিংক আপডেট হয়েছে।", reply_markup=back_to_admin_kb())
        return


# ==============================================================================
# EASY REPORT & COLORED EXCEL REPORT PROCESSORS
# ==============================================================================
async def _extract_approved_set(msg, text: str) -> set:
    if text.lower() == "all":
        return {"__ALL__"}
    if text.lower() == "none":
        return set()
    items = set()
    if msg.document:
        tg_file = await msg.document.get_file()
        bio = io.BytesIO()
        await tg_file.download_to_memory(out=bio)
        bio.seek(0)
        fn = (msg.document.file_name or "").lower()
        if fn.endswith(".xlsx"):
            wb = openpyxl.load_workbook(bio, data_only=True)
            ws = wb.active
            for r in ws.iter_rows(values_only=True):
                for c in r:
                    if c:
                        items.add(str(c).strip().lower())
        else:
            for ln in bio.getvalue().decode("utf-8", errors="ignore").splitlines():
                if ln.strip():
                    items.add(ln.strip().lower())
    else:
        for ln in text.splitlines():
            for tok in ln.replace(",", " ").split():
                if tok.strip():
                    items.add(tok.strip().lower())
    return items


async def process_easy_work_report(msg, context: ContextTypes.DEFAULT_TYPE, batch_id: int, approved_set: set) -> None:
    batch = await db.fetchone("SELECT * FROM batches WHERE id = ?", (batch_id,))
    subs = await db.fetchall("SELECT * FROM submissions WHERE batch_id = ? ORDER BY id ASC", (batch_id,))
    if not batch or not subs:
        await msg.reply_text("❌ ব্যাচের কোনো ডাটা পাওয়া যায়নি।", reply_markup=back_to_admin_kb())
        return

    tuid = batch["user_id"]
    ref_bonus = float(await get_setting("referral_bonus", "3"))
    green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Batch_{batch_id}"
    ws.append(["SL", "Submission_ID", "Username", "Status"])

    app_cnt, rej_cnt, earned = 0, 0, 0.0
    is_all = "__ALL__" in approved_set

    for idx, s in enumerate(subs, start=1):
        uname_low = (s["gen_username"] or "").strip().lower()
        sid_str = str(s["id"])
        is_ok = is_all or (uname_low in approved_set) or (sid_str in approved_set)

        r_idx = idx + 1
        ws.cell(row=r_idx, column=1, value=idx)
        ws.cell(row=r_idx, column=2, value=s["id"])
        c_un = ws.cell(row=r_idx, column=3, value=s["gen_username"])
        c_st = ws.cell(row=r_idx, column=4, value="APPROVED" if is_ok else "REJECTED")

        if is_ok:
            c_un.fill = green_fill
            c_st.fill = green_fill
            rate = float(s["rate"])
            await db.execute("UPDATE submissions SET status = 'approved' WHERE id = ?", (s["id"],))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, completed_jobs = completed_jobs + 1 WHERE user_id = ?",
                (rate, rate, tuid),
            )
            app_cnt += 1
            earned += rate
        else:
            c_un.fill = red_fill
            c_st.fill = red_fill
            await db.execute("UPDATE submissions SET status = 'rejected' WHERE id = ?", (s["id"],))
            await db.execute("UPDATE users SET rejected_jobs = rejected_jobs + 1 WHERE user_id = ?", (tuid,))
            rej_cnt += 1

    invalidate_user_cache(tuid)
    if app_cnt > 0:
        usr = await db.fetchone("SELECT referred_by, referral_paid FROM users WHERE user_id = ?", (tuid,))
        if usr and usr.get("referred_by") and not usr.get("referral_paid"):
            ref_id = usr["referred_by"]
            await db.execute("UPDATE users SET referral_paid = 1 WHERE user_id = ?", (tuid,))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, referral_earnings = referral_earnings + ? WHERE user_id = ?",
                (ref_bonus, ref_bonus, ref_bonus, ref_id),
            )
            invalidate_user_cache(ref_id)
            try:
                await context.bot.send_message(chat_id=ref_id, text=f"🎉 অভিনন্দন! আপনার রেফার করা ইউজারের প্রথম কাজ অ্যাপ্রুভ হওয়ায় <b>৳{ref_bonus:.0f}</b> বোনাস যোগ হয়েছে!", parse_mode=ParseMode.HTML)
            except Exception:
                pass

    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    await db.execute(
        "UPDATE batches SET approved_count = ?, rejected_count = ?, status = 'reported', reported_at = ? WHERE id = ?",
        (app_cnt, rej_cnt, now_str, batch_id),
    )

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)

    try:
        await context.bot.send_message(
            chat_id=tuid,
            text=(
                f"📊 <b>আপনার কাজের রিপোর্ট এসেছে! (#Batch_{batch_id})</b>\n\n"
                f"📂 কাজ: <b>{batch['subcategory_name']}</b>\n"
                f"📦 মোট জমাকৃত: <b>{len(subs)}টি</b>\n"
                f"✅ অ্যাপ্রুভ (সবুজ): <b>{app_cnt}টি</b>\n"
                f"❌ রিজেক্ট/নষ্ট (লাল): <b>{rej_cnt}টি</b>\n"
                f"💰 ব্যালেন্সে যোগ হয়েছে: <b>৳{earned:.2f}</b>"
            ),
            parse_mode=ParseMode.HTML,
        )
        await context.bot.send_document(chat_id=tuid, document=bio, filename=f"Report_Batch_{batch_id}.xlsx", caption="📁 আপনার কালারফুল রিপোর্ট ফাইল।")
    except Exception:
        pass

    await msg.reply_text(
        f"✅ <b>Easy Work Report সম্পন্ন!</b>\n✅ অ্যাপ্রুভ: {app_cnt}টি (৳{earned:.2f})\n❌ রিজেক্ট: {rej_cnt}টি",
        parse_mode=ParseMode.HTML,
        reply_markup=back_to_admin_kb(),
    )


async def process_easy_fsub_report(msg, context: ContextTypes.DEFAULT_TYPE, fsub_id: int, approved_set: set) -> None:
    fs = await db.fetchone("SELECT * FROM file_submissions WHERE id = ?", (fsub_id,))
    rows = await db.fetchall("SELECT * FROM file_submit_rows WHERE fsub_id = ? ORDER BY id ASC", (fsub_id,))
    if not fs or not rows:
        await msg.reply_text("❌ ডাটা পাওয়া যায়নি।", reply_markup=back_to_admin_kb())
        return

    tuid = fs["user_id"]
    ref_bonus = float(await get_setting("referral_bonus", "3"))
    green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["UID / Email", "Status"])

    app_cnt, rej_cnt, earned = 0, 0, 0.0
    is_all = "__ALL__" in approved_set

    for idx, r in enumerate(rows, start=2):
        ident_low = (r["identifier"] or "").strip().lower()
        is_ok = is_all or (ident_low in approved_set)
        c1 = ws.cell(row=idx, column=1, value=r["identifier"])
        c2 = ws.cell(row=idx, column=2, value="OK" if is_ok else "BACK")
        if is_ok:
            c1.fill = green_fill
            c2.fill = green_fill
            rate = float(r["rate"])
            await db.execute("UPDATE file_submit_rows SET status = 'approved' WHERE id = ?", (r["id"],))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, completed_jobs = completed_jobs + 1 WHERE user_id = ?",
                (rate, rate, tuid),
            )
            app_cnt += 1
            earned += rate
        else:
            c1.fill = red_fill
            c2.fill = red_fill
            await db.execute("UPDATE file_submit_rows SET status = 'rejected' WHERE id = ?", (r["id"],))
            await db.execute("UPDATE users SET rejected_jobs = rejected_jobs + 1 WHERE user_id = ?", (tuid,))
            rej_cnt += 1

    await db.execute("UPDATE file_submissions SET status = 'reported' WHERE id = ?", (fsub_id,))
    invalidate_user_cache(tuid)

    if app_cnt > 0:
        usr = await db.fetchone("SELECT referred_by, referral_paid FROM users WHERE user_id = ?", (tuid,))
        if usr and usr.get("referred_by") and not usr.get("referral_paid"):
            ref_id = usr["referred_by"]
            await db.execute("UPDATE users SET referral_paid = 1 WHERE user_id = ?", (tuid,))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, referral_earnings = referral_earnings + ? WHERE user_id = ?",
                (ref_bonus, ref_bonus, ref_bonus, ref_id),
            )
            invalidate_user_cache(ref_id)

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    try:
        await context.bot.send_message(
            chat_id=tuid,
            text=(
                f"🗓 <b>আপনার {fs['category_name']} ফাইলের রিপোর্ট এসেছে! (#File_{fsub_id})</b>\n\n"
                f"📦 মোট জমাকৃত: <b>{len(rows)}টি</b>\n"
                f"✅ Ok ID (সবুজ): <b>{app_cnt}টি</b>\n"
                f"❌ Back ID (লাল): <b>{rej_cnt}টি</b>\n"
                f"💰 ব্যালেন্সে যোগ হয়েছে: <b>৳{earned:.2f}</b>"
            ),
            parse_mode=ParseMode.HTML,
        )
        await context.bot.send_document(chat_id=tuid, document=bio, filename=f"Report_File_{fsub_id}.xlsx")
    except Exception:
        pass

    await msg.reply_text(
        f"✅ <b>File Submit রিপোর্ট সম্পন্ন!</b>\n✅ Ok: {app_cnt}টি (৳{earned:.2f})\n❌ Back: {rej_cnt}টি",
        parse_mode=ParseMode.HTML,
        reply_markup=back_to_admin_kb(),
    )


async def process_admin_report_excel(msg, context: ContextTypes.DEFAULT_TYPE, bio: io.BytesIO) -> None:
    wb = openpyxl.load_workbook(bio)
    ws = wb.active

    headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    if "Submission_ID" not in headers:
        await msg.reply_text("❌ এই এক্সেল ফাইলে `Submission_ID` কলাম পাওয়া যায়নি!", reply_markup=back_to_admin_kb())
        return

    sub_id_col = headers.index("Submission_ID") + 1
    status_col = headers.index("Status") + 1 if "Status" in headers else len(headers)

    user_summary: Dict[int, Dict[str, Any]] = {}
    batch_stats: Dict[int, Dict[str, int]] = {}
    ref_bonus = float(await get_setting("referral_bonus", "3"))

    for row_idx in range(2, ws.max_row + 1):
        sub_val = ws.cell(row=row_idx, column=sub_id_col).value
        if not sub_val or not str(sub_val).isdigit():
            continue
        sub_id = int(sub_val)
        sub = await db.fetchone("SELECT * FROM submissions WHERE id = ?", (sub_id,))
        if not sub or sub["status"] in ("approved", "rejected"):
            continue

        color = classify_excel_color(ws.cell(row=row_idx, column=status_col))
        if not color:
            for c_idx in range(1, len(headers) + 1):
                color = classify_excel_color(ws.cell(row=row_idx, column=c_idx))
                if color:
                    break
        if not color:
            continue

        tuid = sub["user_id"]
        if tuid not in user_summary:
            user_summary[tuid] = {"approved": 0, "rejected": 0, "earned": 0.0}
        bid = sub.get("batch_id")
        if bid and bid not in batch_stats:
            batch_stats[bid] = {"approved": 0, "rejected": 0}

        if color == "green":
            rate = float(sub["rate"])
            await db.execute("UPDATE submissions SET status = 'approved' WHERE id = ?", (sub_id,))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, completed_jobs = completed_jobs + 1 WHERE user_id = ?",
                (rate, rate, tuid),
            )
            invalidate_user_cache(tuid)
            user_summary[tuid]["approved"] += 1
            user_summary[tuid]["earned"] += rate
            if bid:
                batch_stats[bid]["approved"] += 1

            usr = await db.fetchone("SELECT referred_by, referral_paid FROM users WHERE user_id = ?", (tuid,))
            if usr and usr.get("referred_by") and not usr.get("referral_paid"):
                ref_id = usr["referred_by"]
                await db.execute("UPDATE users SET referral_paid = 1 WHERE user_id = ?", (tuid,))
                await db.execute(
                    "UPDATE users SET balance = balance + ?, total_income = total_income + ?, referral_earnings = referral_earnings + ? WHERE user_id = ?",
                    (ref_bonus, ref_bonus, ref_bonus, ref_id),
                )
                invalidate_user_cache(ref_id)
                try:
                    await context.bot.send_message(
                        chat_id=ref_id,
                        text=f"🎉 অভিনন্দন! আপনার রেফার করা ইউজারের প্রথম কাজ অ্যাপ্রুভ হওয়ায় আপনার ব্যালেন্সে <b>৳{ref_bonus:.0f}</b> বোনাস যোগ হয়েছে!",
                        parse_mode=ParseMode.HTML,
                    )
                except Exception:
                    pass

        elif color == "red":
            await db.execute("UPDATE submissions SET status = 'rejected' WHERE id = ?", (sub_id,))
            await db.execute("UPDATE users SET rejected_jobs = rejected_jobs + 1 WHERE user_id = ?", (tuid,))
            invalidate_user_cache(tuid)
            user_summary[tuid]["rejected"] += 1
            if bid:
                batch_stats[bid]["rejected"] += 1

    now_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d %H:%M:%S")
    for bid, st in batch_stats.items():
        await db.execute(
            "UPDATE batches SET approved_count = approved_count + ?, rejected_count = rejected_count + ?, status = 'reported', reported_at = ? WHERE id = ?",
            (st["approved"], st["rejected"], now_str, bid),
        )

    total_app = sum(v["approved"] for v in user_summary.values())
    total_rej = sum(v["rejected"] for v in user_summary.values())
    for tuid, v in user_summary.items():
        try:
            await context.bot.send_message(
                chat_id=tuid,
                text=(
                    "📊 <b>কাজের রিপোর্ট প্রকাশিত হয়েছে!</b>\n\n"
                    f"✅ অ্যাপ্রুভ: <b>{v['approved']}টি</b>\n"
                    f"❌ রিজেক্ট: <b>{v['rejected']}টি</b>\n"
                    f"💰 ব্যালেন্সে যোগ হয়েছে: <b>৳{v['earned']:.2f}</b>"
                ),
                parse_mode=ParseMode.HTML,
            )
        except Exception:
            pass

    await msg.reply_text(
        f"✅ <b>রিপোর্ট প্রসেস সম্পন্ন!</b>\n• মোট অ্যাপ্রুভ (সবুজ): {total_app}টি\n• মোট রিজেক্ট (লাল): {total_rej}টি",
        parse_mode=ParseMode.HTML,
        reply_markup=back_to_admin_kb(),
    )


async def process_admin_fsub_report_excel(msg, context: ContextTypes.DEFAULT_TYPE, bio: io.BytesIO, cat_id: int) -> None:
    cat = await db.fetchone("SELECT * FROM file_submit_categories WHERE id = ?", (cat_id,))
    if not cat:
        await msg.reply_text("❌ ক্যাটাগরি পাওয়া যায়নি।", reply_markup=back_to_admin_kb())
        return

    wb = openpyxl.load_workbook(bio)
    ws = wb.active
    col_header = cat["report_col"] or "UID"
    first_val = str(ws.cell(row=1, column=1).value or "").strip().lower()
    start_row = 2 if first_val in ("uid", "username", "id", "sl") else 1

    user_results: Dict[int, Dict[str, Any]] = {}
    ref_bonus = float(await get_setting("referral_bonus", "3"))
    today_str = datetime.datetime.now(BD_TZ).strftime("%Y-%m-%d")

    for r_idx in range(start_row, ws.max_row + 1):
        cell = ws.cell(row=r_idx, column=1)
        ident = str(cell.value or "").strip()
        if not ident:
            continue
        color = classify_excel_color(cell)
        if not color:
            continue

        row_rec = await db.fetchone(
            "SELECT * FROM file_submit_rows WHERE category_id = ? AND identifier = ? AND status IN ('pending', 'received') ORDER BY id DESC LIMIT 1",
            (cat_id, ident),
        )
        if not row_rec:
            continue

        tuid = row_rec["user_id"]
        if tuid not in user_results:
            user_results[tuid] = {"ok": 0, "back": 0, "earned": 0.0, "items": []}

        if color == "green":
            rate = float(row_rec["rate"])
            await db.execute("UPDATE file_submit_rows SET status = 'approved' WHERE id = ?", (row_rec["id"],))
            await db.execute(
                "UPDATE users SET balance = balance + ?, total_income = total_income + ?, completed_jobs = completed_jobs + 1 WHERE user_id = ?",
                (rate, rate, tuid),
            )
            invalidate_user_cache(tuid)
            user_results[tuid]["ok"] += 1
            user_results[tuid]["earned"] += rate
            user_results[tuid]["items"].append((ident, "green"))

            usr = await db.fetchone("SELECT referred_by, referral_paid FROM users WHERE user_id = ?", (tuid,))
            if usr and usr.get("referred_by") and not usr.get("referral_paid"):
                ref_id = usr["referred_by"]
                await db.execute("UPDATE users SET referral_paid = 1 WHERE user_id = ?", (tuid,))
                await db.execute(
                    "UPDATE users SET balance = balance + ?, total_income = total_income + ?, referral_earnings = referral_earnings + ? WHERE user_id = ?",
                    (ref_bonus, ref_bonus, ref_bonus, ref_id),
                )
                invalidate_user_cache(ref_id)
                try:
                    await context.bot.send_message(
                        chat_id=ref_id,
                        text=f"🎉 অভিনন্দন! আপনার রেফার করা ইউজারের প্রথম কাজ অ্যাপ্রুভ হওয়ায় আপনার ব্যালেন্সে <b>৳{ref_bonus:.0f}</b> বোনাস যোগ হয়েছে!",
                        parse_mode=ParseMode.HTML,
                    )
                except Exception:
                    pass
        elif color == "red":
            await db.execute("UPDATE file_submit_rows SET status = 'rejected' WHERE id = ?", (row_rec["id"],))
            await db.execute("UPDATE users SET rejected_jobs = rejected_jobs + 1 WHERE user_id = ?", (tuid,))
            invalidate_user_cache(tuid)
            user_results[tuid]["back"] += 1
            user_results[tuid]["items"].append((ident, "red"))

    green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    total_ok, total_back = 0, 0
    for tuid, res in user_results.items():
        total_ok += res["ok"]
        total_back += res["back"]
        u_wb = openpyxl.Workbook()
        u_ws = u_wb.active
        u_ws.title = f"Report {today_str}"
        u_ws.append([col_header])
        for idx, (ident, clr) in enumerate(res["items"], start=2):
            c = u_ws.cell(row=idx, column=1, value=ident)
            c.fill = green_fill if clr == "green" else red_fill
        u_ws.column_dimensions["A"].width = 25
        u_bio = io.BytesIO()
        u_wb.save(u_bio)
        u_bio.seek(0)

        try:
            await context.bot.send_message(
                chat_id=tuid,
                text=(
                    f"🗓 <b>আপনার {cat['name']} ক্যাটাগরির ({today_str}) রিপোর্ট এসেছে!</b>\n\n"
                    f"✅ <b>Ok ID:</b> {res['ok']} টি\n"
                    f"❌ <b>Back ID:</b> {res['back']} টি\n"
                    f"💲 <b>Balance অ্যাড হয়েছে:</b> {res['earned']:.0f} ৳"
                ),
                parse_mode=ParseMode.HTML,
            )
            await context.bot.send_document(
                chat_id=tuid,
                document=u_bio,
                filename=f"Report_{cat['name']}_{today_str}.xlsx",
                caption="📁 আপনার বিস্তারিত কালারফুল রিপোর্ট ফাইলটি চেক করুন।",
            )
        except Exception:
            pass

    await msg.reply_text(
        f"✅ <b>File Submit রিপোর্ট প্রসেস সম্পন্ন!</b>\n• মোট Ok ID (সবুজ): {total_ok} টি\n• মোট Back ID (লাল): {total_back} টি",
        parse_mode=ParseMode.HTML,
        reply_markup=back_to_admin_kb(),
    )


# ==============================================================================
# WEBHOOK / POLLING + KEEP-ALIVE SERVER
# ==============================================================================
async def health_handler(request):
    return web.Response(text="Bot is running!", status=200)


async def run_bot() -> None:
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN environment variable is missing!")

    await db.init()
    await warm_caches()

    application = Application.builder().token(BOT_TOKEN).concurrent_updates(True).build()
    application.add_handler(CommandHandler("start", start_cmd))
    application.add_handler(CommandHandler("admin", admin_cmd))
    application.add_handler(CallbackQueryHandler(callback_router))
    application.add_handler(MessageHandler(filters.ALL & ~filters.COMMAND, message_handler))

    web_app = web.Application()
    web_app.router.add_get("/", health_handler)
    web_app.router.add_get("/health", health_handler)

    async with application:
        await application.initialize()

        if WEBHOOK_BASE:
            async def telegram_webhook(request):
                try:
                    data = await request.json()
                    upd = Update.de_json(data, application.bot)
                    await application.update_queue.put(upd)
                except Exception as e:
                    logger.error(f"Webhook parse error: {e}")
                return web.Response(text="OK", status=200)

            web_app.router.add_post("/webhook", telegram_webhook)

        runner = web.AppRunner(web_app)
        await runner.setup()
        site = web.TCPSite(runner, "0.0.0.0", PORT)
        await site.start()
        logger.info(f"Web server started on port {PORT}")

        await application.start()
        asyncio.create_task(background_scheduler(application))

        if WEBHOOK_BASE:
            wh_url = f"{WEBHOOK_BASE}/webhook"
            await application.bot.set_webhook(url=wh_url, drop_pending_updates=True)
            logger.info(f"Webhook active at {wh_url}")
        else:
            await application.bot.delete_webhook(drop_pending_updates=True)
            await application.updater.start_polling(drop_pending_updates=True)
            logger.info("Polling active...")

        try:
            while True:
                await asyncio.sleep(3600)
        finally:
            if _HTTP_SESSION and not _HTTP_SESSION.closed:
                await _HTTP_SESSION.close()
            if not WEBHOOK_BASE and application.updater:
                await application.updater.stop()
            await application.stop()
            await runner.cleanup()
            await db.close()


if __name__ == "__main__":
    asyncio.run(run_bot())
