"""
VirtualSMS Telegram Bot — KENGAYTIRILGAN VERSIYA
- UZS valyutasi
- To'lov tizimi (chek orqali)
- Foyiz (markup) tizimi
- Excel eksport
- SQLite ma'lumotlar bazasi
- ✅ YANGI: Majburiy obuna (public/private/invite link kanallar)
- ✅ YANGI: Referal tizim + sozlamalari
- ✅ YANGI: Konkurs (giveaway) tizimi
- ✅ YANGI: Admin boshqaruvi + rollar tizimi
- ✅ YANGI: Kengaytirilgan admin panel
"""

import io
import json
import logging
import os
import random
import sqlite3
import string
from datetime import datetime, timedelta
from typing import Optional

import aiohttp
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from telegram import (
    Update, InlineKeyboardButton, InlineKeyboardMarkup,
    ReplyKeyboardMarkup, InputFile, ChatInviteLink,
)
from telegram.ext import (
    Application, CommandHandler, CallbackQueryHandler,
    MessageHandler, ContextTypes, filters,
)
from telegram.constants import ParseMode
from telegram.error import TelegramError

# ══════════════════════════════════════════════════════════════
# SOZLAMALAR
# ══════════════════════════════════════════════════════════════
BOT_TOKEN    = os.getenv("BOT_TOKEN",    "8576475300:AAEce4fW-9fjEV_G34bLqL4Jg0dFQOub9wM")
HERO_API_KEY = os.getenv("HERO_API_KEY", "Af989b936A04284233f41527b7b22880")
ADMIN_IDS    = list(map(int, os.getenv("ADMIN_IDS", "6894243805").split(",")))
HERO_BASE    = "https://hero-sms.com/stubs/handler_api.php"
DB_FILE      = "herosms_bot.db"

logging.basicConfig(format="%(asctime)s | %(levelname)s | %(message)s", level=logging.INFO)
logger = logging.getLogger(__name__)

# ══════════════════════════════════════════════════════════════
# VALYUTA — UZS
# ══════════════════════════════════════════════════════════════
def fmt(amount: float) -> str:
    return f"{amount:,.0f} so'm"

def usd_to_uzs(usd: float) -> float:
    rate = float(get_setting("usd_rate", "12800"))
    return round(usd * rate)

def uzs_to_usd(uzs: float) -> float:
    rate = float(get_setting("usd_rate", "12800"))
    return round(uzs / rate, 6)

# ══════════════════════════════════════════════════════════════
# MA'LUMOTLAR BAZASI
# ══════════════════════════════════════════════════════════════
def db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id           INTEGER PRIMARY KEY,
            username     TEXT    DEFAULT '',
            first_name   TEXT    DEFAULT '',
            last_name    TEXT    DEFAULT '',
            phone        TEXT    DEFAULT '',
            balance_uzs  REAL    DEFAULT 0,
            total_topup  REAL    DEFAULT 0,
            total_spent  REAL    DEFAULT 0,
            orders_count INTEGER DEFAULT 0,
            is_banned    INTEGER DEFAULT 0,
            referral_code TEXT   DEFAULT '',
            referred_by   INTEGER DEFAULT 0,
            referral_count INTEGER DEFAULT 0,
            referral_earned REAL DEFAULT 0,
            created_at   INTEGER DEFAULT (strftime('%s','now')),
            last_seen    INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS topups (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id     INTEGER NOT NULL,
            amount_uzs  REAL    NOT NULL,
            status      TEXT    DEFAULT 'pending',
            note        TEXT    DEFAULT '',
            admin_note  TEXT    DEFAULT '',
            reviewed_by INTEGER DEFAULT 0,
            created_at  INTEGER DEFAULT (strftime('%s','now')),
            updated_at  INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS orders (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id       INTEGER NOT NULL,
            activation_id TEXT    NOT NULL,
            service_code  TEXT    NOT NULL,
            service_name  TEXT    DEFAULT '',
            country_id    INTEGER NOT NULL,
            country_name  TEXT    DEFAULT '',
            phone_number  TEXT    NOT NULL,
            hero_cost_usd REAL    DEFAULT 0,
            sell_price_uzs REAL   NOT NULL,
            profit_uzs    REAL    DEFAULT 0,
            markup_pct    REAL    DEFAULT 0,
            sms_code      TEXT    DEFAULT '',
            sms_text      TEXT    DEFAULT '',
            status        TEXT    DEFAULT 'active',
            created_at    INTEGER DEFAULT (strftime('%s','now')),
            updated_at    INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS settings (
            key   TEXT PRIMARY KEY,
            value TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS sub_channels (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            channel_id TEXT NOT NULL,
            title      TEXT DEFAULT '',
            type       TEXT DEFAULT 'public',
            invite_link TEXT DEFAULT '',
            is_active  INTEGER DEFAULT 1,
            created_at INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS admins (
            user_id    INTEGER PRIMARY KEY,
            username   TEXT DEFAULT '',
            first_name TEXT DEFAULT '',
            role       TEXT DEFAULT 'moderator',
            can_topup  INTEGER DEFAULT 1,
            can_ban    INTEGER DEFAULT 0,
            can_broadcast INTEGER DEFAULT 0,
            can_settings  INTEGER DEFAULT 0,
            can_excel     INTEGER DEFAULT 0,
            added_by   INTEGER DEFAULT 0,
            created_at INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS contests (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            title       TEXT NOT NULL,
            description TEXT DEFAULT '',
            prize       TEXT DEFAULT '',
            prize_uzs   REAL DEFAULT 0,
            winner_count INTEGER DEFAULT 1,
            status      TEXT DEFAULT 'active',
            join_count  INTEGER DEFAULT 0,
            end_time    INTEGER DEFAULT 0,
            created_by  INTEGER DEFAULT 0,
            created_at  INTEGER DEFAULT (strftime('%s','now'))
        );
        CREATE TABLE IF NOT EXISTS contest_members (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            contest_id INTEGER NOT NULL,
            user_id    INTEGER NOT NULL,
            joined_at  INTEGER DEFAULT (strftime('%s','now')),
            UNIQUE(contest_id, user_id)
        );

        INSERT OR IGNORE INTO settings VALUES ('markup_pct',  '30');
        INSERT OR IGNORE INTO settings VALUES ('usd_rate',    '12800');
        INSERT OR IGNORE INTO settings VALUES ('min_topup',   '5000');
        INSERT OR IGNORE INTO settings VALUES ('payment_info', '');
        INSERT OR IGNORE INTO settings VALUES ('bot_name',    'VirtualSMS Bot');
        INSERT OR IGNORE INTO settings VALUES ('welcome_msg', '');
        INSERT OR IGNORE INTO settings VALUES ('referral_enabled', '1');
        INSERT OR IGNORE INTO settings VALUES ('referral_bonus_inviter', '5000');
        INSERT OR IGNORE INTO settings VALUES ('referral_bonus_invited', '2000');
        INSERT OR IGNORE INTO settings VALUES ('sub_required', '0');
        """)

def get_setting(key: str, default: str = "") -> str:
    with db() as c:
        row = c.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row and row["value"] else default

def set_setting(key: str, value: str):
    with db() as c:
        c.execute("INSERT OR REPLACE INTO settings VALUES (?,?)", (key, value))

def gen_referral_code(user_id: int) -> str:
    chars = string.ascii_uppercase + string.digits
    suffix = ''.join(random.choices(chars, k=5))
    return f"REF{user_id}{suffix}"

def ensure_user(user_id: int, username: str, first_name: str, last_name: str = "", ref_code: str = ""):
    with db() as c:
        existing = c.execute("SELECT id, referral_code FROM users WHERE id=?", (user_id,)).fetchone()
        if not existing:
            new_ref = gen_referral_code(user_id)
            c.execute(
                "INSERT OR IGNORE INTO users(id,username,first_name,last_name,referral_code) VALUES(?,?,?,?,?)",
                (user_id, username or "", first_name or "", last_name or "", new_ref)
            )
            # Referal bonusi
            if ref_code and get_setting("referral_enabled", "1") == "1":
                inviter = c.execute("SELECT id FROM users WHERE referral_code=?", (ref_code,)).fetchone()
                if inviter and inviter["id"] != user_id:
                    bonus_inviter = float(get_setting("referral_bonus_inviter", "5000"))
                    bonus_invited = float(get_setting("referral_bonus_invited", "2000"))
                    c.execute("UPDATE users SET referred_by=? WHERE id=?", (inviter["id"], user_id))
                    c.execute("UPDATE users SET balance_uzs=balance_uzs+?, referral_count=referral_count+1, referral_earned=referral_earned+? WHERE id=?",
                              (bonus_inviter, bonus_inviter, inviter["id"]))
                    c.execute("UPDATE users SET balance_uzs=balance_uzs+? WHERE id=?", (bonus_invited, user_id))
        c.execute(
            "UPDATE users SET username=?, first_name=?, last_name=?, last_seen=strftime('%s','now') WHERE id=?",
            (username or "", first_name or "", last_name or "", user_id)
        )

def get_user(user_id: int) -> Optional[sqlite3.Row]:
    with db() as c:
        return c.execute("SELECT * FROM users WHERE id=?", (user_id,)).fetchone()

def get_balance(user_id: int) -> float:
    u = get_user(user_id)
    return u["balance_uzs"] if u else 0.0

def add_balance(user_id: int, amount_uzs: float):
    with db() as c:
        c.execute(
            "UPDATE users SET balance_uzs=balance_uzs+?, total_topup=total_topup+? WHERE id=?",
            (amount_uzs, amount_uzs, user_id)
        )

def deduct_balance(user_id: int, amount_uzs: float) -> bool:
    with db() as c:
        row = c.execute("SELECT balance_uzs FROM users WHERE id=?", (user_id,)).fetchone()
        if not row or row["balance_uzs"] < amount_uzs:
            return False
        c.execute(
            "UPDATE users SET balance_uzs=balance_uzs-?, total_spent=total_spent+?, "
            "orders_count=orders_count+? WHERE id=?",
            (amount_uzs, amount_uzs, 1, user_id)
        )
        return True

def refund_balance(user_id: int, amount_uzs: float):
    with db() as c:
        c.execute(
            "UPDATE users SET balance_uzs=balance_uzs+?, total_spent=total_spent-?, "
            "orders_count=orders_count-1 WHERE id=?",
            (amount_uzs, amount_uzs, user_id)
        )

def ts(ts_val: int) -> str:
    try:
        return datetime.fromtimestamp(ts_val).strftime("%d.%m.%Y %H:%M")
    except:
        return "—"

def is_admin(uid: int) -> bool:
    if uid in ADMIN_IDS:
        return True
    with db() as c:
        row = c.execute("SELECT user_id FROM admins WHERE user_id=?", (uid,)).fetchone()
        return row is not None

def is_superadmin(uid: int) -> bool:
    return uid in ADMIN_IDS

def get_admin_info(uid: int) -> Optional[sqlite3.Row]:
    with db() as c:
        return c.execute("SELECT * FROM admins WHERE user_id=?", (uid,)).fetchone()

def admin_can(uid: int, perm: str) -> bool:
    if is_superadmin(uid):
        return True
    info = get_admin_info(uid)
    if not info:
        return False
    return bool(info[perm])

# ══════════════════════════════════════════════════════════════
# MAJBURIY OBUNA TEKSHIRUVI
# ══════════════════════════════════════════════════════════════
async def check_subscriptions(bot, user_id: int) -> list:
    """Foydalanuvchi obuna bo'lmagan kanallar ro'yxatini qaytaradi"""
    if get_setting("sub_required", "0") != "1":
        return []
    with db() as c:
        channels = c.execute("SELECT * FROM sub_channels WHERE is_active=1").fetchall()
    not_subbed = []
    for ch in channels:
        try:
            member = await bot.get_chat_member(ch["channel_id"], user_id)
            if member.status in ("left", "kicked"):
                not_subbed.append(ch)
        except Exception as e:
            logger.warning(f"Subscription check error for {ch['channel_id']}: {e}")
    return not_subbed

def sub_check_kb(not_subbed: list):
    kb = []
    for ch in not_subbed:
        title = ch["title"] or ch["channel_id"]
        link = ch["invite_link"] if ch["invite_link"] else f"https://t.me/{ch['channel_id'].lstrip('@')}"
        kb.append([InlineKeyboardButton(f"📢 {title}", url=link)])
    kb.append([InlineKeyboardButton("✅ Tekshirish", callback_data="check_sub")])
    return InlineKeyboardMarkup(kb)

# ══════════════════════════════════════════════════════════════
# HERO-SMS API
# ══════════════════════════════════════════════════════════════
async def api_get(action: str, **params) -> str:
    p = {"action": action, "api_key": HERO_API_KEY, **params}
    try:
        async with aiohttp.ClientSession() as s:
            async with s.get(HERO_BASE, params=p, timeout=aiohttp.ClientTimeout(total=20)) as r:
                return (await r.text()).strip()
    except Exception as e:
        logger.error(f"API xatosi [{action}]: {e}")
        return "ERROR_NETWORK"

async def hero_buy(service: str, country: int) -> dict:
    result = await api_get("getNumberV2", service=service, country=country)
    try:
        data = json.loads(result)
        if "activationId" in data:
            return {"ok": True, "data": data}
        title = data.get("title", data.get("details", result))
        return {"ok": False, "error": title}
    except:
        return {"ok": False, "error": result}

async def hero_check(act_id: str) -> str:
    return await api_get("getStatus", id=act_id)

async def hero_set(act_id: str, status: int) -> str:
    return await api_get("setStatus", id=act_id, status=status)

async def hero_balance_usd() -> Optional[float]:
    r = await api_get("getBalance")
    if r.startswith("ACCESS_BALANCE:"):
        try:
            return float(r.split(":")[1])
        except:
            pass
    return None

async def hero_price_usd(service: str, country: int) -> Optional[float]:
    r = await api_get("getPrices", service=service, country=country)
    try:
        data = json.loads(r)
        if isinstance(data, list):
            for item in data:
                if isinstance(item, dict):
                    for k, v in item.items():
                        if isinstance(v, dict) and "cost" in v:
                            return float(v["cost"])
        elif isinstance(data, dict):
            for k, v in data.items():
                if isinstance(v, dict) and "cost" in v:
                    return float(v["cost"])
    except:
        pass
    return None

# ══════════════════════════════════════════════════════════════
# FOYIZ HISOBLASH
# ══════════════════════════════════════════════════════════════
def calc_sell_price(hero_usd: float) -> float:
    rate   = float(get_setting("usd_rate",   "12800"))
    markup = float(get_setting("markup_pct", "30"))
    base_uzs = hero_usd * rate
    sell_uzs = base_uzs * (1 + markup / 100)
    return round(sell_uzs / 100) * 100

def calc_profit(sell_uzs: float, hero_usd: float) -> float:
    rate = float(get_setting("usd_rate", "12800"))
    return sell_uzs - (hero_usd * rate)

# ══════════════════════════════════════════════════════════════
# XIZMATLAR VA MAMLAKATLAR
# ══════════════════════════════════════════════════════════════
SERVICES = [
    ("📱 Telegram","tg"),   ("💬 WhatsApp","wa"),   ("📸 Instagram","ig"),
    ("👤 Facebook","fb"),   ("🔵 VKontakte","vk"),  ("📧 Google","go"),
    ("🎵 TikTok","tt"),     ("🐦 Twitter/X","tw"),  ("🎮 Steam","st"),
    ("📦 Amazon","am"),     ("🚗 Uber","ub"),        ("🔴 YouTube","yt"),
    ("🎯 Yandex","ya"),     ("💼 LinkedIn","li"),   ("🛍 AliExpress","al"),
    ("🏦 PayPal","pp"),
]
COUNTRIES = [
    ("🇷🇺 Rossiya",0),      ("🇺🇿 O'zbekiston",115), ("🇰🇿 Qozog'iston",2),
    ("🇺🇦 Ukraina",1),      ("🇺🇸 AQSh",187),         ("🇬🇧 Britaniya",16),
    ("🇩🇪 Germaniya",43),   ("🇵🇱 Polsha",15),         ("🇮🇳 Hindiston",22),
    ("🇵🇭 Filippin",6),     ("🇮🇩 Indoneziya",37),     ("🇧🇷 Braziliya",73),
    ("🇨🇳 Xitoy",62),       ("🇻🇳 Vyetnam",10),        ("🇲🇽 Meksika",54),
    ("🇹🇷 Turkiya",52),
]
SVC = {s[1]: s[0] for s in SERVICES}
CTR = {c[1]: c[0] for c in COUNTRIES}

ERROR_MSG = {
    "NO_BALANCE":    "💸 Tizim hisobida mablag' yetarli emas. Adminga murojaat qiling.",
    "NO_NUMBERS":    "😕 Bu xizmat/mamlakat uchun raqamlar mavjud emas. Boshqasini tanlang.",
    "BAD_SERVICE":   "❌ Xizmat kodi noto'g'ri.",
    "BAD_KEY":       "🔑 API kalit xato. Adminga murojaat qiling.",
    "CHANNELS_LIMIT":"⛔ Bir vaqtdagi maksimal aktivatsiyalar chegarasi.",
    "ERROR_NETWORK": "🌐 Tarmoq xatosi. Qayta urinib ko'ring.",
    "WRONG_MAX_PRICE":"💰 Narx chegarasi noto'g'ri.",
}

# ══════════════════════════════════════════════════════════════
# KLAVIATURALAR
# ══════════════════════════════════════════════════════════════
def main_kb(admin: bool = False):
    rows = [
        ["🛒 Raqam sotib olish", "📋 Faol raqamlarim"],
        ["💰 Hisobim",           "💳 Hisob to'ldirish"],
        ["👥 Referal",           "🏆 Konkurslar"],
        ["📜 Tarix",             "ℹ️ Yordam"],
    ]
    if admin:
        rows.append(["⚙️ Admin panel"])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

def cancel_kb():
    return ReplyKeyboardMarkup([["❌ Bekor qilish"]], resize_keyboard=True)

def svc_kb(page: int = 0):
    per = 8; start = page * per; items = SERVICES[start:start+per]
    kb = []
    for i in range(0, len(items), 2):
        row = [InlineKeyboardButton(items[i][0], callback_data=f"svc:{items[i][1]}")]
        if i+1 < len(items):
            row.append(InlineKeyboardButton(items[i+1][0], callback_data=f"svc:{items[i+1][1]}"))
        kb.append(row)
    nav = []
    if page > 0:           nav.append(InlineKeyboardButton("⬅️ Oldingi", callback_data=f"svc_pg:{page-1}"))
    if start+per < len(SERVICES): nav.append(InlineKeyboardButton("Keyingi ➡️", callback_data=f"svc_pg:{page+1}"))
    if nav: kb.append(nav)
    return InlineKeyboardMarkup(kb)

def ctr_kb(service: str, page: int = 0):
    per = 8; start = page * per; items = COUNTRIES[start:start+per]
    kb = []
    for i in range(0, len(items), 2):
        row = [InlineKeyboardButton(items[i][0], callback_data=f"ctr:{service}:{items[i][1]}")]
        if i+1 < len(items):
            row.append(InlineKeyboardButton(items[i+1][0], callback_data=f"ctr:{service}:{items[i+1][1]}"))
        kb.append(row)
    nav = []
    if page > 0:           nav.append(InlineKeyboardButton("⬅️", callback_data=f"ctr_pg:{service}:{page-1}"))
    if start+per < len(COUNTRIES): nav.append(InlineKeyboardButton("➡️", callback_data=f"ctr_pg:{service}:{page+1}"))
    if nav: kb.append(nav)
    kb.append([InlineKeyboardButton("🔙 Xizmatlarga", callback_data="buy")])
    return InlineKeyboardMarkup(kb)

def act_kb(act_id: str, can_resend: bool = True):
    rows = [[InlineKeyboardButton("🔄 SMS tekshirish", callback_data=f"chk:{act_id}")]]
    if can_resend:
        rows.append([InlineKeyboardButton("📨 Qayta SMS so'rash", callback_data=f"resend:{act_id}")])
    rows += [
        [InlineKeyboardButton("✅ Tasdiqlash (tugallash)", callback_data=f"done:{act_id}")],
        [InlineKeyboardButton("❌ Bekor qilish (qaytarish)", callback_data=f"cncl:{act_id}")],
    ]
    return InlineKeyboardMarkup(rows)

def admin_kb():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📊 Statistika",          callback_data="adm:stats"),
         InlineKeyboardButton("🌐 Hero balansi",        callback_data="adm:herobal")],
        [InlineKeyboardButton("💹 Foyiz sozlash",       callback_data="adm:markup"),
         InlineKeyboardButton("💱 USD kurs",            callback_data="adm:rate")],
        [InlineKeyboardButton("💳 To'lov rekviziti",    callback_data="adm:payinfo"),
         InlineKeyboardButton("💰 Min to'lov",          callback_data="adm:mintopup")],
        [InlineKeyboardButton("📥 Kutayotgan to'lovlar",callback_data="adm:pending")],
        [InlineKeyboardButton("👥 Foydalanuvchilar",    callback_data="adm:users")],
        [InlineKeyboardButton("📢 Obuna kanallari",     callback_data="adm:sub_list"),
         InlineKeyboardButton("🔗 Referal sozlama",     callback_data="adm:ref_settings")],
        [InlineKeyboardButton("🏆 Konkurslar",          callback_data="adm:contests"),
         InlineKeyboardButton("👮 Adminlar",            callback_data="adm:admins")],
        [InlineKeyboardButton("📊 Excel: Barchasi",     callback_data="adm:xl:all"),
         InlineKeyboardButton("📊 Excel: To'lovlar",    callback_data="adm:xl:topups")],
        [InlineKeyboardButton("📊 Excel: Buyurtmalar",  callback_data="adm:xl:orders"),
         InlineKeyboardButton("📊 Excel: Foydalanuvchi",callback_data="adm:xl:users")],
    ])

# ══════════════════════════════════════════════════════════════
# EXCEL EKSPORT
# ══════════════════════════════════════════════════════════════
HDR_FILL   = PatternFill("solid", fgColor="1F4E79")
ALT_FILL   = PatternFill("solid", fgColor="D9E1F2")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
HDR_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
DATA_FONT  = Font(name="Calibri", size=10)
BOLD_FONT  = Font(name="Calibri", bold=True, size=10)
CENTER     = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT       = Alignment(horizontal="left",   vertical="center", wrap_text=True)
thin       = Side(style="thin", color="B8CCE4")
BORDER     = Border(left=thin, right=thin, top=thin, bottom=thin)

def _hdr(ws, row: int, cols: list):
    for i, title in enumerate(cols, 1):
        c = ws.cell(row=row, column=i, value=title)
        c.font = HDR_FONT; c.fill = HDR_FILL
        c.alignment = CENTER; c.border = BORDER

def _row(ws, row: int, vals: list, bold=False):
    fill = ALT_FILL if row % 2 == 0 else WHITE_FILL
    for i, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = BOLD_FONT if bold else DATA_FONT
        c.fill = fill; c.border = BORDER
        c.alignment = LEFT

def _autofit(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 8), 40)

def _sheet_summary(wb):
    ws = wb.active
    ws.title = "📈 Umumiy"
    ws.sheet_view.showGridLines = False

    with db() as c:
        tu   = c.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        to   = c.execute("SELECT COUNT(*) FROM orders").fetchone()[0]
        tf   = c.execute("SELECT COUNT(*) FROM orders WHERE status='finished'").fetchone()[0]
        rev  = c.execute("SELECT COALESCE(SUM(sell_price_uzs),0) FROM orders WHERE status!='cancelled'").fetchone()[0]
        prof = c.execute("SELECT COALESCE(SUM(profit_uzs),0) FROM orders WHERE status!='cancelled'").fetchone()[0]
        appr = c.execute("SELECT COALESCE(SUM(amount_uzs),0) FROM topups WHERE status='approved'").fetchone()[0]
        ref_total = c.execute("SELECT COALESCE(SUM(referral_earned),0) FROM users").fetchone()[0]

    markup = get_setting("markup_pct","30")
    rate   = get_setting("usd_rate","12800")

    _hdr(ws, 1, ["Ko'rsatkich", "Qiymat"])
    data = [
        ("👥 Jami foydalanuvchilar", tu),
        ("📦 Jami buyurtmalar", to),
        ("✅ Yakunlangan buyurtmalar", tf),
        ("💰 Jami daromad (so'm)", fmt(rev)),
        ("📈 Jami foyda (so'm)", fmt(prof)),
        ("💳 Tasdiqlangan to'lovlar (so'm)", fmt(appr)),
        ("🎁 Referal bonuslar (so'm)", fmt(ref_total)),
        ("💹 Joriy foyiz", f"{markup}%"),
        ("💱 USD kursi", f"{int(float(rate)):,} so'm"),
        ("📅 Hisobot sanasi", datetime.now().strftime("%d.%m.%Y %H:%M")),
    ]
    for i, (k, v) in enumerate(data, 2):
        _row(ws, i, [k, v])
    _autofit(ws)

def _sheet_users(wb):
    ws = wb.create_sheet("👥 Foydalanuvchilar")
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 25
    _hdr(ws, 1, [
        "ID", "Ism", "Familiya", "Username", "Balans (so'm)",
        "Jami to'lagan (so'm)", "Jami sarflagan (so'm)", "Buyurtmalar",
        "Referallar", "Holat", "Ro'yxatdan", "So'nggi faollik"
    ])
    with db() as c:
        users = c.execute("SELECT * FROM users ORDER BY created_at DESC").fetchall()
    for i, u in enumerate(users, 2):
        status = "🚫 Bloklangan" if u["is_banned"] else "✅ Faol"
        _row(ws, i, [
            u["id"], u["first_name"], u["last_name"] or "",
            f"@{u['username']}" if u["username"] else "",
            u["balance_uzs"], u["total_topup"], u["total_spent"],
            u["orders_count"], u["referral_count"],
            status, ts(u["created_at"]), ts(u["last_seen"]),
        ])
    for row in ws.iter_rows(min_row=2, min_col=5, max_col=7):
        for cell in row:
            cell.number_format = '#,##0" so\'m"'
    ws.freeze_panes = "A2"
    _autofit(ws)

def _sheet_orders(wb):
    ws = wb.create_sheet("📦 Buyurtmalar")
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 25
    _hdr(ws, 1, [
        "ID", "Foydalanuvchi ID", "Foydalanuvchi", "Xizmat", "Mamlakat",
        "Telefon raqam", "Savdo narxi (so'm)", "Hero narxi (USD)",
        "Foyda (so'm)", "Foyiz %", "SMS kod", "Holat",
        "Aktivatsiya ID", "Sana"
    ])
    with db() as c:
        orders = c.execute("""
            SELECT o.*, u.first_name, u.username
            FROM orders o LEFT JOIN users u ON o.user_id = u.id
            ORDER BY o.created_at DESC
        """).fetchall()
    status_map = {"active":"🟡 Aktiv","finished":"✅ Yakunlangan","cancelled":"❌ Bekor"}
    for i, o in enumerate(orders, 2):
        uname = f"@{o['username']}" if o["username"] else o["first_name"] or str(o["user_id"])
        _row(ws, i, [
            o["id"], o["user_id"], uname,
            o["service_name"] or o["service_code"],
            o["country_name"] or str(o["country_id"]),
            f"+{o['phone_number']}", o["sell_price_uzs"], o["hero_cost_usd"],
            o["profit_uzs"], f"{o['markup_pct']}%",
            o["sms_code"] or "—", status_map.get(o["status"], o["status"]),
            o["activation_id"], ts(o["created_at"]),
        ])
    ws.freeze_panes = "A2"
    _autofit(ws)

def _sheet_topups(wb):
    ws = wb.create_sheet("💳 To'lovlar")
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 25
    _hdr(ws, 1, [
        "ID", "Foydalanuvchi ID", "Foydalanuvchi", "Miqdor (so'm)",
        "Holat", "Izoh", "Admin izohi", "Ariza sanasi", "Ko'rib chiqilgan"
    ])
    with db() as c:
        topups = c.execute("""
            SELECT t.*, u.first_name, u.username FROM topups t
            LEFT JOIN users u ON t.user_id = u.id ORDER BY t.created_at DESC
        """).fetchall()
    status_map = {"pending":"⏳ Kutilmoqda","approved":"✅ Tasdiqlangan","rejected":"❌ Rad etilgan"}
    for i, t in enumerate(topups, 2):
        uname = f"@{t['username']}" if t["username"] else t["first_name"] or str(t["user_id"])
        _row(ws, i, [
            t["id"], t["user_id"], uname, t["amount_uzs"],
            status_map.get(t["status"], t["status"]),
            t["note"] or "", t["admin_note"] or "",
            ts(t["created_at"]), ts(t["updated_at"]) if t["status"] != "pending" else "—",
        ])
    ws.freeze_panes = "A2"
    _autofit(ws)

def build_excel_all() -> bytes:
    wb = openpyxl.Workbook()
    _sheet_summary(wb)
    _sheet_users(wb)
    _sheet_orders(wb)
    _sheet_topups(wb)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

def build_excel_topups() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "To'lovlar"
    _sheet_topups.__wrapped__ = True
    wb2 = openpyxl.Workbook()
    _sheet_topups(wb2)
    buf = io.BytesIO(); wb2.save(buf); return buf.getvalue()

def build_excel_orders() -> bytes:
    wb = openpyxl.Workbook()
    _sheet_orders(wb)
    wb.remove(wb.active)
    buf = io.BytesIO()
    wb2 = openpyxl.Workbook()
    _sheet_orders(wb2)
    wb2.save(buf); return buf.getvalue()

def build_excel_users() -> bytes:
    wb = openpyxl.Workbook()
    _sheet_users(wb)
    wb.remove(wb.active)
    buf = io.BytesIO()
    wb2 = openpyxl.Workbook()
    _sheet_users(wb2)
    wb2.save(buf); return buf.getvalue()

# ══════════════════════════════════════════════════════════════
# HANDLERLAR
# ══════════════════════════════════════════════════════════════

async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u = update.effective_user
    args = ctx.args
    ref_code = args[0] if args else ""
    ensure_user(u.id, u.username or "", u.first_name or "", u.last_name or "", ref_code)

    # Obuna tekshiruvi
    not_subbed = await check_subscriptions(ctx.bot, u.id)
    if not_subbed:
        await update.message.reply_text(
            "⚠️ <b>Botdan foydalanish uchun quyidagi kanallarga obuna bo'lishingiz shart:</b>\n\n"
            "Obuna bo'lgach, «✅ Tekshirish» tugmasini bosing.",
            parse_mode=ParseMode.HTML,
            reply_markup=sub_check_kb(not_subbed))
        return

    welcome = get_setting("welcome_msg")
    bot_name = get_setting("bot_name", "VirtualSMS Bot")
    user_data = get_user(u.id)
    ref_link = f"https://t.me/{(await ctx.bot.get_me()).username}?start={user_data['referral_code']}" if user_data else ""

    text = welcome if welcome else (
        f"👋 Salom, <b>{u.first_name}</b>!\n\n"
        f"🌐 <b>{bot_name}</b>\n\n"
        "Virtual telefon raqamlar sotib oling:\n"
        "📱 Telegram • 💬 WhatsApp • 📸 Instagram va boshqalar\n\n"
        "📌 <b>Boshlash uchun</b> hisobingizni to'ldiring:"
    )
    if ref_code and user_data and user_data["referred_by"]:
        bonus = float(get_setting("referral_bonus_invited", "2000"))
        text += f"\n\n🎁 Referal bonus: <b>+{fmt(bonus)}</b> hisoblandi!"

    await update.message.reply_text(text, parse_mode=ParseMode.HTML,
                                    reply_markup=main_kb(admin=is_admin(u.id)))


async def handle_text(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u  = update.effective_user
    ensure_user(u.id, u.username or "", u.first_name or "", u.last_name or "")

    # Obuna tekshiruvi (asosiy buyruqlar uchun)
    not_subbed = await check_subscriptions(ctx.bot, u.id)
    if not_subbed:
        await update.message.reply_text(
            "⚠️ Botdan foydalanish uchun kanallarga obuna bo'lishingiz shart!",
            reply_markup=sub_check_kb(not_subbed))
        return

    tx = update.message.text

    if tx == "❌ Bekor qilish":
        ctx.user_data.clear()
        await update.message.reply_text("❌ Amal bekor qilindi.",
                                        reply_markup=main_kb(admin=is_admin(u.id)))
        return

    state = ctx.user_data.get("state")

    if state == "topup_amount":
        await _handle_topup_amount(update, ctx); return
    if state == "admin_markup" and admin_can(u.id, "can_settings"):
        await _handle_admin_markup(update, ctx); return
    if state == "admin_rate" and admin_can(u.id, "can_settings"):
        await _handle_admin_rate(update, ctx); return
    if state == "admin_payinfo" and admin_can(u.id, "can_settings"):
        set_setting("payment_info", tx)
        ctx.user_data.clear()
        await update.message.reply_text("✅ To'lov rekviziti yangilandi!", reply_markup=main_kb(admin=True))
        return
    if state == "admin_mintopup" and admin_can(u.id, "can_settings"):
        try:
            val = float(tx.replace(" ","").replace(",","."))
            set_setting("min_topup", str(int(val)))
            ctx.user_data.clear()
            await update.message.reply_text(f"✅ Minimal to'lov: {fmt(val)}", reply_markup=main_kb(admin=True))
        except:
            await update.message.reply_text("❌ Noto'g'ri son.")
        return
    if state == "admin_welcome" and admin_can(u.id, "can_settings"):
        set_setting("welcome_msg", tx)
        ctx.user_data.clear()
        await update.message.reply_text("✅ Xush kelibsiz xabari yangilandi!", reply_markup=main_kb(admin=True))
        return
    if state == "admin_broadcast" and admin_can(u.id, "can_broadcast"):
        await _do_broadcast(update, ctx, tx); return

    # Kanal qo'shish (admin)
    if state == "add_sub_channel" and is_admin(u.id):
        await _handle_add_channel(update, ctx, tx); return
    if state == "add_admin_id" and is_superadmin(u.id):
        await _handle_add_admin(update, ctx, tx); return

    # Referal sozlamalar
    if state == "set_ref_bonus_inviter" and is_superadmin(u.id):
        try:
            val = float(tx.replace(" ","").replace(",","."))
            set_setting("referral_bonus_inviter", str(int(val)))
            ctx.user_data.clear()
            await update.message.reply_text(f"✅ Taklif qiluvchi bonusi: {fmt(val)}", reply_markup=main_kb(admin=True))
        except:
            await update.message.reply_text("❌ Noto'g'ri son.")
        return
    if state == "set_ref_bonus_invited" and is_superadmin(u.id):
        try:
            val = float(tx.replace(" ","").replace(",","."))
            set_setting("referral_bonus_invited", str(int(val)))
            ctx.user_data.clear()
            await update.message.reply_text(f"✅ Taklif qilingan bonusi: {fmt(val)}", reply_markup=main_kb(admin=True))
        except:
            await update.message.reply_text("❌ Noto'g'ri son.")
        return

    # Konkurs yaratish bosqichlari
    if state == "contest_title" and is_admin(u.id):
        ctx.user_data["contest_title"] = tx
        ctx.user_data["state"] = "contest_desc"
        await update.message.reply_text("📝 Konkurs tavsifini yozing:", reply_markup=cancel_kb())
        return
    if state == "contest_desc" and is_admin(u.id):
        ctx.user_data["contest_desc"] = tx
        ctx.user_data["state"] = "contest_prize"
        await update.message.reply_text("🏆 Mukofot matnini yozing (masalan: iPhone 15):", reply_markup=cancel_kb())
        return
    if state == "contest_prize" and is_admin(u.id):
        ctx.user_data["contest_prize"] = tx
        ctx.user_data["state"] = "contest_prize_uzs"
        await update.message.reply_text("💰 Pul mukofoti miqdorini kiriting (0 = yo'q):", reply_markup=cancel_kb())
        return
    if state == "contest_prize_uzs" and is_admin(u.id):
        try:
            val = float(tx.replace(" ","").replace(",","."))
            ctx.user_data["contest_prize_uzs"] = val
            ctx.user_data["state"] = "contest_winners"
            await update.message.reply_text("👑 G'oliblar sonini kiriting (masalan: 1):", reply_markup=cancel_kb())
        except:
            await update.message.reply_text("❌ Noto'g'ri son.")
        return
    if state == "contest_winners" and is_admin(u.id):
        try:
            val = int(tx)
            ctx.user_data["contest_winners"] = val
            ctx.user_data["state"] = "contest_hours"
            await update.message.reply_text("⏰ Konkurs necha soat davom etadi? (masalan: 24):", reply_markup=cancel_kb())
        except:
            await update.message.reply_text("❌ Noto'g'ri son.")
        return
    if state == "contest_hours" and is_admin(u.id):
        try:
            hours = int(tx)
            end_time = int((datetime.now() + timedelta(hours=hours)).timestamp())
            with db() as c:
                c.execute(
                    "INSERT INTO contests(title,description,prize,prize_uzs,winner_count,end_time,created_by) VALUES(?,?,?,?,?,?,?)",
                    (ctx.user_data["contest_title"], ctx.user_data["contest_desc"],
                     ctx.user_data["contest_prize"], ctx.user_data.get("contest_prize_uzs", 0),
                     ctx.user_data["contest_winners"], end_time, u.id)
                )
                cid = c.lastrowid
            ctx.user_data.clear()
            await update.message.reply_text(
                f"✅ <b>Konkurs #{cid} yaratildi!</b>\n\n"
                f"Sarlavha: {ctx.user_data.get('contest_title', '')}\n"
                f"Muddat: {hours} soat\n\n"
                "Foydalanuvchilarga e'lon qilish uchun /broadcast buyrug'ini ishlating.",
                parse_mode=ParseMode.HTML, reply_markup=main_kb(admin=True))
        except:
            await update.message.reply_text("❌ Xato.")
        return

    # Asosiy menyu
    if tx == "🛒 Raqam sotib olish":
        bal = get_balance(u.id)
        await update.message.reply_text(
            f"💼 <b>Balansingiz:</b> <code>{fmt(bal)}</code>\n\n🛒 Xizmat tanlang:",
            parse_mode=ParseMode.HTML, reply_markup=svc_kb())
    elif tx == "💰 Hisobim":
        await _show_profile(update, u)
    elif tx == "💳 Hisob to'ldirish":
        min_t = fmt(float(get_setting("min_topup","5000")))
        ctx.user_data["state"] = "topup_amount"
        await update.message.reply_text(
            f"💳 <b>Hisob to'ldirish</b>\n\nMinimal miqdor: <b>{min_t}</b>\n\n"
            "To'ldirmoqchi bo'lgan miqdorni kiriting (so'mda):\n<i>Masalan: 50000</i>",
            parse_mode=ParseMode.HTML, reply_markup=cancel_kb())
    elif tx == "📋 Faol raqamlarim":
        await _show_active(update, u)
    elif tx == "📜 Tarix":
        await _show_history(update, u)
    elif tx == "ℹ️ Yordam":
        await _show_help(update)
    elif tx == "👥 Referal":
        await _show_referral(update, ctx, u)
    elif tx == "🏆 Konkurslar":
        await _show_contests(update, u)
    elif tx == "⚙️ Admin panel" and is_admin(u.id):
        await _show_admin_panel(update)


async def _show_profile(update, u):
    user = get_user(u.id)
    if not user:
        await update.message.reply_text("Xatolik. /start bosing."); return
    with db() as c:
        orders_total = c.execute("SELECT COUNT(*) FROM orders WHERE user_id=?", (u.id,)).fetchone()[0]
        orders_done  = c.execute("SELECT COUNT(*) FROM orders WHERE user_id=? AND status='finished'", (u.id,)).fetchone()[0]
        orders_act   = c.execute("SELECT COUNT(*) FROM orders WHERE user_id=? AND status='active'", (u.id,)).fetchone()[0]
    await update.message.reply_text(
        f"👤 <b>Mening hisobim</b>\n\n"
        f"🆔 ID: <code>{u.id}</code>\n"
        f"👤 Ism: {user['first_name']} {user['last_name'] or ''}\n"
        f"🔗 Username: @{user['username'] or '—'}\n\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"💰 <b>Balans:</b> <code>{fmt(user['balance_uzs'])}</code>\n"
        f"📥 Jami to'lagan: {fmt(user['total_topup'])}\n"
        f"📦 Jami sarflagan: {fmt(user['total_spent'])}\n\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"🛒 Jami buyurtmalar: <b>{orders_total}</b>\n"
        f"✅ Yakunlangan: <b>{orders_done}</b>\n"
        f"🟡 Faol: <b>{orders_act}</b>\n\n"
        f"👥 Referallar: <b>{user['referral_count']}</b> ta | "
        f"🎁 Referal daromad: <b>{fmt(user['referral_earned'])}</b>\n\n"
        f"📅 Ro'yxatdan: {ts(user['created_at'])}",
        parse_mode=ParseMode.HTML)


async def _show_active(update, u):
    with db() as c:
        acts = c.execute(
            "SELECT * FROM orders WHERE user_id=? AND status='active' ORDER BY created_at DESC",
            (u.id,)).fetchall()
    if not acts:
        await update.message.reply_text("📭 <b>Faol raqamlar yo'q</b>", parse_mode=ParseMode.HTML); return
    await update.message.reply_text(f"📋 <b>{len(acts)} ta faol raqam:</b>", parse_mode=ParseMode.HTML)
    for o in acts:
        await update.message.reply_text(
            f"📞 <b>Raqam:</b> <code>+{o['phone_number']}</code>\n"
            f"🔧 <b>Xizmat:</b> {o['service_name'] or o['service_code']}\n"
            f"🌍 <b>Mamlakat:</b> {o['country_name'] or o['country_id']}\n"
            f"💰 <b>To'langan:</b> {fmt(o['sell_price_uzs'])}\n"
            f"📩 <b>SMS kod:</b> <code>{o['sms_code'] or '—'}</code>\n"
            f"⏱ <b>Vaqt:</b> {ts(o['created_at'])}",
            parse_mode=ParseMode.HTML, reply_markup=act_kb(o["activation_id"]))


async def _show_history(update, u):
    with db() as c:
        orders = c.execute(
            "SELECT * FROM orders WHERE user_id=? ORDER BY created_at DESC LIMIT 15",
            (u.id,)).fetchall()
    if not orders:
        await update.message.reply_text("📭 Buyurtmalar tarixi bo'sh."); return
    emoji = {"active":"🟡","finished":"✅","cancelled":"❌"}
    lines = [f"📜 <b>So'nggi {len(orders)} ta buyurtma:</b>\n"]
    for o in orders:
        e = emoji.get(o["status"],"⚪")
        lines.append(
            f"{e} <b>{o['service_name'] or o['service_code']}</b> — "
            f"<code>+{o['phone_number']}</code>\n"
            f"   💰 {fmt(o['sell_price_uzs'])} | 📩 <code>{o['sms_code'] or '—'}</code>\n"
            f"   📅 {ts(o['created_at'])}\n"
        )
    await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)


async def _show_help(update):
    await update.message.reply_text(
        "ℹ️ <b>Foydalanish yo'riqnomasi</b>\n\n"
        "1️⃣ «💳 Hisob to'ldirish» → miqdor kiriting\n"
        "2️⃣ Berilgan rekvizitga pul o'tkazing\n"
        "3️⃣ Chek rasmini botga yuboring\n"
        "4️⃣ Admin tasdiqlaydi → balans qo'shiladi\n\n"
        "5️⃣ «🛒 Raqam sotib olish» → xizmat → mamlakat\n"
        "6️⃣ Raqamni ilovaga kiriting\n"
        "7️⃣ «🔄 SMS tekshirish» → kodni oling\n"
        "8️⃣ «✅ Tasdiqlash» → aktivatsiya tugaydi\n\n"
        "👥 <b>Referal tizim:</b>\n"
        "• Do'stlaringizni taklif qiling va bonus oling!\n"
        "• «👥 Referal» bo'limidan havolani oling\n\n"
        "🏆 <b>Konkurslar:</b>\n"
        "• Faol konkurslarga qatnashing va g'olib bo'ling!\n\n"
        "⚠️ <b>Muhim:</b>\n"
        "• Bekor qilish: birinchi 2 daqiqada\n"
        "• SMS kelmasa: «📨 Qayta SMS» bosing\n"
        "• Muammo bo'lsa adminga murojaat qiling",
        parse_mode=ParseMode.HTML)


async def _show_referral(update, ctx, u):
    user = get_user(u.id)
    if not user:
        return
    bot_me = await ctx.bot.get_me()
    ref_link = f"https://t.me/{bot_me.username}?start={user['referral_code']}"
    bonus_inviter = fmt(float(get_setting("referral_bonus_inviter", "5000")))
    bonus_invited = fmt(float(get_setting("referral_bonus_invited", "2000")))

    with db() as c:
        refs = c.execute(
            "SELECT first_name, username, created_at FROM users WHERE referred_by=? ORDER BY created_at DESC LIMIT 10",
            (u.id,)).fetchall()

    ref_list = ""
    if refs:
        ref_list = "\n\n👥 <b>So'nggi referallar:</b>\n"
        for r in refs:
            nm = f"@{r['username']}" if r["username"] else r["first_name"]
            ref_list += f"  • {nm} — {ts(r['created_at'])}\n"

    await update.message.reply_text(
        f"👥 <b>Referal tizim</b>\n\n"
        f"🔗 Sizning havolangiz:\n<code>{ref_link}</code>\n\n"
        f"🎁 Siz olasiz: <b>{bonus_inviter}</b> (har bir referal uchun)\n"
        f"🎁 Do'stingiz oladi: <b>{bonus_invited}</b>\n\n"
        f"📊 Jami referallar: <b>{user['referral_count']}</b> ta\n"
        f"💰 Jami daromad: <b>{fmt(user['referral_earned'])}</b>"
        f"{ref_list}",
        parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup([[
            InlineKeyboardButton("🔗 Havolani ulashish", switch_inline_query=f"ref_{user['referral_code']}")
        ]]))


async def _show_contests(update, u):
    with db() as c:
        contests = c.execute(
            "SELECT * FROM contests WHERE status='active' ORDER BY created_at DESC"
        ).fetchall()
    if not contests:
        await update.message.reply_text("🏆 Hozircha faol konkurslar yo'q.\n\nKuzatib turing!", parse_mode=ParseMode.HTML)
        return
    for con in contests:
        end_dt = ts(con["end_time"]) if con["end_time"] else "Belgilanmagan"
        prize_txt = con["prize"] or "—"
        if con["prize_uzs"] > 0:
            prize_txt += f" + {fmt(con['prize_uzs'])}"

        with db() as c2:
            already = c2.execute(
                "SELECT id FROM contest_members WHERE contest_id=? AND user_id=?",
                (con["id"], u.id)).fetchone()

        btn_label = "✅ Ishtirok etilgan" if already else "🎯 Ishtirok etish"
        btn_data  = f"contest_joined:{con['id']}" if already else f"contest_join:{con['id']}"

        await update.message.reply_text(
            f"🏆 <b>{con['title']}</b>\n\n"
            f"📝 {con['description'] or '—'}\n\n"
            f"🎁 Mukofot: <b>{prize_txt}</b>\n"
            f"👑 G'oliblar soni: <b>{con['winner_count']}</b>\n"
            f"👥 Ishtirokchilar: <b>{con['join_count']}</b>\n"
            f"⏰ Tugash: <b>{end_dt}</b>",
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup([[
                InlineKeyboardButton(btn_label, callback_data=btn_data)
            ]]))


async def _show_admin_panel(update):
    markup = get_setting("markup_pct","30")
    rate   = get_setting("usd_rate","12800")
    min_t  = get_setting("min_topup","5000")
    pay    = "✅" if get_setting("payment_info") else "❌"
    sub_on = "✅ Yoqilgan" if get_setting("sub_required","0") == "1" else "❌ O'chirilgan"
    ref_on = "✅ Yoqilgan" if get_setting("referral_enabled","1") == "1" else "❌ O'chirilgan"
    with db() as c:
        pending  = c.execute("SELECT COUNT(*) FROM topups WHERE status='pending'").fetchone()[0]
        channels = c.execute("SELECT COUNT(*) FROM sub_channels WHERE is_active=1").fetchone()[0]
        admins_c = c.execute("SELECT COUNT(*) FROM admins").fetchone()[0]
        contests = c.execute("SELECT COUNT(*) FROM contests WHERE status='active'").fetchone()[0]
    await update.message.reply_text(
        f"⚙️ <b>Admin panel</b>\n\n"
        f"💹 Foyiz: <b>{markup}%</b>\n"
        f"💱 USD kurs: <b>{int(float(rate)):,} so'm</b>\n"
        f"💰 Min to'lov: <b>{fmt(float(min_t))}</b>\n"
        f"💳 Rekvizit: {pay}\n"
        f"📢 Obuna kanallari: <b>{channels}</b> ta ({sub_on})\n"
        f"👥 Referal: {ref_on}\n"
        f"👮 Adminlar: <b>{admins_c}</b> ta\n"
        f"🏆 Faol konkurslar: <b>{contests}</b> ta\n"
        f"⏳ Kutayotgan to'lovlar: <b>{pending} ta</b>",
        parse_mode=ParseMode.HTML,
        reply_markup=admin_kb())


# ══════════════════════════════════════════════════════════════
# TOPUP HANDLERI
# ══════════════════════════════════════════════════════════════
async def _handle_topup_amount(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u = update.effective_user
    tx = update.message.text
    try:
        amount = float(tx.replace(" ","").replace(",","."))
        if amount <= 0: raise ValueError
        min_t = float(get_setting("min_topup","5000"))
        if amount < min_t:
            await update.message.reply_text(
                f"❌ Minimal to'lov: <b>{fmt(min_t)}</b>", parse_mode=ParseMode.HTML); return
        ctx.user_data["topup_amount"] = amount
        ctx.user_data["state"] = "topup_proof"
        pay_info = get_setting("payment_info") or (
            "💳 <b>To'lov rekviziti</b>\n\n🏦 Karta: <code>0000 0000 0000 0000</code>\n⚠️ Rekvizit o'rnatilmagan!")
        await update.message.reply_text(
            f"💳 <b>To'lov miqdori:</b> <code>{fmt(amount)}</code>\n\n"
            f"{pay_info}\n\n✅ To'lov qilgach <b>chek rasmini</b> yuboring:",
            parse_mode=ParseMode.HTML, reply_markup=cancel_kb())
    except ValueError:
        await update.message.reply_text("❌ Noto'g'ri miqdor.", parse_mode=ParseMode.HTML)


async def _handle_admin_markup(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    tx = update.message.text
    try:
        val = float(tx.replace(" ","").replace(",","."))
        if val < 0 or val > 1000: raise ValueError
        set_setting("markup_pct", str(val))
        ctx.user_data.clear()
        rate = float(get_setting("usd_rate","12800"))
        example_usd = 0.15
        example_sell = calc_sell_price(example_usd)
        await update.message.reply_text(
            f"✅ <b>Foyiz {val}% ga o'rnatildi!</b>\n\n"
            f"📊 Misol:\nHero: {example_usd}$ → Sotiladi: {fmt(example_sell)}\n"
            f"Foyda: {fmt(example_sell - example_usd*rate)}",
            parse_mode=ParseMode.HTML, reply_markup=main_kb(admin=True))
    except ValueError:
        await update.message.reply_text("❌ 0-1000 oralig'ida son kiriting.")


async def _handle_admin_rate(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    tx = update.message.text
    try:
        val = float(tx.replace(" ","").replace(",","."))
        if val < 1000: raise ValueError
        set_setting("usd_rate", str(int(val)))
        ctx.user_data.clear()
        await update.message.reply_text(
            f"✅ <b>USD kursi yangilandi: {int(val):,} so'm</b>",
            parse_mode=ParseMode.HTML, reply_markup=main_kb(admin=True))
    except ValueError:
        await update.message.reply_text("❌ Noto'g'ri kurs. Masalan: 12800")


async def _do_broadcast(update: Update, ctx: ContextTypes.DEFAULT_TYPE, text: str):
    ctx.user_data.clear()
    with db() as c:
        users = c.execute("SELECT id FROM users WHERE is_banned=0").fetchall()
    sent = failed = 0
    await update.message.reply_text(f"📡 {len(users)} foydalanuvchiga yuborilmoqda...")
    for usr in users:
        try:
            await ctx.bot.send_message(usr["id"], text, parse_mode=ParseMode.HTML)
            sent += 1
        except:
            failed += 1
    await update.message.reply_text(
        f"✅ <b>Xabar yuborildi!</b>\n\n✔️ Muvaffaqiyatli: {sent}\n❌ Xato: {failed}",
        parse_mode=ParseMode.HTML, reply_markup=main_kb(admin=True))


# ══════════════════════════════════════════════════════════════
# KANAL QO'SHISH HANDLERI
# ══════════════════════════════════════════════════════════════
async def _handle_add_channel(update: Update, ctx: ContextTypes.DEFAULT_TYPE, text: str):
    u = update.effective_user
    step = ctx.user_data.get("add_ch_step", 1)
    if step == 1:
        ctx.user_data["ch_id"] = text
        ctx.user_data["add_ch_step"] = 2
        await update.message.reply_text(
            "📝 Kanal nomini kiriting (masalan: Mening Kanalim):", reply_markup=cancel_kb())
    elif step == 2:
        ctx.user_data["ch_title"] = text
        ctx.user_data["add_ch_step"] = 3
        await update.message.reply_text(
            "🔗 Invite link (ixtiyoriy, private kanal uchun).\nYo'q bo'lsa «-» yuboring:",
            reply_markup=cancel_kb())
    elif step == 3:
        ch_id    = ctx.user_data["ch_id"]
        ch_title = ctx.user_data["ch_title"]
        invite   = "" if text.strip() == "-" else text.strip()
        ch_type  = "private" if invite else "public"
        with db() as c2:
            c2.execute(
                "INSERT INTO sub_channels(channel_id,title,type,invite_link) VALUES(?,?,?,?)",
                (ch_id, ch_title, ch_type, invite))
        ctx.user_data.clear()
        await update.message.reply_text(
            f"✅ Kanal qo'shildi!\n\n📢 {ch_title}\n🆔 {ch_id}\n🔗 {invite or 'public'}",
            reply_markup=main_kb(admin=True))


# ══════════════════════════════════════════════════════════════
# ADMIN QO'SHISH HANDLERI
# ══════════════════════════════════════════════════════════════
async def _handle_add_admin(update: Update, ctx: ContextTypes.DEFAULT_TYPE, text: str):
    step = ctx.user_data.get("add_admin_step", 1)
    if step == 1:
        try:
            uid = int(text.strip())
            ctx.user_data["new_admin_id"] = uid
            ctx.user_data["add_admin_step"] = 2
            await update.message.reply_text(
                f"👮 Admin ID: <code>{uid}</code>\n\n"
                "Rol tanlang:",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([
                    [InlineKeyboardButton("👮 Moderator", callback_data=f"set_admin_role:moderator:{uid}")],
                    [InlineKeyboardButton("💼 Operator",  callback_data=f"set_admin_role:operator:{uid}")],
                    [InlineKeyboardButton("🔑 Senior",    callback_data=f"set_admin_role:senior:{uid}")],
                ]))
        except:
            await update.message.reply_text("❌ Noto'g'ri ID. Raqam kiriting.")


# ══════════════════════════════════════════════════════════════
# FOTO HANDLERI
# ══════════════════════════════════════════════════════════════
async def handle_photo(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u = update.effective_user
    ensure_user(u.id, u.username or "", u.first_name or "", u.last_name or "")
    if ctx.user_data.get("state") != "topup_proof": return
    amount = ctx.user_data.get("topup_amount", 0)
    ctx.user_data.clear()
    with db() as c:
        c.execute("INSERT INTO topups(user_id,amount_uzs,note) VALUES(?,?,'Chek yuborildi')", (u.id, amount))
        topup_id = c.lastrowid
    await update.message.reply_text(
        f"✅ <b>Ariza qabul qilindi!</b>\n\n"
        f"💰 Miqdor: <code>{fmt(amount)}</code>\n"
        f"🆔 Ariza raqami: <code>#{topup_id}</code>\n\n"
        "⏳ Admin ko'rib chiqadi (5–30 daqiqa).",
        parse_mode=ParseMode.HTML, reply_markup=main_kb(admin=is_admin(u.id)))
    photo_id = update.message.photo[-1].file_id
    uinfo = get_user(u.id)
    bal = fmt(uinfo["balance_uzs"]) if uinfo else "?"
    for aid in ADMIN_IDS:
        try:
            await ctx.bot.send_photo(
                aid, photo_id,
                caption=(
                    f"📥 <b>Yangi to'lov arizasi #{topup_id}</b>\n\n"
                    f"👤 {u.first_name} (@{u.username or '—'}) [<code>{u.id}</code>]\n"
                    f"💰 Miqdor: <b>{fmt(amount)}</b>\n"
                    f"💼 Joriy balans: {bal}"
                ),
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"top_ok:{topup_id}"),
                    InlineKeyboardButton("❌ Rad etish",  callback_data=f"top_no:{topup_id}"),
                ]]))
        except Exception as e:
            logger.error(f"Admin {aid}: {e}")
    # Moderator adminlarga ham yuborish
    with db() as c:
        mods = c.execute("SELECT user_id FROM admins WHERE can_topup=1").fetchall()
    for mod in mods:
        try:
            await ctx.bot.send_photo(
                mod["user_id"], photo_id,
                caption=(
                    f"📥 <b>Yangi to'lov arizasi #{topup_id}</b>\n\n"
                    f"👤 {u.first_name} (@{u.username or '—'}) [<code>{u.id}</code>]\n"
                    f"💰 Miqdor: <b>{fmt(amount)}</b>"
                ),
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"top_ok:{topup_id}"),
                    InlineKeyboardButton("❌ Rad etish",  callback_data=f"top_no:{topup_id}"),
                ]]))
        except:
            pass


# ══════════════════════════════════════════════════════════════
# CALLBACK HANDLER
# ══════════════════════════════════════════════════════════════
async def callback_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    u = q.from_user
    ensure_user(u.id, u.username or "", u.first_name or "")
    d = q.data

    # ════ OBUNA TEKSHIRUVI ════
    if d == "check_sub":
        not_subbed = await check_subscriptions(ctx.bot, u.id)
        if not_subbed:
            await q.answer("❌ Siz hali barcha kanallarga obuna bo'lmagansiz!", show_alert=True)
        else:
            await q.edit_message_text(
                "✅ Obuna tasdiqlandi! /start buyrug'ini bosing.",
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("🚀 Botga kirish", callback_data="go_start")
                ]]))
        return

    if d == "go_start":
        user_data_obj = get_user(u.id)
        bot_name = get_setting("bot_name", "VirtualSMS Bot")
        await q.edit_message_text(
            f"👋 Salom, <b>{u.first_name}</b>! Botga xush kelibsiz!\n\n"
            "Pastdagi menyudan foydalaning.",
            parse_mode=ParseMode.HTML)
        await ctx.bot.send_message(u.id, "🏠 Asosiy menyu:",
                                   reply_markup=main_kb(admin=is_admin(u.id)))
        return

    # ════ KONKURS ════
    if d.startswith("contest_join:"):
        cid = int(d.split(":")[1])
        with db() as c2:
            con = c2.execute("SELECT * FROM contests WHERE id=? AND status='active'", (cid,)).fetchone()
            if not con:
                await q.answer("Bu konkurs faol emas!", show_alert=True); return
            try:
                c2.execute("INSERT INTO contest_members(contest_id,user_id) VALUES(?,?)", (cid, u.id))
                c2.execute("UPDATE contests SET join_count=join_count+1 WHERE id=?", (cid,))
                await q.answer("🎉 Muvaffaqiyatli qatnashdingiz!", show_alert=True)
                await q.edit_message_reply_markup(reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Ishtirok etilgan", callback_data=f"contest_joined:{cid}")
                ]]))
            except:
                await q.answer("Siz allaqachon qatnashgansiz!", show_alert=True)
        return

    if d.startswith("contest_joined:"):
        await q.answer("✅ Siz allaqachon bu konkursda ishtirok etgansiz!", show_alert=True)
        return

    # ════ RAQAM SOTIB OLISH ════
    if d == "buy":
        await q.edit_message_text("🛒 <b>Xizmat tanlang:</b>",
                                  parse_mode=ParseMode.HTML, reply_markup=svc_kb())

    elif d.startswith("svc_pg:"):
        pg = int(d.split(":")[1])
        await q.edit_message_text("🛒 <b>Xizmat tanlang:</b>",
                                  parse_mode=ParseMode.HTML, reply_markup=svc_kb(pg))

    elif d.startswith("svc:"):
        service = d.split(":")[1]
        svc_name = SVC.get(service, service)
        await q.edit_message_text(
            f"🌍 <b>{svc_name}</b> uchun mamlakat tanlang:",
            parse_mode=ParseMode.HTML, reply_markup=ctr_kb(service))

    elif d.startswith("ctr_pg:"):
        pts = d.split(":"); service, pg = pts[1], int(pts[2])
        svc_name = SVC.get(service, service)
        await q.edit_message_text(
            f"🌍 <b>{svc_name}</b> uchun mamlakat tanlang:",
            parse_mode=ParseMode.HTML, reply_markup=ctr_kb(service, pg))

    elif d.startswith("ctr:"):
        pts     = d.split(":"); service, country = pts[1], int(pts[2])
        svc_nm  = SVC.get(service, service)
        ctr_nm  = CTR.get(country, str(country))
        bal     = get_balance(u.id)
        await q.edit_message_text("⏳ Narx tekshirilmoqda...")
        hero_usd = await hero_price_usd(service, country)
        if hero_usd:
            sell_uzs = calc_sell_price(hero_usd)
            enough   = bal >= sell_uzs
            warn     = (f"\n\n⚠️ <b>Balans yetarli emas!</b>\n"
                        f"Kerak: {fmt(sell_uzs)}\nMavjud: {fmt(bal)}\n"
                        f"Yetishmaydi: {fmt(sell_uzs - bal)}") if not enough else ""
            btn_label = "💳 Hisobni to'ldirish" if not enough else f"✅ {fmt(sell_uzs)} to'lab sotib olish"
            btn_data  = "topup_hint" if not enough else f"buy:{service}:{country}"
            kb = InlineKeyboardMarkup([[
                InlineKeyboardButton(btn_label, callback_data=btn_data)
            ],[ InlineKeyboardButton("🔙 Orqaga", callback_data=f"svc:{service}") ]])
            await q.edit_message_text(
                f"📋 <b>Buyurtma tafsiloti</b>\n\n"
                f"🔧 Xizmat: <b>{svc_nm}</b>\n🌍 Mamlakat: <b>{ctr_nm}</b>\n\n"
                f"💰 Narxi: <code>{fmt(sell_uzs)}</code>\n"
                f"💼 Balansingiz: <code>{fmt(bal)}</code>{warn}",
                parse_mode=ParseMode.HTML, reply_markup=kb)
        else:
            kb = InlineKeyboardMarkup([[
                InlineKeyboardButton("✅ Baribir sotib olish", callback_data=f"buy:{service}:{country}")
            ],[ InlineKeyboardButton("🔙 Orqaga", callback_data=f"svc:{service}") ]])
            await q.edit_message_text(
                f"⚠️ Narx ma'lumoti olinmadi.\n🔧 {svc_nm} | 🌍 {ctr_nm}\n💼 Balansingiz: {fmt(bal)}",
                parse_mode=ParseMode.HTML, reply_markup=kb)

    elif d == "topup_hint":
        await q.answer("Hisobni to'ldirish uchun «💳 Hisob to'ldirish» tugmasini bosing!", show_alert=True)

    elif d.startswith("buy:"):
        pts = d.split(":"); service, country = pts[1], int(pts[2])
        svc_nm = SVC.get(service, service)
        ctr_nm = CTR.get(country, str(country))
        await q.edit_message_text("⏳ Raqam olinmoqda, iltimos kuting...")
        hero_usd = await hero_price_usd(service, country)
        if hero_usd is None: hero_usd = 0.1
        sell_uzs = calc_sell_price(hero_usd)
        bal = get_balance(u.id)
        if bal < sell_uzs:
            await q.edit_message_text(
                f"❌ <b>Balans yetarli emas!</b>\n\nKerak: {fmt(sell_uzs)} | Mavjud: {fmt(bal)}",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("🔙 Orqaga", callback_data=f"ctr:{service}:{country}")
                ]])); return
        result = await hero_buy(service, country)
        if result["ok"]:
            d2 = result["data"]
            act_id   = d2["activationId"]
            phone    = d2["phoneNumber"]
            end_time = d2.get("activationEndTime", "")
            can_res  = d2.get("canGetAnotherSms", False)
            markup_pct = float(get_setting("markup_pct","30"))
            profit   = calc_profit(sell_uzs, hero_usd)
            deduct_balance(u.id, sell_uzs)
            with db() as c2:
                c2.execute(
                    "INSERT INTO orders(user_id,activation_id,service_code,service_name,"
                    "country_id,country_name,phone_number,hero_cost_usd,sell_price_uzs,"
                    "profit_uzs,markup_pct) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                    (u.id, act_id, service, svc_nm, country, ctr_nm,
                     phone, hero_usd, sell_uzs, profit, markup_pct))
            end_str = f"\n⏰ Muddat: <code>{end_time[:16].replace('T',' ')}</code>" if end_time else ""
            await q.edit_message_text(
                f"✅ <b>Raqam muvaffaqiyatli olindi!</b>\n\n"
                f"📞 <b>Raqam:</b> <code>+{phone}</code>\n"
                f"🔧 Xizmat: {svc_nm}\n🌍 Mamlakat: {ctr_nm}\n"
                f"💰 To'landi: <code>{fmt(sell_uzs)}</code>\n"
                f"💼 Qoldiq: <code>{fmt(get_balance(u.id))}</code>{end_str}\n\n"
                "📲 Raqamni ilovaga kiriting va SMS kuting.",
                parse_mode=ParseMode.HTML,
                reply_markup=act_kb(act_id, can_resend=bool(can_res)))
        else:
            err = result["error"]
            msg = ERROR_MSG.get(err, f"<code>{err}</code>")
            await q.edit_message_text(
                f"❌ <b>Raqam olishda xato!</b>\n\n{msg}",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("🔄 Qayta", callback_data=f"ctr:{service}:{country}"),
                    InlineKeyboardButton("🔙 Xizmatlarga", callback_data="buy"),
                ]]))

    # ════ AKTIVATSIYA ════
    elif d.startswith("chk:"):
        act_id = d.split(":",1)[1]
        status = await hero_check(act_id)
        if status.startswith("STATUS_OK:"):
            code = status.split(":",1)[1]
            with db() as c2:
                c2.execute("UPDATE orders SET sms_code=?,updated_at=strftime('%s','now') WHERE activation_id=?",
                           (code, act_id))
            await q.edit_message_text(
                f"🎉 <b>SMS kodi keldi!</b>\n\n🔑 Kod: <code>{code}</code>\n\n"
                "Kodni ilovaga kiriting, keyin «✅ Tasdiqlash» bosing.",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"done:{act_id}"),
                    InlineKeyboardButton("📨 Yana SMS",   callback_data=f"resend:{act_id}"),
                ]]))
        elif status == "STATUS_WAIT_CODE":
            await q.answer("⏳ SMS hali kelmadi. Biroz kuting...", show_alert=True)
        elif status == "STATUS_CANCEL":
            with db() as c2:
                c2.execute("UPDATE orders SET status='cancelled' WHERE activation_id=?", (act_id,))
            await q.edit_message_text("❌ Aktivatsiya bekor qilingan.")
        else:
            await q.answer(f"Holat: {status}", show_alert=True)

    elif d.startswith("resend:"):
        act_id = d.split(":",1)[1]
        res = await hero_set(act_id, 3)
        if res == "ACCESS_RETRY_GET":
            await q.answer("📨 Yangi SMS so'raldi! Kuting...", show_alert=True)
        else:
            await q.answer(f"Natija: {res}", show_alert=True)

    elif d.startswith("done:"):
        act_id = d.split(":",1)[1]
        res = await hero_set(act_id, 6)
        if res == "ACCESS_ACTIVATION":
            with db() as c2:
                c2.execute("UPDATE orders SET status='finished',updated_at=strftime('%s','now') WHERE activation_id=?",
                           (act_id,))
            await q.edit_message_text(
                "✅ <b>Aktivatsiya yakunlandi!</b>\n\nRahmat, yangi raqam uchun qayta murojaat qiling.",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("🛒 Yangi raqam", callback_data="buy")
                ]]))
        else:
            await q.answer(f"Natija: {res}", show_alert=True)

    elif d.startswith("cncl:"):
        act_id = d.split(":",1)[1]
        res = await hero_set(act_id, 8)
        if res == "ACCESS_CANCEL":
            with db() as c2:
                order = c2.execute("SELECT * FROM orders WHERE activation_id=?", (act_id,)).fetchone()
                if order and order["status"] == "active":
                    refund_balance(u.id, order["sell_price_uzs"])
                    c2.execute("UPDATE orders SET status='cancelled',updated_at=strftime('%s','now') WHERE activation_id=?",
                               (act_id,))
                    refunded = order["sell_price_uzs"]
                else:
                    refunded = 0
            await q.edit_message_text(
                f"🔄 <b>Bekor qilindi!</b>\n\n"
                f"💰 Qaytarildi: <code>{fmt(refunded)}</code>\n"
                f"💼 Yangi balans: <code>{fmt(get_balance(u.id))}</code>",
                parse_mode=ParseMode.HTML,
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("🛒 Yangi raqam", callback_data="buy")
                ]]))
        elif res == "EARLY_CANCEL_DENIED":
            await q.answer("⚠️ Bekor qilish mumkin emas! 2 daqiqa o'tishi kerak.", show_alert=True)
        else:
            await q.answer(f"Natija: {res}", show_alert=True)

    # ════ TO'LOV TASDIQLASH ════
    elif d.startswith("top_ok:") and (is_admin(u.id) or admin_can(u.id, "can_topup")):
        topup_id = int(d.split(":")[1])
        with db() as c2:
            top = c2.execute("SELECT * FROM topups WHERE id=?", (topup_id,)).fetchone()
            if not top or top["status"] != "pending":
                await q.answer("Bu ariza allaqachon ko'rib chiqilgan.", show_alert=True); return
            add_balance(top["user_id"], top["amount_uzs"])
            c2.execute("UPDATE topups SET status='approved',reviewed_by=?,updated_at=strftime('%s','now') WHERE id=?",
                       (u.id, topup_id))
        new_bal = get_balance(top["user_id"])
        try:
            await ctx.bot.send_message(
                top["user_id"],
                f"✅ <b>To'lovingiz tasdiqlandi!</b>\n\n"
                f"💰 Qo'shildi: <code>{fmt(top['amount_uzs'])}</code>\n"
                f"💼 Yangi balans: <code>{fmt(new_bal)}</code>\n\n🛒",
                parse_mode=ParseMode.HTML)
        except: pass
        caption = (q.message.caption or "") if q.message else ""
        try:
            await q.edit_message_caption(
                caption=f"✅ <b>TASDIQLANDI</b> — {fmt(top['amount_uzs'])}\n"
                        f"Yangi balans: {fmt(new_bal)}\nAdmin: @{u.username or u.first_name}",
                parse_mode=ParseMode.HTML)
        except:
            await q.edit_message_text(f"✅ TASDIQLANDI — {fmt(top['amount_uzs'])}")

    elif d.startswith("top_no:") and (is_admin(u.id) or admin_can(u.id, "can_topup")):
        topup_id = int(d.split(":")[1])
        with db() as c2:
            top = c2.execute("SELECT * FROM topups WHERE id=?", (topup_id,)).fetchone()
            if not top or top["status"] != "pending":
                await q.answer("Bu ariza allaqachon ko'rib chiqilgan.", show_alert=True); return
            c2.execute("UPDATE topups SET status='rejected',reviewed_by=?,updated_at=strftime('%s','now') WHERE id=?",
                       (u.id, topup_id))
        try:
            await ctx.bot.send_message(
                top["user_id"],
                f"❌ <b>To'lovingiz rad etildi.</b>\n\n"
                f"💰 Miqdor: <code>{fmt(top['amount_uzs'])}</code>\n"
                "Muammo bo'lsa adminga murojaat qiling.",
                parse_mode=ParseMode.HTML)
        except: pass
        try:
            await q.edit_message_caption(
                caption=f"❌ <b>RAD ETILDI</b> — {fmt(top['amount_uzs'])}\n"
                        f"Admin: @{u.username or u.first_name}",
                parse_mode=ParseMode.HTML)
        except:
            await q.edit_message_text(f"❌ RAD ETILDI — {fmt(top['amount_uzs'])}")

    # ════ ADMIN PANEL ════
    elif d.startswith("adm:") and is_admin(u.id):
        await _handle_admin_callback(q, u, d[4:], ctx)

    # ════ ADMIN ROL O'RNATISH ════
    elif d.startswith("set_admin_role:") and is_superadmin(u.id):
        parts = d.split(":")
        role  = parts[1]
        uid   = int(parts[2])
        perms = {
            "moderator": (1, 0, 0, 0, 0),
            "operator":  (1, 1, 1, 0, 1),
            "senior":    (1, 1, 1, 1, 1),
        }
        p = perms.get(role, (1, 0, 0, 0, 0))
        with db() as c2:
            c2.execute(
                "INSERT OR REPLACE INTO admins(user_id,role,can_topup,can_ban,can_broadcast,can_settings,can_excel,added_by) "
                "VALUES(?,?,?,?,?,?,?,?)",
                (uid, role, p[0], p[1], p[2], p[3], p[4], u.id))
        role_names = {"moderator":"👮 Moderator","operator":"💼 Operator","senior":"🔑 Senior"}
        await q.edit_message_text(
            f"✅ <b>Admin qo'shildi!</b>\n\n"
            f"🆔 ID: <code>{uid}</code>\n"
            f"👮 Rol: {role_names.get(role, role)}\n\n"
            f"Huquqlar:\n"
            f"• To'lovlarni tasdiqlash: {'✅' if p[0] else '❌'}\n"
            f"• Ban/unban: {'✅' if p[1] else '❌'}\n"
            f"• Broadcast: {'✅' if p[2] else '❌'}\n"
            f"• Sozlamalar: {'✅' if p[3] else '❌'}\n"
            f"• Excel: {'✅' if p[4] else '❌'}",
            parse_mode=ParseMode.HTML)
        ctx.user_data.clear()

    # ════ KONKURS G'OLIBLARNI ANIQLASH ════
    elif d.startswith("contest_draw:") and is_admin(u.id):
        cid = int(d.split(":")[1])
        with db() as c2:
            con = c2.execute("SELECT * FROM contests WHERE id=?", (cid,)).fetchone()
            members = c2.execute(
                "SELECT cm.user_id, u.first_name, u.username FROM contest_members cm "
                "JOIN users u ON cm.user_id=u.id WHERE cm.contest_id=?", (cid,)).fetchall()
        if not members:
            await q.answer("Ishtirokchilar yo'q!", show_alert=True); return
        count = min(con["winner_count"], len(members))
        winners = random.sample(list(members), count)
        prize_uzs = con["prize_uzs"]
        winner_text = ""
        for i, w in enumerate(winners, 1):
            nm = f"@{w['username']}" if w["username"] else w["first_name"]
            winner_text += f"{i}. {nm} (<code>{w['user_id']}</code>)\n"
            if prize_uzs > 0:
                add_balance(w["user_id"], prize_uzs)
                try:
                    await ctx.bot.send_message(
                        w["user_id"],
                        f"🎉 <b>Tabriklaymiz! Siz «{con['title']}» konkursida g'olib bo'ldingiz!</b>\n\n"
                        f"🏆 Mukofot: {con['prize']}\n"
                        f"💰 Pul mukofoti: {fmt(prize_uzs)} hisobingizga qo'shildi!",
                        parse_mode=ParseMode.HTML)
                except: pass
        with db() as c2:
            c2.execute("UPDATE contests SET status='finished' WHERE id=?", (cid,))
        await q.edit_message_text(
            f"🏆 <b>Konkurs yakunlandi!</b>\n\n"
            f"📌 {con['title']}\n\n"
            f"🥇 G'oliblar:\n{winner_text}",
            parse_mode=ParseMode.HTML)


# ══════════════════════════════════════════════════════════════
# ADMIN CALLBACK HANDLERI
# ══════════════════════════════════════════════════════════════
async def _handle_admin_callback(q, u, action: str, ctx):

    if action == "stats":
        with db() as c:
            tu   = c.execute("SELECT COUNT(*) FROM users").fetchone()[0]
            to   = c.execute("SELECT COUNT(*) FROM orders").fetchone()[0]
            tf   = c.execute("SELECT COUNT(*) FROM orders WHERE status='finished'").fetchone()[0]
            ta   = c.execute("SELECT COUNT(*) FROM orders WHERE status='active'").fetchone()[0]
            rev  = c.execute("SELECT COALESCE(SUM(sell_price_uzs),0) FROM orders WHERE status!='cancelled'").fetchone()[0]
            prof = c.execute("SELECT COALESCE(SUM(profit_uzs),0) FROM orders WHERE status!='cancelled'").fetchone()[0]
            tday_o = c.execute("SELECT COUNT(*) FROM orders WHERE date(created_at,'unixepoch')=date('now')").fetchone()[0]
            tday_r = c.execute(
                "SELECT COALESCE(SUM(sell_price_uzs),0) FROM orders "
                "WHERE date(created_at,'unixepoch')=date('now') AND status!='cancelled'"
            ).fetchone()[0]
            pend = c.execute("SELECT COUNT(*),COALESCE(SUM(amount_uzs),0) FROM topups WHERE status='pending'").fetchone()
            appr = c.execute("SELECT COALESCE(SUM(amount_uzs),0) FROM topups WHERE status='approved'").fetchone()[0]
            top_svc = c.execute(
                "SELECT service_name, COUNT(*) as n FROM orders GROUP BY service_name ORDER BY n DESC LIMIT 3"
            ).fetchall()
            ref_total = c.execute("SELECT COALESCE(SUM(referral_earned),0) FROM users").fetchone()[0]
        hero_bal = await hero_balance_usd()
        hbal_str = f"{hero_bal:.4f}$ = {fmt(usd_to_uzs(hero_bal))}" if hero_bal else "?"
        top_str = "\n".join(f"   {r['service_name']}: {r['n']} ta" for r in top_svc) if top_svc else "   —"
        await q.edit_message_text(
            f"📊 <b>To'liq statistika</b>\n📅 {datetime.now().strftime('%d.%m.%Y %H:%M')}\n\n"
            f"👥 Foydalanuvchilar: <b>{tu}</b>\n\n"
            f"📦 <b>Buyurtmalar:</b>\n   Jami: {to} | Faol: {ta} | Yakunlangan: {tf}\n\n"
            f"💰 <b>Moliya:</b>\n   Jami daromad: {fmt(rev)}\n   Jami foyda: {fmt(prof)}\n\n"
            f"📅 <b>Bugun:</b>\n   Buyurtma: {tday_o} ta | Daromad: {fmt(tday_r)}\n\n"
            f"💳 <b>To'lovlar:</b>\n   Kutilmoqda: {pend[0]} ta ({fmt(pend[1])})\n"
            f"   Tasdiqlangan jami: {fmt(appr)}\n\n"
            f"🎁 Referal bonuslar: {fmt(ref_total)}\n\n"
            f"🏆 <b>Top xizmatlar:</b>\n{top_str}\n\n"
            f"🌐 Hero balansi: {hbal_str}",
            parse_mode=ParseMode.HTML, reply_markup=admin_kb())

    elif action == "markup":
        if not admin_can(u.id, "can_settings"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        markup = get_setting("markup_pct","30")
        ctx.user_data["state"] = "admin_markup"
        await q.edit_message_text(
            f"💹 <b>Foyiz sozlash</b>\n\nJoriy: <b>{markup}%</b>\n\n"
            f"Yangi foizni kiriting (0-1000):", parse_mode=ParseMode.HTML)

    elif action == "rate":
        if not admin_can(u.id, "can_settings"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        rate = get_setting("usd_rate","12800")
        ctx.user_data["state"] = "admin_rate"
        await q.edit_message_text(
            f"💱 <b>USD kurs sozlash</b>\n\nJoriy kurs: <b>{int(float(rate)):,} so'm</b>\n\n"
            "Yangi kursni kiriting:", parse_mode=ParseMode.HTML)

    elif action == "payinfo":
        if not admin_can(u.id, "can_settings"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        current = get_setting("payment_info","")
        ctx.user_data["state"] = "admin_payinfo"
        await q.edit_message_text(
            f"💳 <b>To'lov rekvizitini o'zgartirish</b>\n\n"
            f"Joriy:\n{current or '(ornatilmagan)'}\n\n"
            "Yangi rekvizit matnini yuboring.", parse_mode=ParseMode.HTML)

    elif action == "mintopup":
        if not admin_can(u.id, "can_settings"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        val = get_setting("min_topup","5000")
        ctx.user_data["state"] = "admin_mintopup"
        await q.edit_message_text(
            f"💰 <b>Minimal to'lov</b>\n\nJoriy: <b>{fmt(float(val))}</b>\n\n"
            "Yangi minimal to'lovni kiriting:", parse_mode=ParseMode.HTML)

    elif action == "herobal":
        bal = await hero_balance_usd()
        if bal:
            await q.answer(f"Hero balansi: {bal:.4f}$ = {fmt(usd_to_uzs(bal))}", show_alert=True)
        else:
            await q.answer("Hero balansini olishda xato!", show_alert=True)

    elif action == "pending":
        with db() as c:
            tops = c.execute(
                "SELECT t.*,u.first_name,u.username FROM topups t "
                "JOIN users u ON t.user_id=u.id WHERE t.status='pending' "
                "ORDER BY t.created_at DESC LIMIT 10"
            ).fetchall()
        if not tops:
            await q.edit_message_text("✅ Kutayotgan to'lovlar yo'q!", reply_markup=admin_kb())
        else:
            await q.edit_message_text(f"📥 <b>{len(tops)} ta kutayotgan to'lov:</b>",
                                      parse_mode=ParseMode.HTML, reply_markup=admin_kb())
            for t in tops:
                nm = f"@{t['username']}" if t['username'] else t['first_name']
                await ctx.bot.send_message(
                    u.id,
                    f"📥 <b>To'lov arizasi #{t['id']}</b>\n\n"
                    f"👤 {nm} [<code>{t['user_id']}</code>]\n"
                    f"💰 <b>{fmt(t['amount_uzs'])}</b>\n📅 {ts(t['created_at'])}",
                    parse_mode=ParseMode.HTML,
                    reply_markup=InlineKeyboardMarkup([[
                        InlineKeyboardButton("✅", callback_data=f"top_ok:{t['id']}"),
                        InlineKeyboardButton("❌", callback_data=f"top_no:{t['id']}"),
                    ]]))

    elif action == "users":
        with db() as c:
            users = c.execute("SELECT * FROM users ORDER BY total_spent DESC LIMIT 10").fetchall()
        lines = ["👥 <b>Top 10 mijoz:</b>\n"]
        for i, usr in enumerate(users, 1):
            nm = f"@{usr['username']}" if usr["username"] else usr["first_name"]
            lines.append(f"{i}. {nm} | 💰 {fmt(usr['balance_uzs'])} | 📦 {usr['orders_count']} ta")
        await q.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=admin_kb())

    # ════ MAJBURIY OBUNA ════
    elif action == "sub_list":
        with db() as c:
            channels = c.execute("SELECT * FROM sub_channels ORDER BY created_at DESC").fetchall()
        sub_on = get_setting("sub_required","0") == "1"
        toggle_label = "🔴 O'chirish" if sub_on else "🟢 Yoqish"
        toggle_val   = "0" if sub_on else "1"
        sub_status_text = "✅ Yoqilgan" if sub_on else "❌ O'chirilgan"
        lines = [f"📢 <b>Majburiy obuna kanallari</b>\n\nHolat: {sub_status_text}\n"]
        if channels:
            for ch in channels:
                st = "✅" if ch["is_active"] else "❌"
                lines.append(f"{st} {ch['title']} | <code>{ch['channel_id']}</code>")
        else:
            lines.append("Kanallar yo'q")
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton(toggle_label, callback_data=f"adm:sub_toggle:{toggle_val}")],
            [InlineKeyboardButton("➕ Kanal qo'shish", callback_data="adm:sub_add")],
            [InlineKeyboardButton("🗑 Kanal o'chirish", callback_data="adm:sub_remove")],
            [InlineKeyboardButton("🔙 Orqaga", callback_data="adm:back")],
        ])
        await q.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=kb)

    elif action.startswith("sub_toggle:"):
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        val = action.split(":")[1]
        set_setting("sub_required", val)
        status = "yoqildi ✅" if val == "1" else "o'chirildi ❌"
        await q.answer(f"Majburiy obuna {status}", show_alert=True)
        await _handle_admin_callback(q, u, "sub_list", ctx)

    elif action == "sub_add":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ctx.user_data["state"] = "add_sub_channel"
        ctx.user_data["add_ch_step"] = 1
        await q.edit_message_text(
            "📢 <b>Kanal qo'shish</b>\n\n"
            "Kanal ID sini kiriting.\n"
            "<i>Masalan: @mening_kanalim yoki -100123456789 (private kanal uchun)</i>\n\n"
            "⚠️ Bot kanalda admin bo'lishi kerak!",
            parse_mode=ParseMode.HTML)

    elif action == "sub_remove":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        with db() as c:
            channels = c.execute("SELECT * FROM sub_channels WHERE is_active=1").fetchall()
        if not channels:
            await q.answer("Faol kanallar yo'q!", show_alert=True); return
        kb = [[InlineKeyboardButton(f"🗑 {ch['title']}", callback_data=f"adm:sub_del:{ch['id']}")] for ch in channels]
        kb.append([InlineKeyboardButton("🔙 Orqaga", callback_data="adm:sub_list")])
        await q.edit_message_text("🗑 O'chirish uchun kanalni tanlang:", reply_markup=InlineKeyboardMarkup(kb))

    elif action.startswith("sub_del:"):
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ch_id = int(action.split(":")[1])
        with db() as c:
            c.execute("UPDATE sub_channels SET is_active=0 WHERE id=?", (ch_id,))
        await q.answer("✅ Kanal o'chirildi!", show_alert=True)
        await _handle_admin_callback(q, u, "sub_list", ctx)

    # ════ REFERAL SOZLAMALAR ════
    elif action == "ref_settings":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ref_on = get_setting("referral_enabled","1") == "1"
        bi = fmt(float(get_setting("referral_bonus_inviter","5000")))
        bd = fmt(float(get_setting("referral_bonus_invited","2000")))
        toggle_label = "🔴 Referal o'chirish" if ref_on else "🟢 Referal yoqish"
        toggle_val   = "0" if ref_on else "1"
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton(toggle_label, callback_data=f"adm:ref_toggle:{toggle_val}")],
            [InlineKeyboardButton("💰 Taklif qiluvchi bonusi", callback_data="adm:ref_set_inviter")],
            [InlineKeyboardButton("🎁 Taklif qilingan bonusi", callback_data="adm:ref_set_invited")],
            [InlineKeyboardButton("🔙 Orqaga", callback_data="adm:back")],
        ])
        ref_status_text = "✅ Yoqilgan" if ref_on else "❌ O'chirilgan"
        await q.edit_message_text(
            f"🔗 <b>Referal tizim sozlamalari</b>\n\n"
            f"Holat: {ref_status_text}\n"
            f"💰 Taklif qiluvchi bonusi: <b>{bi}</b>\n"
            f"🎁 Taklif qilingan bonusi: <b>{bd}</b>",
            parse_mode=ParseMode.HTML, reply_markup=kb)

    elif action.startswith("ref_toggle:"):
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        val = action.split(":")[1]
        set_setting("referral_enabled", val)
        ref_toggle_text = "yoqildi ✅" if val == "1" else "o'chirildi ❌"
        await q.answer(f"Referal {ref_toggle_text}", show_alert=True)
        await _handle_admin_callback(q, u, "ref_settings", ctx)

    elif action == "ref_set_inviter":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ctx.user_data["state"] = "set_ref_bonus_inviter"
        await q.edit_message_text(
            "💰 Taklif qiluvchi bonusini kiriting (so'mda):\n<i>Masalan: 5000</i>",
            parse_mode=ParseMode.HTML)

    elif action == "ref_set_invited":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ctx.user_data["state"] = "set_ref_bonus_invited"
        await q.edit_message_text(
            "🎁 Taklif qilingan bonusini kiriting (so'mda):\n<i>Masalan: 2000</i>",
            parse_mode=ParseMode.HTML)

    # ════ KONKURSLAR (ADMIN) ════
    elif action == "contests":
        with db() as c:
            active = c.execute("SELECT * FROM contests WHERE status='active' ORDER BY created_at DESC").fetchall()
            finished = c.execute("SELECT COUNT(*) FROM contests WHERE status='finished'").fetchone()[0]
        lines = [f"🏆 <b>Konkurslar boshqaruvi</b>\n\nFaol: {len(active)} ta | Yakunlangan: {finished} ta\n"]
        kb_rows = []
        for con in active:
            lines.append(f"\n📌 #{con['id']} <b>{con['title']}</b>\n"
                         f"   👥 {con['join_count']} ishtirokchi | ⏰ {ts(con['end_time'])}")
            kb_rows.append([
                InlineKeyboardButton(f"🎲 #{con['id']} G'oliblarni aniqlash", callback_data=f"contest_draw:{con['id']}")
            ])
        kb_rows.append([InlineKeyboardButton("➕ Yangi konkurs", callback_data="adm:contest_new")])
        kb_rows.append([InlineKeyboardButton("🔙 Orqaga", callback_data="adm:back")])
        await q.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML,
                                  reply_markup=InlineKeyboardMarkup(kb_rows))

    elif action == "contest_new":
        ctx.user_data["state"] = "contest_title"
        await q.edit_message_text(
            "🏆 <b>Yangi konkurs yaratish</b>\n\n"
            "1/5 — Konkurs sarlavhasini kiriting:", parse_mode=ParseMode.HTML)

    # ════ ADMINLAR ════
    elif action == "admins":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        with db() as c:
            admins = c.execute("SELECT * FROM admins ORDER BY created_at DESC").fetchall()
        role_names = {"moderator":"👮 Moderator","operator":"💼 Operator","senior":"🔑 Senior"}
        lines = [f"👮 <b>Adminlar ro'yxati</b>\n\nJami: {len(admins)} ta\n"]
        for a in admins:
            nm = f"@{a['username']}" if a["username"] else a["first_name"] or str(a["user_id"])
            r = role_names.get(a["role"], a["role"])
            lines.append(f"• {nm} — {r} [<code>{a['user_id']}</code>]")
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("➕ Admin qo'shish", callback_data="adm:admin_add")],
            [InlineKeyboardButton("🗑 Admin o'chirish", callback_data="adm:admin_remove")],
            [InlineKeyboardButton("🔙 Orqaga", callback_data="adm:back")],
        ])
        await q.edit_message_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=kb)

    elif action == "admin_add":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        ctx.user_data["state"] = "add_admin_id"
        ctx.user_data["add_admin_step"] = 1
        await q.edit_message_text(
            "👮 <b>Admin qo'shish</b>\n\nYangi adminning Telegram ID sini kiriting:",
            parse_mode=ParseMode.HTML)

    elif action == "admin_remove":
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        with db() as c:
            admins = c.execute("SELECT * FROM admins").fetchall()
        if not admins:
            await q.answer("Adminlar yo'q!", show_alert=True); return
        kb = [[InlineKeyboardButton(
            f"🗑 @{a['username'] or a['user_id']} ({a['role']})",
            callback_data=f"adm:admin_del:{a['user_id']}"
        )] for a in admins]
        kb.append([InlineKeyboardButton("🔙 Orqaga", callback_data="adm:admins")])
        await q.edit_message_text("🗑 O'chirish uchun adminni tanlang:", reply_markup=InlineKeyboardMarkup(kb))

    elif action.startswith("admin_del:"):
        if not is_superadmin(u.id):
            await q.answer("❌ Faqat superadmin!", show_alert=True); return
        aid = int(action.split(":")[1])
        with db() as c:
            c.execute("DELETE FROM admins WHERE user_id=?", (aid,))
        await q.answer(f"✅ Admin {aid} o'chirildi!", show_alert=True)
        await _handle_admin_callback(q, u, "admins", ctx)

    elif action == "back":
        markup = get_setting("markup_pct","30")
        rate   = get_setting("usd_rate","12800")
        min_t  = get_setting("min_topup","5000")
        pay    = "✅" if get_setting("payment_info") else "❌"
        with db() as c:
            pending = c.execute("SELECT COUNT(*) FROM topups WHERE status='pending'").fetchone()[0]
        await q.edit_message_text(
            f"⚙️ <b>Admin panel</b>\n\n"
            f"💹 Foyiz: <b>{markup}%</b>\n"
            f"💱 USD kurs: <b>{int(float(rate)):,} so'm</b>\n"
            f"💰 Min to'lov: <b>{fmt(float(min_t))}</b>\n"
            f"💳 Rekvizit: {pay}\n"
            f"⏳ Kutayotgan to'lovlar: <b>{pending} ta</b>",
            parse_mode=ParseMode.HTML, reply_markup=admin_kb())

    # ════ EXCEL ════
    elif action == "xl:all":
        if not admin_can(u.id, "can_excel"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        await q.edit_message_text("⏳ Excel fayl tayyorlanmoqda...")
        data = build_excel_all()
        fname = f"herosms_report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        await ctx.bot.send_document(
            u.id, InputFile(io.BytesIO(data), filename=fname),
            caption=f"📊 <b>To'liq hisobot</b>\n📅 {datetime.now().strftime('%d.%m.%Y %H:%M')}",
            parse_mode=ParseMode.HTML)
        await q.edit_message_text("✅ Excel yuborildi!", reply_markup=admin_kb())

    elif action == "xl:topups":
        if not admin_can(u.id, "can_excel"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        await q.edit_message_text("⏳ To'lovlar yuklanmoqda...")
        data = build_excel_topups()
        fname = f"topups_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        await ctx.bot.send_document(u.id, InputFile(io.BytesIO(data), filename=fname),
                                    caption="💳 <b>To'lov arizalari</b>", parse_mode=ParseMode.HTML)
        await q.edit_message_text("✅ Yuborildi!", reply_markup=admin_kb())

    elif action == "xl:orders":
        if not admin_can(u.id, "can_excel"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        await q.edit_message_text("⏳ Buyurtmalar yuklanmoqda...")
        data = build_excel_orders()
        fname = f"orders_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        await ctx.bot.send_document(u.id, InputFile(io.BytesIO(data), filename=fname),
                                    caption="📦 <b>Buyurtmalar</b>", parse_mode=ParseMode.HTML)
        await q.edit_message_text("✅ Yuborildi!", reply_markup=admin_kb())

    elif action == "xl:users":
        if not admin_can(u.id, "can_excel"):
            await q.answer("❌ Sizda bu huquq yo'q!", show_alert=True); return
        await q.edit_message_text("⏳ Foydalanuvchilar yuklanmoqda...")
        data = build_excel_users()
        fname = f"users_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        await ctx.bot.send_document(u.id, InputFile(io.BytesIO(data), filename=fname),
                                    caption="👥 <b>Foydalanuvchilar</b>", parse_mode=ParseMode.HTML)
        await q.edit_message_text("✅ Yuborildi!", reply_markup=admin_kb())


# ══════════════════════════════════════════════════════════════
# ADMIN BUYRUQLAR
# ══════════════════════════════════════════════════════════════
async def cmd_addbal(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not (is_admin(update.effective_user.id) and admin_can(update.effective_user.id, "can_topup")): return
    try:
        args = update.message.text.split()
        uid, amount = int(args[1]), float(args[2])
        add_balance(uid, amount)
        bal = get_balance(uid)
        await update.message.reply_text(f"✅ {uid} ga {fmt(amount)} qo'shildi. Balans: {fmt(bal)}")
        try:
            await ctx.bot.send_message(uid,
                f"✅ <b>Hisobingizga {fmt(amount)} qo'shildi!</b>\nBalans: <code>{fmt(bal)}</code>",
                parse_mode=ParseMode.HTML)
        except: pass
    except Exception as e:
        await update.message.reply_text(f"❌ {e}\nIshlatish: /addbal USER_ID MIQDOR_SOM")

async def cmd_setbal(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not is_superadmin(update.effective_user.id): return
    try:
        args = update.message.text.split()
        uid, amount = int(args[1]), float(args[2])
        with db() as c:
            c.execute("UPDATE users SET balance_uzs=? WHERE id=?", (amount, uid))
        await update.message.reply_text(f"✅ {uid} balansi {fmt(amount)} ga o'rnatildi.")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")

async def cmd_ban(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not admin_can(update.effective_user.id, "can_ban"): return
    try:
        uid = int(update.message.text.split()[1])
        with db() as c:
            c.execute("UPDATE users SET is_banned=1 WHERE id=?", (uid,))
        await update.message.reply_text(f"🚫 {uid} bloklandi.")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")

async def cmd_unban(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not admin_can(update.effective_user.id, "can_ban"): return
    try:
        uid = int(update.message.text.split()[1])
        with db() as c:
            c.execute("UPDATE users SET is_banned=0 WHERE id=?", (uid,))
        await update.message.reply_text(f"✅ {uid} blokdan chiqarildi.")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")

async def cmd_userinfo(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    try:
        uid = int(update.message.text.split()[1])
        u = get_user(uid)
        if not u:
            await update.message.reply_text("Foydalanuvchi topilmadi."); return
        with db() as c:
            oc   = c.execute("SELECT COUNT(*) FROM orders WHERE user_id=?", (uid,)).fetchone()[0]
            tops = c.execute("SELECT COUNT(*),COALESCE(SUM(amount_uzs),0) FROM topups WHERE user_id=? AND status='approved'", (uid,)).fetchone()
        await update.message.reply_text(
            f"👤 <b>Foydalanuvchi #{uid}</b>\n\n"
            f"Ism: {u['first_name']} {u['last_name'] or ''}\n"
            f"Username: @{u['username'] or '—'}\n"
            f"Holat: {'🚫 Bloklangan' if u['is_banned'] else '✅ Faol'}\n\n"
            f"💰 Balans: {fmt(u['balance_uzs'])}\n"
            f"📥 Jami to'lagan: {fmt(u['total_topup'])}\n"
            f"📦 Sarflagan: {fmt(u['total_spent'])}\n"
            f"🛒 Buyurtmalar: {oc} ta\n"
            f"💳 To'lovlar: {tops[0]} ta ({fmt(tops[1])})\n"
            f"👥 Referallar: {u['referral_count']} ta ({fmt(u['referral_earned'])})\n\n"
            f"📅 Ro'yxatdan: {ts(u['created_at'])}\n"
            f"⏱ So'nggi: {ts(u['last_seen'])}",
            parse_mode=ParseMode.HTML)
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")

async def cmd_broadcast(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not admin_can(update.effective_user.id, "can_broadcast"): return
    text = update.message.text.partition(" ")[2]
    if not text:
        ctx.user_data["state"] = "admin_broadcast"
        await update.message.reply_text("📡 Broadcast xabarini yuboring:", reply_markup=cancel_kb())
        return
    await _do_broadcast(update, ctx, text)

async def cmd_excel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not admin_can(update.effective_user.id, "can_excel"): return
    await update.message.reply_text("⏳ Excel tayyorlanmoqda...")
    data = build_excel_all()
    fname = f"herosms_report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    await update.message.reply_document(
        InputFile(io.BytesIO(data), filename=fname),
        caption="📊 <b>To'liq hisobot (Excel)</b>", parse_mode=ParseMode.HTML)

async def cmd_addadmin(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/addadmin USER_ID [moderator|operator|senior]"""
    if not is_superadmin(update.effective_user.id): return
    try:
        args = update.message.text.split()
        uid  = int(args[1])
        role = args[2] if len(args) > 2 else "moderator"
        perms = {
            "moderator": (1, 0, 0, 0, 0),
            "operator":  (1, 1, 1, 0, 1),
            "senior":    (1, 1, 1, 1, 1),
        }
        p = perms.get(role, (1, 0, 0, 0, 0))
        with db() as c:
            c.execute(
                "INSERT OR REPLACE INTO admins(user_id,role,can_topup,can_ban,can_broadcast,can_settings,can_excel,added_by) "
                "VALUES(?,?,?,?,?,?,?,?)",
                (uid, role, p[0], p[1], p[2], p[3], p[4], update.effective_user.id))
        await update.message.reply_text(f"✅ {uid} admin sifatida qo'shildi. Rol: {role}")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}\nIshlatish: /addadmin USER_ID [moderator|operator|senior]")

async def cmd_removeadmin(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/removeadmin USER_ID"""
    if not is_superadmin(update.effective_user.id): return
    try:
        uid = int(update.message.text.split()[1])
        with db() as c:
            c.execute("DELETE FROM admins WHERE user_id=?", (uid,))
        await update.message.reply_text(f"✅ {uid} admin ro'yxatidan o'chirildi.")
    except Exception as e:
        await update.message.reply_text(f"❌ {e}")

# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════
def main():
    init_db()
    logger.info("📦 Ma'lumotlar bazasi tayyor")

    app = Application.builder().token(BOT_TOKEN).build()

    # Foydalanuvchi
    app.add_handler(CommandHandler("start",        cmd_start))

    # Admin buyruqlari
    app.add_handler(CommandHandler("addbal",       cmd_addbal))
    app.add_handler(CommandHandler("setbal",       cmd_setbal))
    app.add_handler(CommandHandler("ban",          cmd_ban))
    app.add_handler(CommandHandler("unban",        cmd_unban))
    app.add_handler(CommandHandler("userinfo",     cmd_userinfo))
    app.add_handler(CommandHandler("broadcast",    cmd_broadcast))
    app.add_handler(CommandHandler("excel",        cmd_excel))
    app.add_handler(CommandHandler("addadmin",     cmd_addadmin))
    app.add_handler(CommandHandler("removeadmin",  cmd_removeadmin))

    app.add_handler(CallbackQueryHandler(callback_handler))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    logger.info("🚀 VirtualSMS Bot (KENGAYTIRILGAN) ishga tushdi!")
    logger.info("✅ Yangi xususiyatlar: Majburiy obuna | Referal | Konkurs | Admin rollari")
    app.run_polling(allowed_updates=["message", "callback_query"])

if __name__ == "__main__":
    main()