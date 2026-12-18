"""
DAVOMAT BOTI  (bitta fayl)
Funksiyalar: lokatsiya, yuzni aniqlash, kech qolish hisobi, Excel hisobot,
eslatmalar, bir nechta admin va bo'limlar.

O'RNATISH (bir marta):
    pip install aiogram openpyxl tzdata setuptools numpy opencv-python-headless face_recognition
    (Linux'da avval: sudo apt install build-essential cmake python3-dev)
    Yuz tekshiruvi kerak bo'lmasa, FACE_CHECK = False qiling va oxirgi 3 ta
    kutubxonani (numpy, opencv, face_recognition) o'rnatmasangiz ham bo'ladi.

ISHGA TUSHIRISH:
    Tokenni muhit o'zgaruvchisiga yozing (xavfsizroq):
        Linux/Mac:  export BOT_TOKEN="123456:ABC..."
        Windows:    set BOT_TOKEN=123456:ABC...
    keyin:  python bot_tayyor.py
    (yoki tokenni pastdagi TOKEN qatoriga to'g'ridan-to'g'ri yozsangiz ham bo'ladi)

OPEN APP (admin oynasi): hech narsa qilish shart emas — bot o'zi bepul HTTPS tunnel ochadi
    (cloudflared birinchi ishga tushishda avtomatik yuklanadi). Doimiy domeningiz bo'lsa:
        Windows:    set WEBAPP_URL=https://davomat.sizning-domen.uz
"""
import asyncio
import gzip
import hashlib
import hmac
import html
import io
import json
import logging
import math
import os
import platform
import re
import shutil
import sqlite3
import random
import signal
import socket
import stat
import struct
import subprocess
import sys
import tempfile
import time as _time
import urllib.request

if __name__ == "__main__" and not os.environ.get("DAVOMAT_CHILD") and not os.environ.get("RENDER"):
    # Kuzatuvchi: bot yiqilsa 5 soniyadan keyin o'zi qayta yoqadi (alohida fayl kerak emas).
    import subprocess
    import time as _time
    _fast = 0
    while True:
        _t0 = _time.time()
        _code = subprocess.call([sys.executable, os.path.abspath(__file__)],
                                env={**os.environ, "DAVOMAT_CHILD": "1"})
        if _code == 0:
            sys.exit(0)
        _fast = _fast + 1 if _time.time() - _t0 < 15 else 0
        if _fast >= 3:   # sozlama xatosi (token, kutubxona...) — cheksiz aylanmaymiz
            sys.exit(_code)
        print(f"Bot to'xtadi (kod {_code}). 5 soniyadan keyin qayta yoqiladi...", flush=True)
        _time.sleep(5)
from datetime import datetime, date, time, timedelta
from urllib.parse import parse_qsl, quote, urlparse
from zoneinfo import ZoneInfo

from aiohttp import web
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.base import BaseStorage
from aiogram.types import (
    BufferedInputFile, CallbackQuery, InlineKeyboardButton,
    InlineKeyboardMarkup, KeyboardButton, Message, ReplyKeyboardMarkup,
    ReplyKeyboardRemove, BotCommand, BotCommandScopeChat, BotCommandScopeDefault,
    MenuButtonWebApp, MenuButtonDefault, WebAppInfo,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ======================= SOZLAMALAR (SHUNI O'ZGARTIRING) =======================
def _read_token() -> str:
    """Token: BOT_TOKEN muhit o'zgaruvchisi yoki bot yonidagi token.txt faylidan olinadi (kodda saqlanmaydi)."""
    t = (os.environ.get("BOT_TOKEN") or "").strip()
    if not t:
        try:
            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "token.txt"), encoding="utf-8") as f:
                t = f.read().strip()
        except OSError:
            t = ""
    return t or "BOT_TOKENINGIZ"


TOKEN = _read_token()   # @BotFather bergan token'ni BOT_TOKEN yoki token.txt ga yozing
SUPER_ADMINS = {6069854654, 362096914, 8000459175}   # Bosh adminlar Telegram ID (hamma narsani ko'radi)

# Filiallar: har biri uchun nom va koordinata (Google Maps'dan: o'ng tugma -> raqamlar)
OFFICES = [
    {"name": "Sum Mobile", "lat": 41.556299, "lon": 60.620870},
    {"name": "MobiPlus", "lat": 41.556829, "lon":  60.621447},   # <-- 2-filial koordinatalarini yozing
    {"name": "MobiPlus service", "lat": 41.556014, "lon": 60.621432},   # <-- 3-filial koordinatalarini yozing
]
# Koordinata yozilmagan (None) filial ro'yxatdan o'tishda ko'rsatilmaydi.
APPROVAL_REQUIRED = True   # True = yangi ishchini admin tasdiqlaydi (adminlar o'zi avtomatik tasdiqlanadi)
STRICT_BRANCH = True    # True = ishchi faqat O'Z filialida belgilaydi; False = istalgan filialda
MAX_DISTANCE_M = 50   # Filialdan necha metr ichida qabul qilinadi

WORK_START = time(9, 0)                  # UMUMIY ish boshlanishi (alohida vaqt belgilanmagan ishchilar uchun)
WORK_END = time(18, 0)                   # UMUMIY ish tugashi  (ishchiga alohida: /ish_vaqti)
LATE_GRACE_MIN = 0                       # Imtiyoz (daqiqa): 0 = 09:01 dan boshlab kech qolgan. Masalan 5 bo'lsa: 5 daqiqagacha kechikish kechiriladi, 8 daqiqa kech kelsa — 3 daqiqa (8 − 5) hisoblanadi
WORK_DAYS = {0, 1, 2, 3, 4, 5, 6}   # 0=Dushanba ... 6=Yakshanba (hozir haftada 7 kun ishlanadi, dam olish kuni yo'q)

REMINDER_IN_MIN = (5, 3)                 # «Keldim» eslatmalari: ish boshlanishidan necha daqiqa oldin (masalan 9:00 bo'lsa — 8:55 va 8:57)
REMINDER_OUT_MIN = (5, 3)                # «Ketdim» eslatmalari: ish tugashidan necha daqiqa oldin (masalan 18:00 bo'lsa — 17:55 va 17:57)
# «Ketdim» eslatmasi har bir ishchining o'z ish tugash vaqtida yuboriladi

# --- JARIMALAR VA ERTALABKI HISOBOT ---
LUNCH_MIN = 30                            # Abet (tushlik) uchun beriladi: «Abetga ketdim» bosilgandan boshlab necha daqiqa
LUNCH_FINE_PER_MIN = 2_000                # Abetdan kech qolgan har bir daqiqa uchun jarima (so'm)
LATE_FINE_PER_MIN = 2_000                 # Ishga kech qolgan HAR BIR DAQIQA uchun jarima (so'm); Open App > Sozlamalar dan o'zgartirsa bo'ladi
BONUS_MIN = 240                           # BONUS VAQT: har bir ishchiga OYIGA beriladigan kechikish vaqti (daqiqa; 240 = 4 soat). Kech kelsa, kechikkan daqiqalar shundan yechiladi va bonus tugaguncha jarima yozilmaydi. 0 = o'chirilgan. Open App > Sozlamalar > Bonus vaqt dan o'zgartirsa bo'ladi
ABSENT_FINE = 30_000   # Umuman kelmagan kun uchun jarima (so'm) — O'ZINGIZ BELGILANG
MAX_MANUAL_FINE = 10_000_000             # Qo'lda yoziladigan bitta jarimaning eng katta summasi (xato yozilib ketmasin uchun)
REPORT_TIME = time(10, 0)                # Adminga ertalabki hisobot yuboriladigan vaqt

# --- NAVBATCHILIK (Open App > Sozlamalar > Navbatchilik): filiallar bo'yicha, har kunga 1 ta qorovul ---
GUARD_DAYS = 7                           # Bugundan boshlab necha kunga navbatchi belgilanadi
GUARD_REMIND_TIME = time(20, 0)          # Navbatchilikdan 1 kun oldin xabar SHU VAQTDA boradi (20:00 = ertangi navbatchiga)
GUARD_TEXT = ("🛡 <b>Ertaga siz navbatchisiz.</b>\n"
              "🏢 Filial: <b>{office}</b>\n📅 Sana: <b>{date}</b>\n"
              "Iltimos, o'z vaqtida keling.")          # {office} va {date} avtomatik almashadi
GUARD_CANCEL_TEXT = "🛡 {date} kungi «{office}» filialidagi navbatchiligingiz bekor qilindi."
HOLIDAYS = set()                         # Dam olish kunlari, masalan {"2026-11-01", "2026-12-31"}
def _face_libs_ok() -> bool:
    try:
        import cv2, face_recognition, numpy  # noqa: F401
        return True
    except Exception:
        return False


FACE_CHECK = _face_libs_ok()   # Yuz kutubxonalari o'rnatilgan bo'lsa AVTOMATIK yoqiladi (qo'lda o'chirish: False)
FACE_TOLERANCE = 0.5                     # Kichik = qattiqroq (0.45–0.6 oralig'ida sinab ko'ring)
LIVE_VIDEO_ONLY = True   # True = faqat dumaloq video (galereyadan rasm qabul qilinmaydi)
MAX_FACE_ATTEMPTS = 5                    # Yuz mos kelmasa nechta urinish beriladi
FACE_ON_OUT = True                       # «Ketdim» bosilganda ham yuz tekshirilsin
FACE_ON_LUNCH = True                     # «Abetga ketdim» / «Abetdan keldim» da ham yuz tekshirilsin
LOC_FACE_MAX_SEC = 180                   # Joylashuv yuborilgandan keyin yuz videosi shuncha soniya ichida kelishi shart
LOC_MAX_AGE_SEC = 180                    # Joylashuv xabari shundan eski bo'lsa rad etiladi (kompyuter soati aniq bo'lishi kerak)
STRICT_LOCATION = True                   # Faqat tugma orqali yuborilgan joriy GPS (xaritadan tanlangan/jonli emas)
GPS_ACCURACY_BONUS_M = 0                 # GPS xatosi uchun yengillik: filial masofasi hisobidan shuncha metrgacha (aniqlik ma'lumoti bo'lsa) ayiriladi (bino ichida GPS 30–80 m xato beradi)
ALLOW_NO_ACCURACY = True                 # True = tugma orqali kelgan, lekin GPS aniqligi berilmagan joylashuv ham qabul qilinadi (ayrim telefonlar/Telegram Desktop aniqlik bermaydi); hisobotda «aniqlik yo'q» deb belgilanadi
NOTIFY_NO_ACCURACY = False               # True = aniqligi yo'q joylashuv qabul qilinganda adminlarga har safar ogohlantirish boradi
SEND_BACKUP_TO_ADMIN = True              # Kunlik Excel + baza (.db) nusxasi bosh adminlarga Telegram orqali ham yuboriladi (YUZ KODLARISIZ; to'liq nusxa faqat kompyuterdagi BACKUP_DIR da)
EARLIEST_IN_MIN = 120                    # «Keldim» ish boshlanishidan necha daqiqa oldin ochiladi
MIN_STAY_MIN = 10                        # «Ketdim» «Keldim» dan kamida necha daqiqa keyin bosiladi
NO_OUT_WAIT_MIN = 60                     # «Ketdim» bosilmasa: ish tugagach shuncha daqiqa o'tgach ishchi va adminlarga xabar boradi
NO_OUT_FINE = 0                          # «Ketdim» bosmaganlarga jarima (so'm). 0 = jarima yozilmaydi, faqat xabar boradi
EARLY_OUT_NOTIFY_MIN = 15                # Ish tugashidan shuncha daqiqadan ko'p oldin ketsa, adminlarga xabar boradi
LATE_OUT_UNTIL_HOUR = 6                  # Ish yarim tundan o'tib ketsa: shu soatgacha «Ketdim» kechagi kunga yoziladi
FACE_DUP_TOLERANCE = 0.45                # Yangi yuz boshqa ishchinikiga shuncha (yoki yaqinroq) o'xshasa, takroriy hisoblanadi
KEEP_MONTHS = 3                          # Davomat/jarima/avans/mukofot ma'lumotlari necha oy saqlanadi (eskilari avtomatik o'chadi). 0 = o'chirmaslik
AUDIT_KEEP_DAYS = 365                    # Jurnal yozuvlari necha kun saqlanadi
HEARTBEAT_GAP_MIN = 5                    # Bot shuncha daqiqadan ko'p o'chiq turgan bo'lsa, qayta yoqilganda bosh adminlarga xabar beriladi
LEAVE_MAX_PER_DAY = 3                    # Ishchi bir kunda nechta ruxsat so'rovi yubora oladi
FSM_TTL_MIN = 30                         # Yarim qolgan jarayon (joylashuv/yuz/sabab kutish) necha daqiqadan keyin bekor bo'ladi
BACKUP_DIR = os.path.join(os.environ.get("DATA_DIR") or "", "backups")                   # Bazaning kunlik zaxira nusxalari shu papkada saqlanadi
BACKUP_KEEP = 14                         # Oxirgi nechta zaxira nusxa saqlansin
BACKUP_HOUR = 20                         # Kunlik zaxira soat nechada olinadi va adminlarga yuboriladi (20 = 20:00)
MAX_ACCURACY_M = 50                      # GPS aniqligi shundan yomon bo'lsa rad etiladi (None = o'chirish). MAX_DISTANCE_M dan katta bo'lmasin: aks holda aniqlik 100 m bo'lgan nuqta 50 m ichida "ko'rinib" o'tib ketadi
TZ = ZoneInfo("Asia/Tashkent")

# --- OPEN APP (admin uchun jarima/kechikish oynasi) ---
WEBAPP_URL = os.environ.get("WEBAPP_URL") or os.environ.get("RENDER_EXTERNAL_URL") or ""   # Render o'zi RENDER_EXTERNAL_URL beradi   # bot kompyuteriga olib boruvchi HTTPS manzil, masalan https://davomat.sizning-domen.uz
TUNNEL_TOKEN = os.environ.get("TUNNEL_TOKEN") or ""   # Cloudflare DOIMIY tunnel tokeni (manzil o'zgarmaydi). WEBAPP_URL bilan birga yoziladi
WEBAPP_PORT = int(os.environ.get("WEBAPP_PORT") or os.environ.get("PORT") or 8082)   # bot ichidagi veb-server porti
WEBAPP_PAGE = os.environ.get("WEBAPP_PAGE") or ""   # ixtiyoriy: sahifani alohida joyda (masalan GitHub Pages) saqlash uchun; bo'sh = sahifani bot o'zi beradi (alohida fayl kerak emas)
MANUAL_URL = bool(WEBAPP_URL)   # (avtomatik) WEBAPP_URL qo'lda yozilgan bo'lsa, tayyor sahifa ishlatilmaydi
PAGE_OK = False   # (avtomatik) WEBAPP_PAGE dagi sahifa topilsa True bo'ladi
AUTO_TUNNEL = not os.environ.get("RENDER")   # Render'da o'chiq (Render o'zi HTTPS manzil beradi). Kompyuterda True   # True = WEBAPP_URL yozilmagan bo'lsa, bot o'zi bepul Cloudflare tunnel ochadi (domen kerak emas)
DATA_DIR = os.environ.get("DATA_DIR") or ""   # Render: /data (doimiy disk). Bo'sh = joriy papka (kompyuterda ishlaganda)
if DATA_DIR:
    os.makedirs(DATA_DIR, exist_ok=True)
DB_FILE = os.path.join(DATA_DIR, "davomat.db") if DATA_DIR else "davomat.db"
# ================================================================================


def _check_face_libs():
    if not FACE_CHECK:
        return
    try:
        import cv2, face_recognition, numpy  # noqa: F401
    except ImportError:
        raise SystemExit("Yuz tekshiruvi uchun kutubxonalar o'rnatilmagan:\n"
                         "  pip install numpy opencv-python-headless face_recognition\n"
                         "yoki FACE_CHECK = False qiling.")


logging.basicConfig(level=logging.INFO)


def _check_office_overlap():
    """Filiallar orasidagi masofa ruxsat radiusidan kichik bo'lsa — logda ogohlantiradi."""
    offs = [o for o in OFFICES if o.get("lat") is not None and o.get("lon") is not None]
    for i in range(len(offs)):
        for j in range(i + 1, len(offs)):
            d = haversine(offs[i]["lat"], offs[i]["lon"], offs[j]["lat"], offs[j]["lon"])
            if d <= 2 * MAX_DISTANCE_M:
                logging.warning("⚠️ «%s» va «%s» filiallari orasi atigi %d m (radius %d m) — zonalar qoplanadi. "
                                "Koordinatalarni tekshiring!", offs[i]["name"], offs[j]["name"], int(d), MAX_DISTANCE_M)


if TOKEN == "BOT_TOKENINGIZ":
    raise SystemExit("Bot tokeni kiritilmagan.\n"
                     "  1) BOT_TOKEN muhit o'zgaruvchisini o'rnating, yoki\n"
                     "  2) Render: Environment bo'limiga BOT_TOKEN qo'shing.")
bot = Bot(TOKEN)

RESTORE_FILE = DB_FILE + ".restore"
if os.path.exists(RESTORE_FILE):   # /tiklash orqali yuborilgan baza: eskisi .before_restore ga saqlanadi
    try:
        if os.path.exists(DB_FILE):
            shutil.copy2(DB_FILE, DB_FILE + ".before_restore")
        for _ext in ("-wal", "-shm"):
            if os.path.exists(DB_FILE + _ext):
                os.remove(DB_FILE + _ext)
        os.replace(RESTORE_FILE, DB_FILE)
        logging.warning("♻️ Baza /tiklash orqali almashtirildi.")
    except Exception:
        logging.exception("Bazani tiklashda xato")

db = sqlite3.connect(DB_FILE, timeout=30, check_same_thread=False)
db.execute("PRAGMA journal_mode=WAL")      # o'qish/yozish bir-birini bloklamasin
db.execute("PRAGMA busy_timeout=30000")    # "database is locked" o'rniga 30 s gacha kutadi
db.execute("PRAGMA synchronous=NORMAL")
db.row_factory = sqlite3.Row
db.executescript("""
CREATE TABLE IF NOT EXISTS departments(
    id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE);
CREATE TABLE IF NOT EXISTS users(
    id INTEGER PRIMARY KEY, name TEXT, dept_id INTEGER, active INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS admins(
    user_id INTEGER PRIMARY KEY, dept_id INTEGER);   -- dept_id NULL = hamma bo'lim
CREATE TABLE IF NOT EXISTS attendance(
    user_id INTEGER, date TEXT, in_time TEXT, out_time TEXT,
    late_min INTEGER DEFAULT 0, in_dist INTEGER, out_dist INTEGER,
    PRIMARY KEY(user_id, date));
CREATE TABLE IF NOT EXISTS fines(
    user_id INTEGER, date TEXT, kind TEXT, amount INTEGER,   -- kind: late | absent
    PRIMARY KEY(user_id, date, kind));
CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT);
""")
try:
    db.execute("ALTER TABLE users ADD COLUMN face BLOB")   # yuz kodi (rasm saqlanmaydi!)
except sqlite3.OperationalError:
    pass
try:
    db.execute("ALTER TABLE users ADD COLUMN created TEXT")   # ro'yxatdan o'tgan sana
except sqlite3.OperationalError:
    pass
try:
    db.execute("ALTER TABLE users ADD COLUMN office TEXT")   # ishchining filiali (nomi)
except sqlite3.OperationalError:
    pass
try:
    db.execute("ALTER TABLE users ADD COLUMN pending INTEGER DEFAULT 0")   # 1 = admin tasdiqlashini kutmoqda
except sqlite3.OperationalError:
    pass
for _col in ("phone", "rel_phone"):          # ishchining o'z raqami va qarindoshining raqami
    try:
        db.execute(f"ALTER TABLE users ADD COLUMN {_col} TEXT")
    except sqlite3.OperationalError:
        pass
for _col in ("work_start", "work_end"):      # ishchining alohida ish vaqti ("HH:MM"); NULL = umumiy vaqt
    try:
        db.execute(f"ALTER TABLE users ADD COLUMN {_col} TEXT")
    except sqlite3.OperationalError:
        pass
db.execute("""CREATE TABLE IF NOT EXISTS manual_fines(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, date TEXT, amount INTEGER,
    reason TEXT, by_admin INTEGER, created TEXT, cancelled INTEGER DEFAULT 0)""")
db.execute("""CREATE TABLE IF NOT EXISTS leave_requests(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, date TEXT, reason TEXT,
    status TEXT DEFAULT 'pending', created TEXT, decided_by INTEGER)""")
db.execute("""CREATE TABLE IF NOT EXISTS audit(
    id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, admin_id INTEGER, admin_name TEXT,
    action TEXT, target INTEGER, target_name TEXT, details TEXT)""")
db.execute("""CREATE TABLE IF NOT EXISTS fsm_state(
    key TEXT PRIMARY KEY, state TEXT, data TEXT, updated REAL)""")
db.execute("""CREATE TABLE IF NOT EXISTS salaries(
    user_id INTEGER, month TEXT, amount INTEGER, PRIMARY KEY(user_id, month))""")   # oylik: shu oydan boshlab amal qiladi
db.execute("""CREATE TABLE IF NOT EXISTS pay_ops(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, date TEXT, kind TEXT, amount INTEGER,
    note TEXT, by_admin INTEGER, created TEXT, cancelled INTEGER DEFAULT 0)""")   # kind: bonus | advance
db.execute("""CREATE TABLE IF NOT EXISTS announcements(
    id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, admin_id INTEGER, admin_name TEXT,
    branches TEXT, text TEXT, total INTEGER, sent INTEGER)""")   # e'lonlar tarixi (sent NULL = yuborilmoqda)
db.execute("""CREATE TABLE IF NOT EXISTS loc_log(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, ts TEXT, lat REAL, lon REAL)""")   # soxta GPS'ni aniqlash uchun
for _col in ("in_noacc", "out_noacc", "bonus_used", "lunch_bonus_used"):
    try:
        db.execute(f"ALTER TABLE attendance ADD COLUMN {_col} INTEGER DEFAULT 0")
    except sqlite3.OperationalError:
        pass
db.execute("UPDATE users SET created=? WHERE created IS NULL",
           (datetime.now(TZ).strftime("%Y-%m-%d"),))
try:
    db.execute("ALTER TABLE attendance ADD COLUMN lunch_late INTEGER DEFAULT 0")   # abetdan necha daqiqa kech qaytgan
except sqlite3.OperationalError:
    pass
for _col in ("in_office", "out_office", "lunch_out", "lunch_in"):
    try:
        db.execute(f"ALTER TABLE attendance ADD COLUMN {_col} TEXT")
    except sqlite3.OperationalError:
        pass
db.commit()


class SqliteStorage(BaseStorage):
    """FSM holatini bazada saqlaydi: bot qayta yoqilsa ham jarayon uzilmaydi.
    FSM_TTL_MIN daqiqadan eski holat avtomatik bekor bo'ladi (ishchi tiqilib qolmasin)."""

    def __init__(self, conn, ttl_min=30):
        self.conn, self.ttl = conn, ttl_min * 60

    @staticmethod
    def _k(key):
        return ":".join(str(getattr(key, f, "") or "") for f in
                        ("bot_id", "chat_id", "user_id", "thread_id", "destiny", "business_connection_id"))

    def _row(self, key):
        k = self._k(key)
        r = self.conn.execute("SELECT state, data, updated FROM fsm_state WHERE key=?", (k,)).fetchone()
        if r and datetime.now().timestamp() - (r["updated"] or 0) > self.ttl:
            self.conn.execute("DELETE FROM fsm_state WHERE key=?", (k,))
            self.conn.commit()
            return None
        return r

    def _save(self, key, state, data):
        k = self._k(key)
        if state is None and not data:
            self.conn.execute("DELETE FROM fsm_state WHERE key=?", (k,))
        else:
            self.conn.execute("INSERT OR REPLACE INTO fsm_state(key,state,data,updated) VALUES(?,?,?,?)",
                              (k, state, json.dumps(data or {}), datetime.now().timestamp()))
        self.conn.commit()

    async def set_state(self, key, state=None):
        st = state.state if isinstance(state, State) else state
        r = self._row(key)
        self._save(key, st, json.loads(r["data"]) if r and r["data"] else {})

    async def get_state(self, key):
        r = self._row(key)
        return r["state"] if r else None

    async def set_data(self, key, data):
        r = self._row(key)
        self._save(key, r["state"] if r else None, dict(data))

    async def get_data(self, key):
        r = self._row(key)
        try:
            return json.loads(r["data"]) if r and r["data"] else {}
        except Exception:
            return {}

    async def update_data(self, key, data):
        cur = await self.get_data(key)
        cur.update(data)
        await self.set_data(key, cur)
        return dict(cur)

    async def close(self):
        pass


dp = Dispatcher(storage=SqliteStorage(db, FSM_TTL_MIN))

NAME_CACHE = {}   # Telegram ID -> ism (jurnalda ro'yxatdan o'tmagan adminlar ismi ham chiqishi uchun)


@dp.message.outer_middleware()
async def _remember_name_msg(handler, event, data):
    if event.from_user:
        NAME_CACHE[event.from_user.id] = event.from_user.full_name
    return await handler(event, data)


@dp.callback_query.outer_middleware()
async def _remember_name_cb(handler, event, data):
    if event.from_user:
        NAME_CACHE[event.from_user.id] = event.from_user.full_name
    return await handler(event, data)


# ------------------------------- YORDAMCHILAR -------------------------------
def now() -> datetime:
    return datetime.now(TZ)


def haversine(lat1, lon1, lat2, lon2) -> float:
    """Ikki nuqta orasidagi masofa (metr)."""
    r = 6371000
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp_, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp_ / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def get_user(uid):
    return db.execute("SELECT * FROM users WHERE id=? AND active=1", (uid,)).fetchone()


def get_pending(uid):
    return db.execute("SELECT * FROM users WHERE id=? AND pending=1", (uid,)).fetchone()


def dept_name(dept_id):
    if dept_id is None:
        return "—"
    r = db.execute("SELECT name FROM departments WHERE id=?", (dept_id,)).fetchone()
    return r["name"] if r else "—"


def admin_scope(uid):
    """None -> admin emas | 'ALL' -> admin (hamma huquqlar, hamma bo'lim). Admin turlari yo'q."""
    if uid in SUPER_ADMINS:
        return "ALL"
    r = db.execute("SELECT 1 FROM admins WHERE user_id=?", (uid,)).fetchone()
    return None if r is None else "ALL"


def scope_param(scope):
    return None if scope == "ALL" else scope


def users_in_scope(scope):
    return db.execute(
        "SELECT * FROM users WHERE active=1 AND (:d IS NULL OR dept_id=:d) ORDER BY name",
        {"d": scope_param(scope)},
    ).fetchall()


EXTRA_HOLIDAYS = set()   # Open App'dan qo'shilgan bayram kunlari (bazada saqlanadi)


def load_holidays():
    global EXTRA_HOLIDAYS
    try:
        EXTRA_HOLIDAYS = set(json.loads(meta_get("holidays") or "[]"))
    except Exception:
        EXTRA_HOLIDAYS = set()


def save_holidays(days):
    global EXTRA_HOLIDAYS
    EXTRA_HOLIDAYS = set(days)
    meta_set("holidays", json.dumps(sorted(EXTRA_HOLIDAYS)))






# ---------------- NAVBATCHILIK (qorovul): filial -> kun -> bitta ishchi ----------------
# Saqlash: meta["guard"] = {"YYYY-MM-DD": {"Filial nomi": {"u": ishchi_id, "s": 0|1|2}}}
# s: 0 = xabar hali yuborilmagan, 1 = yuborilgan, 2 = yuborib bo'lmadi
def load_guard() -> dict:
    try:
        d = json.loads(meta_get("guard") or "{}")
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_guard(d: dict):
    cut = (now().date() - timedelta(days=7)).strftime("%Y-%m-%d")   # eski yozuvlar tozalanadi
    meta_set("guard", json.dumps({k: v for k, v in sorted(d.items()) if v and k >= cut}))


async def guard_remind_tick(t):
    """Ertangi navbatchilarga GUARD_REMIND_TIME dan keyin xabar yuboradi (har biriga bir marta)."""
    if t.time() < GUARD_REMIND_TIME:
        return
    tomorrow = t.date() + timedelta(days=1)
    key, pretty = tomorrow.strftime("%Y-%m-%d"), f"{tomorrow:%d.%m.%Y}"
    todo = [(name, e["u"]) for name, e in (load_guard().get(key) or {}).items() if not e.get("s")]
    for name, uid_ in todo:
        ok = True
        try:
            await bot.send_message(uid_, GUARD_TEXT.format(office=esc(name), date=pretty), parse_mode="HTML")
        except Exception:
            ok = False
            logging.warning("Navbatchi eslatmasi yuborilmadi: %s", uid_)
        g = load_guard()          # yuborish paytida admin o'zgartirgan bo'lishi mumkin — qayta o'qiymiz
        e = (g.get(key) or {}).get(name)
        if e and e["u"] == uid_:
            e["s"] = 1 if ok else 2
            save_guard(g)
        if not ok:
            u_ = get_user(uid_)
            await notify_admins_for(None, f"⚠️ Navbatchiga xabar yetmadi: {u_['name'] if u_ else uid_} — "
                                          f"{name}, {pretty}. Unga o'zingiz aytib qo'ying.")


def is_workday(d: date) -> bool:
    ds = d.strftime("%Y-%m-%d")
    return d.weekday() in WORK_DAYS and ds not in HOLIDAYS and ds not in EXTRA_HOLIDAYS


def _hm(s: str) -> time:
    h, mi = s.split(":")
    return time(int(h), int(mi))


def user_schedule(u):
    """(ish boshlanishi, ish tugashi) — ishchiga alohida belgilangan yoki umumiy vaqt."""
    ws, we = u["work_start"], u["work_end"]
    return (_hm(ws) if ws else WORK_START), (_hm(we) if we else WORK_END)


def schedule_text(u) -> str:
    s, e = user_schedule(u)
    return f"{s:%H:%M}–{e:%H:%M}"


def can_manage(scope, u) -> bool:
    """Admin shu ishchi ustidan amal bajara oladimi (bo'lim admini faqat o'z bo'limini)."""
    return scope == "ALL" or u["dept_id"] == scope


_TIME_RE = re.compile(r"^\s*(\d{1,2})[:.](\d{2})\s*(?:-|–|—|\s)\s*(\d{1,2})[:.](\d{2})\s*$")


def parse_schedule(text):
    mm = _TIME_RE.match(text or "")
    if not mm:
        return None
    h1, m1, h2, m2 = map(int, mm.groups())
    if not (h1 < 24 and h2 < 24 and m1 < 60 and m2 < 60):
        return None
    s, e = time(h1, m1), time(h2, m2)
    return (s, e) if s < e else None


def parse_amount(text):
    s = (text or "").strip().lower().replace("so'm", "").replace("som", "").replace("сум", "")
    s = re.sub(r"[\s,._'’]", "", s)
    mult = 1
    if s.endswith("k"):
        s, mult = s[:-1], 1000
    if not (s.isascii() and s.isdigit()):
        return None
    n = int(s) * mult
    return n if 0 < n <= MAX_MANUAL_FINE else None


def configured_offices():
    """[(indeks, filial)] — koordinatasi yozilgan filiallar."""
    return [(i, o) for i, o in enumerate(OFFICES) if o.get("lat") is not None and o.get("lon") is not None]


def office_keyboard():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=o["name"], callback_data=f"office:{i}")]
        for i, o in configured_offices()])


def allowed_offices(user):
    """Ishchi joylashuvi solishtiriladigan filial(lar)."""
    offs = [o for _, o in configured_offices()]
    if not STRICT_BRANCH:
        return offs
    mine = (user["office"] or "").strip().casefold()
    return [o for o in offs if o["name"].strip().casefold() == mine] or offs


def needs_office(user) -> bool:
    """Ishchi filialini tanlashi kerakmi (eski ishchilar yoki filial o'zgartirilgan bo'lsa)."""
    offs = configured_offices()
    if len(offs) < 2 or not STRICT_BRANCH:
        return False
    return user["office"] not in {o["name"] for _, o in offs}


def main_menu(uid=None):
    worker_rows = [[KeyboardButton(text="✅ Keldim"), KeyboardButton(text="🚪 Ketdim")],
                   [KeyboardButton(text="🍽 Abetga ketdim"), KeyboardButton(text="🍽 Abetdan keldim")],
                   [KeyboardButton(text="📅 Mening davomatim"), KeyboardButton(text="🙋 Ruxsat so'rash")]]
    if uid is not None and admin_scope(uid) is not None:
        rows = [[KeyboardButton(text="📊 Bugun"), KeyboardButton(text="⏰ Kech qolganlar")],
                [KeyboardButton(text="❌ Kelmaganlar"), KeyboardButton(text="💸 Jarimalar")],
                [KeyboardButton(text="👥 Ishchilar"), KeyboardButton(text="📑 Excel hisobot")],
                [KeyboardButton(text="➕ Jarima yozish"), KeyboardButton(text="📱 Open App")],
                [KeyboardButton(text="⚙️ Boshqa"), KeyboardButton(text="📢 E'lonlar")]]
        if get_user(uid):
            rows += worker_rows
        return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)
    return ReplyKeyboardMarkup(keyboard=worker_rows, resize_keyboard=True)


def location_menu():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="📍 Joylashuvni yuborish", request_location=True)],
                  [KeyboardButton(text="❌ Bekor qilish")]],
        resize_keyboard=True, one_time_keyboard=True,
    )


async def notify_admins_for(dept_id, text, reply_markup=None):
    ids = set(SUPER_ADMINS)
    for r in db.execute("SELECT user_id FROM admins"):
        ids.add(r["user_id"])
    for uid in ids:
        try:
            await bot.send_message(uid, text, reply_markup=reply_markup)
        except Exception:
            pass


def can_review(uid, dept_id) -> bool:
    """Admin shu bo'limdagi arizani ko'ra oladimi (bosh admin va 'hamma bo'lim' admini — hammasini)."""
    s = admin_scope(uid)
    return s == "ALL" or (s is not None and s == dept_id)


def application_text(r) -> str:
    return (f"🆕 Yangi ishchi arizasi\n\n👤 {r['name']}\n🏢 Bo'lim: {dept_name(r['dept_id'])}\n"
            f"📍 Filial: {r['office'] or '—'}\n📱 Raqami: {r['phone'] or '—'}\n"
            f"👨‍👩‍👦 Qarindoshi: {r['rel_phone'] or '—'}\n🆔 ID: {r['id']}")


def review_keyboard(uid):
    return InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Tasdiqlash", callback_data=f"appr:{uid}"),
        InlineKeyboardButton(text="❌ Rad etish", callback_data=f"rej:{uid}")]])


# ------------------------------ JARIMA VA HISOBOT ------------------------------
def money(n: int) -> str:
    return f"{int(n):,}".replace(",", " ") + " so'm"


def esc(x) -> str:
    return html.escape(str(x))


def meta_get(key):
    r = db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return r["value"] if r else None


def meta_set(key, value):
    db.execute("INSERT OR REPLACE INTO meta(key,value) VALUES(?,?)", (key, value))
    db.commit()


def audit(admin_id, action, target=None, details=""):
    """Muhim amallar jurnali (kim, nima, kimga). Bosh admin /jurnal bilan ko'radi."""
    try:
        a = db.execute("SELECT name FROM users WHERE id=?", (admin_id,)).fetchone()
        t = db.execute("SELECT name FROM users WHERE id=?", (target,)).fetchone() if target else None
        db.execute("INSERT INTO audit(ts,admin_id,admin_name,action,target,target_name,details) VALUES(?,?,?,?,?,?,?)",
                   (now().strftime("%Y-%m-%d %H:%M:%S"), admin_id, a["name"] if a else NAME_CACHE.get(admin_id, ""), action, target,
                    t["name"] if t else "", str(details)[:300]))
        db.commit()
    except Exception:
        logging.exception("Jurnalga yozib bo'lmadi")


def prune_audit():
    """Eski jurnal yozuvlarini o'chiradi (jadval cheksiz o'smasin)."""
    try:
        cutoff = (now() - timedelta(days=AUDIT_KEEP_DAYS)).strftime("%Y-%m-%d %H:%M:%S")
        db.execute("DELETE FROM audit WHERE ts < ?", (cutoff,))
        db.commit()
    except Exception:
        logging.exception("Jurnalni tozalab bo'lmadi")


def prune_old_data():
    """KEEP_MONTHS oydan eski davomat, jarima, avans va mukofot yozuvlarini o'chiradi.
    Masalan KEEP_MONTHS=3 bo'lsa, dekabrda sentabr 1-sanasidan oldingi ma'lumotlar o'chadi.
    Oylik maosh sozlamalari (salaries) va ishchilar o'chmaydi. Faqat zaxira nusxadan keyin ishga tushadi."""
    if not KEEP_MONTHS or KEEP_MONTHS < 0:
        return
    try:
        first = now().date().replace(day=1)
        y, m = first.year, first.month - KEEP_MONTHS
        while m <= 0:
            m += 12
            y -= 1
        cutoff = f"{y:04d}-{m:02d}-01"
        n = 0
        for table in ("attendance", "fines", "manual_fines", "pay_ops", "leave_requests"):
            n += db.execute(f"DELETE FROM {table} WHERE date < ?", (cutoff,)).rowcount
        db.commit()
        if n:
            logging.info("🧹 %s dan eski %d ta yozuv o'chirildi", cutoff, n)
    except Exception:
        logging.exception("Eski ma'lumotlarni tozalab bo'lmadi")


def make_backup():
    """Bazaning bugungi zaxira nusxasini BACKUP_DIR ga saqlaydi, eskilarini tozalaydi."""
    os.makedirs(BACKUP_DIR, exist_ok=True)
    path = os.path.join(BACKUP_DIR, f"davomat_{now():%Y-%m-%d}.db")
    dst = sqlite3.connect(path)
    try:
        db.backup(dst)
    finally:
        dst.close()
    files = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("davomat_") and f.endswith(".db"))
    for f in files[:-BACKUP_KEEP]:
        try:
            os.remove(os.path.join(BACKUP_DIR, f))
        except OSError:
            pass
    return path


def get_late_fine() -> int:
    """Kechikishning BIR DAQIQASI uchun jarima: Open App'da o'zgartirilgan bo'lsa shu, bo'lmasa LATE_FINE_PER_MIN."""
    v = meta_get("late_fine_min")
    return int(v) if v and v.isdigit() else LATE_FINE_PER_MIN


def get_lunch_fine() -> int:
    """Abetdan kechikkan HAR DAQIQA uchun jarima: Open App'da o'zgartirilgan bo'lsa shu, bo'lmasa LUNCH_FINE_PER_MIN."""
    v = meta_get("lunch_fine_min")
    return int(v) if v and v.isdigit() else LUNCH_FINE_PER_MIN


def get_lunch_min() -> int:
    """Abet vaqti (daqiqa): Open App > Sozlamalar > Abet vaqti da o'zgartirilgan bo'lsa shu, bo'lmasa LUNCH_MIN."""
    v = meta_get("lunch_min")
    return int(v) if v and v.isdigit() and int(v) > 0 else LUNCH_MIN


def get_bonus_min() -> int:
    """Oyiga bir ishchiga beriladigan bonus vaqt (daqiqa): Open App'da o'zgartirilgan bo'lsa shu, bo'lmasa BONUS_MIN."""
    v = meta_get("bonus_min")
    return int(v) if v and v.isdigit() else BONUS_MIN


def bonus_left(user_id, month: str) -> int:
    """Ishchining shu oy (YYYY-MM) uchun qolgan bonus vaqti (daqiqa)."""
    used = db.execute("SELECT COALESCE(SUM(COALESCE(bonus_used,0)+COALESCE(lunch_bonus_used,0)),0) s FROM attendance WHERE user_id=? AND date LIKE ?",
                      (user_id, month + "%")).fetchone()["s"]
    return max(0, get_bonus_min() - used)


def fmt_min(m: int) -> str:
    h, r = divmod(int(m), 60)
    return ((f"{h} soat " if h else "") + (f"{r} daq" if r or not h else "")).strip()


def get_absent_fine() -> int:
    v = meta_get("absent_fine")
    return int(v) if v and v.isdigit() else ABSENT_FINE


def add_fine(user_id, ds: str, kind: str, amount: int):
    db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,?,?)",
               (user_id, ds, kind, amount))
    db.commit()


def excuse_day(user_id, ds: str):
    """Shu kun uchun jarimani bekor qiladi: yozilgan kechikish/kelmaganlik jarimasi 0 bo'ladi
    va keyinchalik yozilib ketmasligi uchun 0 summali belgi qo'yiladi."""
    r_ = db.execute("SELECT COALESCE(SUM(COALESCE(bonus_used,0)+COALESCE(lunch_bonus_used,0)),0) s FROM attendance WHERE user_id=? AND date=?",
                    (user_id, ds)).fetchone()
    restored = int(r_["s"] or 0)                  # qaytarilayotgan bonus vaqt (daqiqa)
    db.execute("UPDATE fines SET amount=0 WHERE user_id=? AND date=?", (user_id, ds))
    db.execute("UPDATE attendance SET bonus_used=0, lunch_bonus_used=0 WHERE user_id=? AND date=?", (user_id, ds))   # bonus vaqt qaytariladi
    for kind in ("absent", "late", "lunch"):
        db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,?,0)", (user_id, ds, kind))
    db.commit()
    return restored


_ABS_STATE = {"key": None, "ts": 0.0}


def finalize_absences(force: bool = False):
    """O'tgan ish kunlarida umuman kelmaganlarga jarima yozadi.
    Qayta chaqirilsa ikki marta yozmaydi (bekor qilingan jarima ham qayta yozilmaydi).
    • Kelmaganlik jarimasi 0 bo'lsa hech narsa yozilmaydi (aks holda 0 summali qatorlar keyin «ruxsat» bo'lib qolardi).
    • Jarima yoqilgan kundan oldingi kunlarga orqaga qarab jarima yozilmaydi (absent_fine_since).
    • Tez-tez chaqirilganda 5 daqiqada bir marta ishlaydi (ishchilar, bayramlar yoki jarima o'zgarsa darhol)."""
    fine = get_absent_fine()
    if fine <= 0:
        return
    today = now().date()
    u_key = tuple(db.execute("SELECT COUNT(*), COALESCE(MAX(created), '') FROM users WHERE active=1").fetchone())
    key = (today.strftime("%Y-%m-%d"), fine, tuple(sorted(EXTRA_HOLIDAYS)), u_key)
    if not force and key == _ABS_STATE["key"] and _time.time() - _ABS_STATE["ts"] < 300:
        return
    since = meta_get("absent_fine_since") or ""
    for back in range(1, 32):
        d = today - timedelta(days=back)
        if not is_workday(d):
            continue
        ds = d.strftime("%Y-%m-%d")
        if since and ds < since:
            continue
        rows = db.execute("""SELECT u.id FROM users u
            WHERE u.active=1 AND u.created < ?
              AND NOT EXISTS (SELECT 1 FROM attendance a WHERE a.user_id=u.id AND a.date=?)""",
                          (ds, ds)).fetchall()
        for r in rows:
            db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,'absent',?)",
                       (r["id"], ds, fine))
    db.commit()
    _ABS_STATE["key"], _ABS_STATE["ts"] = key, _time.time()


def last_workday(before: date):
    d = before - timedelta(days=1)
    for _ in range(14):
        if is_workday(d):
            return d
        d -= timedelta(days=1)
    return None


def late_rows(scope, ds):
    return db.execute("""
        SELECT u.name, a.in_time, a.late_min, COALESCE(f.amount, 0) AS fine
        FROM attendance a JOIN users u ON u.id=a.user_id
        LEFT JOIN fines f ON f.user_id=a.user_id AND f.date=a.date AND f.kind='late'
        WHERE a.date=:t AND a.late_min>0 AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.late_min DESC""", {"t": ds, "d": scope_param(scope)}).fetchall()


def lunch_rows(scope, ds):
    """Abetdan kech qaytganlar (ishga kech kelgan-kelmaganidan qat'i nazar)."""
    return db.execute("""
        SELECT u.name, a.lunch_late, COALESCE(f.amount, 0) AS fine
        FROM attendance a JOIN users u ON u.id=a.user_id
        LEFT JOIN fines f ON f.user_id=a.user_id AND f.date=a.date AND f.kind='lunch'
        WHERE a.date=:t AND a.lunch_late>0 AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.lunch_late DESC""", {"t": ds, "d": scope_param(scope)}).fetchall()


def absent_fine_rows(scope, ds):
    return db.execute("""
        SELECT u.name, f.amount AS fine FROM fines f JOIN users u ON u.id=f.user_id
        WHERE f.date=:t AND f.kind='absent' AND f.amount>0 AND u.active=1
          AND (:d IS NULL OR u.dept_id=:d) ORDER BY u.name""",
                      {"t": ds, "d": scope_param(scope)}).fetchall()


def not_arrived_rows(scope, ds):
    return db.execute("""
        SELECT u.name FROM users u
        WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d)
          AND NOT EXISTS (SELECT 1 FROM attendance a WHERE a.user_id=u.id AND a.date=:t)
          AND u.id NOT IN (SELECT user_id FROM leave_requests WHERE date=:t AND status='approved')
        ORDER BY u.name""", {"t": ds, "d": scope_param(scope)}).fetchall()


def morning_text(scope) -> str:
    t = now()
    out = [f"📋 <b>Ertalabki hisobot — {t:%d.%m.%Y}</b>"]

    prev = last_workday(t.date())
    if prev:
        ds = prev.strftime("%Y-%m-%d")
        late, absent, lunch = late_rows(scope, ds), absent_fine_rows(scope, ds), lunch_rows(scope, ds)
        total = 0
        out.append(f"\n<b>Oxirgi ish kuni — {prev:%d.%m.%Y}</b>")
        if late:
            out.append("⏰ Kech qolganlar:")
            for r in late:
                total += r["fine"]
                f = money(r["fine"]) if r["fine"] else "jarima bekor qilingan"
                out.append(f"• {esc(r['name'])} — {r['in_time'][:5]} ({r['late_min']} daq) — {f}")
        else:
            out.append("⏰ Kech qolgan yo'q ✅")
        if lunch:
            out.append("🍽 Abetdan kech qolganlar:")
            for r in lunch:
                total += r["fine"]
                f = money(r["fine"]) if r["fine"] else "jarima bekor qilingan"
                out.append(f"• {esc(r['name'])} — {r['lunch_late']} daq — {f}")
        if absent:
            out.append("❌ Umuman kelmaganlar:")
            for r in absent:
                total += r["fine"]
                out.append(f"• {esc(r['name'])} — {money(r['fine'])}")
        else:
            out.append("❌ Kelmagan yo'q ✅")
        man = db.execute("""SELECT u.name, g.amount, g.reason FROM manual_fines g JOIN users u ON u.id=g.user_id
            WHERE g.date >= :a AND g.date < :b AND g.cancelled=0 AND u.active=1
              AND (:d IS NULL OR u.dept_id=:d) ORDER BY u.name""",
                         {"a": ds, "b": t.strftime("%Y-%m-%d"), "d": scope_param(scope)}).fetchall()
        if man:
            out.append("📝 Qo'lda yozilgan jarimalar:")
            for r in man:
                total += r["amount"]
                out.append(f"• {esc(r['name'])} — {money(r['amount'])} — {esc(r['reason'])}")
        out.append(f"💸 Jami jarima: <b>{money(total)}</b>")

    if is_workday(t.date()):
        ts = t.strftime("%Y-%m-%d")
        late, nobody, lunch_t = late_rows(scope, ts), not_arrived_rows(scope, ts), lunch_rows(scope, ts)
        out.append(f"\n<b>Bugun (hozirgacha)</b>")
        if late:
            out.append("⏰ Kech qolganlar:")
            for r in late:
                out.append(f"• {esc(r['name'])} — {r['in_time'][:5]} ({r['late_min']} daq) — {money(r['fine'])}")
        else:
            out.append("⏰ Hozircha kech qolgan yo'q ✅")
        if lunch_t:
            out.append("🍽 Abetdan kech qolganlar:")
            for r in lunch_t:
                out.append(f"• {esc(r['name'])} — {r['lunch_late']} daq — {money(r['fine'])}")
        if nobody:
            out.append(f"🕘 Hali kelmaganlar ({len(nobody)}): " + ", ".join(esc(r["name"]) for r in nobody))
    return "\n".join(out)


async def send_long(uid, text, parse_mode="HTML"):
    chunk = ""
    for line in text.split("\n"):
        if len(chunk) + len(line) + 1 > 3800:
            await bot.send_message(uid, chunk, parse_mode=parse_mode)
            chunk = ""
        chunk += line + "\n"
    if chunk.strip():
        await bot.send_message(uid, chunk, parse_mode=parse_mode)


def admin_recipients():
    rec = {}
    for r in db.execute("SELECT user_id FROM admins"):
        rec[r["user_id"]] = "ALL"
    for uid in SUPER_ADMINS:
        rec[uid] = "ALL"
    return rec


async def send_morning_report():
    finalize_absences()
    prev = last_workday(now().date())
    for uid, scope in admin_recipients().items():
        try:
            await send_long(uid, morning_text(scope))
            if prev:
                data = build_report(scope, prev.strftime("%Y-%m"), only_date=prev)
                await bot.send_document(
                    uid, BufferedInputFile(data, filename=f"davomat_{prev:%Y-%m-%d}.xlsx"),
                    caption=f"📊 {prev:%d.%m.%Y} kuni hisoboti (Excel)")
        except Exception:
            logging.exception("Ertalabki hisobotni yuborib bo'lmadi: %s", uid)


async def send_month_report(ym: str):
    """O'tgan oyning YAKUNIY Excel hisoboti hamma adminlarga (oy almashganda, bir marta)."""
    finalize_absences(force=True)          # oyning oxirgi kunidagi kelmaganlik jarimalari ham yozilsin
    bonus_txt = (f"\n\n🔄 Yangi oy boshlandi: hisoblar 0 dan boshlandi, bonus vaqt hammaga qaytadan berildi "
                 f"({fmt_min(get_bonus_min())}).") if get_bonus_min() > 0 else "\n\n🔄 Yangi oy boshlandi: hisoblar 0 dan boshlandi."
    for uid, scope in admin_recipients().items():
        try:
            data = build_report(scope, ym)
            await bot.send_document(uid, BufferedInputFile(data, filename=f"davomat_{ym}.xlsx"),
                                    caption=f"📊 {ym} oyining yakuniy hisoboti (Excel)" + bonus_txt)
        except Exception:
            logging.exception("Oylik hisobotni yuborib bo'lmadi: %s", uid)


# --------------------------------- HOLATLAR ---------------------------------
class Reg(StatesGroup):
    name = State()
    phone = State()         # ishchining o'z telefon raqami
    rel_phone = State()     # qarindoshining telefon raqami
    dept = State()
    face = State()          # yangi ishchi yuzini ro'yxatga oladi
    update_face = State()   # eski ishchi (yuzi yo'q) yuzini ro'yxatga oladi
    office = State()        # yangi ishchi filialini tanlaydi
    update_office = State() # eski ishchi (filiali yo'q) filialini tanlaydi


class Mark(StatesGroup):
    waiting_location = State()
    waiting_face = State()


class Leave(StatesGroup):
    reason = State()        # ishchi ruxsat sababini yozadi


# ------------------------------- YUZNI ANIQLASH -------------------------------
FACE_HELP = ("🎥 <b>Yuzingizni tasdiqlash uchun dumaloq video yuboring</b>\n\n"
             "1️⃣ Xabar yozish maydonining o'ng tomonidagi <b>mikrofon belgisini bir marta bosing</b> — "
             "u 🎥 kamera belgisiga almashadi\n"
             "2️⃣ Kamera belgisini <b>bosib turing</b> va to'g'ri kameraga qarab 2–3 soniya turing "
             "(boshingizni burish shart emas)\n"
             "3️⃣ Barmog'ingizni qo'yib yuboring — video o'zi yuboriladi\n\n"
             "💡 Yorug' joyda bo'ling, kadrda faqat siz bo'ling, ko'zoynak yoki niqob yuzingizni to'smasin.")


def face_menu():
    return ReplyKeyboardMarkup(keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
                               resize_keyboard=True)


def _video_frames(data: bytes, step: int = 4, limit: int = 30):
    """Dumaloq videodan har `step`-kadrni oladi (RGB, ko'pi bilan `limit` ta)."""
    import cv2
    with tempfile.NamedTemporaryFile(suffix=".mp4", delete=False) as f:
        f.write(data)
        path = f.name
    frames = []
    try:
        cap = cv2.VideoCapture(path)
        i = 0
        while len(frames) < limit:
            ok, frame = cap.read()
            if not ok:
                break
            if i % step == 0:
                frames.append(cv2.cvtColor(frame, cv2.COLOR_BGR2RGB))
            i += 1
        cap.release()
    finally:
        os.remove(path)
    return frames


def _yaw_ratio(lm):
    """Burun uchining jag' chetlari orasidagi o'rni: ~0.5 = to'g'ri qaragan, <0.5 / >0.5 = burilgan."""
    chin, nose = lm.get("chin"), lm.get("nose_tip")
    if not chin or not nose or len(chin) < 17:
        return None
    left, right = chin[0][0], chin[16][0]
    width = right - left
    if width < 20:
        return None
    nx = nose[len(nose) // 2][0]
    return (nx - left) / width


def _analyze_video(data: bytes):
    """Videodan eng "to'g'ri qaragan" kadrni tanlab yuz kodini oladi."""
    import cv2
    import face_recognition

    frames = _video_frames(data)
    if not frames:
        return None, "Videoni o'qib bo'lmadi."
    good, multi = [], 0
    for fr in frames:
        h, w = fr.shape[:2]
        k = 320 / max(h, w)
        small = cv2.resize(fr, (int(w * k), int(h * k))) if k < 1 else fr
        locs = face_recognition.face_locations(small)
        if len(locs) > 1:
            multi += 1
            continue
        if len(locs) != 1:
            continue
        lms = face_recognition.face_landmarks(small, locs)
        ratio = _yaw_ratio(lms[0]) if lms else None
        if ratio is not None:
            good.append((ratio, fr))

    if not good:
        if multi:
            return None, "Kadrda bir nechta yuz bor. Faqat o'zingiz bo'lishingiz kerak."
        return None, "Yuz topilmadi. Yorug'roq joyda, kameraga to'g'ri qarab qayta yuboring."
    if multi > len(frames) // 3:
        return None, "Kadrda bir nechta yuz bor. Faqat o'zingiz bo'lishingiz kerak."

    best = min(good, key=lambda g: abs(g[0] - 0.5))[1]
    locs = face_recognition.face_locations(best)
    if len(locs) != 1:
        return None, "Yuz aniq topilmadi. Qayta yuboring."
    return face_recognition.face_encodings(best, locs)[0], None


def _encode_face(data: bytes, is_video: bool):
    """(encoding, xato_matni) qaytaradi."""
    import face_recognition
    if is_video:
        return _analyze_video(data)
    img = face_recognition.load_image_file(io.BytesIO(data))
    locs = face_recognition.face_locations(img)
    if not locs:
        return None, "Yuz topilmadi. Yorug'roq joyda, kameraga to'g'ri qarab qayta yuboring."
    if len(locs) > 1:
        return None, "Kadrda bir nechta yuz bor. Faqat o'zingiz bo'lishingiz kerak."
    return face_recognition.face_encodings(img, locs)[0], None


FACE_KEY_FILE = os.path.join(os.environ.get("DATA_DIR") or os.path.dirname(os.path.abspath(__file__)), "face.key")
_FERNET = [None]


def _fernet():
    """Yuz kodlarini shifrlash uchun Fernet (cryptography). Kalit: FACE_KEY muhit o'zgaruvchisi yoki face.key fayli."""
    if _FERNET[0] is None:
        try:
            from cryptography.fernet import Fernet
        except ImportError:
            logging.warning("⚠️ 'cryptography' o'rnatilmagan — yuz kodlari SHIFRLANMAYDI. "
                            "O'rnating: pip install cryptography")
            _FERNET[0] = False
            return None
        key = (os.environ.get("FACE_KEY") or "").strip().encode()
        if not key:
            try:
                with open(FACE_KEY_FILE, "rb") as f:
                    key = f.read().strip()
            except OSError:
                key = Fernet.generate_key()
                with open(FACE_KEY_FILE, "wb") as f:
                    f.write(key)
                try:
                    os.chmod(FACE_KEY_FILE, 0o600)
                except OSError:
                    pass
                logging.warning("🔑 Yangi kalit yaratildi: %s — uni XAVFSIZ joyga nusxalab qo'ying. "
                                "Yo'qolsa, yuz ma'lumotlarini tiklab bo'lmaydi!", FACE_KEY_FILE)
        _FERNET[0] = Fernet(key)
    return _FERNET[0] or None


def pack_face(raw):
    """Yuz kodini bazaga yozishdan oldin shifrlaydi (shifrlash imkoni bo'lmasa — o'zini qaytaradi)."""
    if raw is None:
        return None
    f = _fernet()
    return f.encrypt(raw) if f else raw


def unpack_face(blob):
    """Bazadagi yuz kodini ochadi. Eski (shifrlanmagan, 1024 bayt) ma'lumot ham o'qiladi. Xato bo'lsa None."""
    if not blob:
        return None
    if len(blob) == 128 * 8:
        return bytes(blob)
    f = _fernet()
    if not f:
        return None
    try:
        return f.decrypt(bytes(blob))
    except Exception:
        logging.error("Yuz kodini ochib bo'lmadi (kalit noto'g'ri bo'lishi mumkin).")
        return None


def migrate_faces():
    """Eski shifrlanmagan yuz kodlarini bir marta shifrlab qo'yadi."""
    if not _fernet():
        return
    rows = db.execute("SELECT id, face FROM users WHERE face IS NOT NULL").fetchall()
    n = 0
    for r in rows:
        if len(r["face"]) == 128 * 8:
            db.execute("UPDATE users SET face=? WHERE id=?", (pack_face(bytes(r["face"])), r["id"]))
            n += 1
    if n:
        db.commit()
        logging.info("🔒 %d ta yuz kodi shifrlandi.", n)


def face_required(action) -> bool:
    """Shu amalda yuz tekshiruvi kerakmi."""
    if not FACE_CHECK:
        return False
    if action == "in":
        return True
    if action == "out":
        return FACE_ON_OUT
    return FACE_ON_LUNCH


def find_duplicate_face(enc, exclude_id):
    """Shu yuz boshqa ishchi nomi bilan ro'yxatdan o'tganmi? Topilsa o'sha qatorni qaytaradi."""
    import face_recognition
    import numpy as np
    rows, known = [], []
    for r in db.execute("SELECT id, name, face FROM users WHERE face IS NOT NULL AND id<>?",
                        (exclude_id,)).fetchall():
        raw = unpack_face(r["face"])
        if raw and len(raw) == 128 * 8:
            rows.append(r)
            known.append(np.frombuffer(raw, dtype=np.float64))
    if not rows:
        return None
    dists = face_recognition.face_distance(known, enc)
    i = int(np.argmin(dists))
    return rows[i] if float(dists[i]) <= FACE_DUP_TOLERANCE else None


async def reject_if_duplicate_face(m: Message, state: FSMContext, enc) -> bool:
    dup = await asyncio.to_thread(find_duplicate_face, enc, m.from_user.id)
    if not dup:
        return False
    await state.clear()
    await m.answer("❌ Bu yuz boshqa ishchi nomi bilan allaqachon ro'yxatdan o'tgan. Admin bilan bog'laning.",
                   reply_markup=main_menu(m.from_user.id) if get_user(m.from_user.id) else ReplyKeyboardRemove())
    await notify_admins_for(None, f"🚨 Takroriy yuz: {m.from_user.full_name} ({m.from_user.id}) yuzi "
                                  f"{dup['name']} ({dup['id']}) bilan mos keldi.")
    return True


async def extract_face(m: Message):
    """Xabardan (rasm yoki dumaloq video) yuz kodini oladi -> (enc, xato)."""
    if getattr(m, "forward_origin", None) or getattr(m, "forward_date", None):
        return None, "Forward qilingan xabar qabul qilinmaydi."
    if m.video_note:
        file_id, is_video = m.video_note.file_id, True
    elif m.photo and not LIVE_VIDEO_ONLY:
        file_id, is_video = m.photo[-1].file_id, False
    elif LIVE_VIDEO_ONLY:
        return None, ("Oddiy rasm yoki video qabul qilinmaydi. Mikrofon belgisini bir marta bosib 🎥 rejimiga o'ting "
                      "va dumaloq video yozing.")
    else:
        return None, "Selfi rasm yoki dumaloq video yuboring."
    buf = io.BytesIO()
    await bot.download(file_id, destination=buf)
    try:
        return await asyncio.to_thread(_encode_face, buf.getvalue(), is_video)
    except Exception:
        logging.exception("Yuzni qayta ishlashda xato")
        return None, "Yuzni qayta ishlashda xatolik. Qayta urinib ko'ring."


# ------------------------------ RO'YXATDAN O'TISH ------------------------------
def admin_commands_text(uid) -> str:
    text = ("⚙️ <b>Qo'shimcha buyruqlar</b> (kerak bo'lsagina):\n\n"
            "/bugun — bugungi davomat\n"
            "/kelmaganlar — bugun kelmaganlar\n"
            "/kechqolganlar — bugun kech qolganlar\n"
            "/kunlik — ertalabki hisobotni hozir olish\n"
            "/hisobot — shu oylik Excel (yoki /hisobot 2026-10)\n"
            "/jarimalar — shu oylik jarimalar (yoki /jarimalar 2026-10)\n"
            "/ishchilar — ishchilar ro'yxati\n"
            "/kutayotganlar — tasdiqlanmagan arizalar\n"
            "/jarima — ishchiga sabab bilan jarima yozish (yoki /jarima ID SUMMA sabab)\n"
            "/qolda_jarimalar — qo'lda yozilgan jarimalar (raqamlari bilan)\n"
            "/jarima_bekor RAQAM — qo'lda yozilgan jarimani bekor qilish\n"
            "/ish_vaqti — ishchiga alohida ish vaqti (yoki /ish_vaqti ID 10:00-19:00)\n"
            "/bekor — joriy amalni bekor qilish\n"
            "/royxat — o'zingiz ham ishchi sifatida ro'yxatdan o'tish")
    if admin_scope(uid) is not None:
        text += ("\n\n<b>Boshqaruv:</b>\n"
                 "/bolimlar — bo'limlar ro'yxati\n"
                 "/bolim_qosh Nom — yangi bo'lim qo'shish\n"
                 "/bolim_ochir ID — bo'limni o'chirish\n"
                 "/ishchi_bolim ISHCHI_ID BOLIM_ID — ishchini bo'limga o'tkazish\n"
                 "/adminlar — adminlar ro'yxati\n"
                 "/admin_qosh ID — yangi admin qo'shish (hamma huquqlar bilan)\n"
                 "/admin_ochir ID — adminni olib tashlash\n"
                 "/filiallar — filiallar ro'yxati\n"
                 "/ishchi_filial ISHCHI_ID FILIAL_NO — ishchi filialini o'zgartirish\n"
                 "/jarima_ochir ID 21.10.2026 — o'sha kundagi jarimani bekor qilish\n"
                 "/yuz_reset ID — ishchi yuzini qayta ro'yxatga oldirish\n"
                 "/jurnal — oxirgi amallar jurnali (faqat bosh admin)\n"
                 "/zaxira — baza nusxasini hozir olish (faqat bosh admin)\n"
                 "/ishchi_ochir ID — ishchini o'chirish\n\n"
                 "ℹ️ Telegram ID ni ishchi o'zi @userinfobot orqali bilib oladi; "
                 "ro'yxatdan o'tgan ishchilarning ID si /ishchilar da chiqadi.")
    return text


@dp.message(CommandStart())
async def start(m: Message, state: FSMContext):
    await state.clear()
    if admin_scope(m.from_user.id) is not None:
        await m.answer("👮 Admin paneli. Kerakli tugmani bosing 👇", reply_markup=main_menu(m.from_user.id))
        if app_inline_button():
            await m.answer("📱 Jarima va kechikishlarni filiallar bo'yicha ko'rish:", reply_markup=app_inline_button())
            await set_app_button(m.from_user.id)
        elif AUTO_TUNNEL and not MANUAL_URL:
            await m.answer("⏳ Open App tugmasi tayyorlanmoqda (bot yangi ishga tushgan). "
                           "Bir-ikki daqiqada tugma shu yerga o'zi keladi, qayta /start bosish shart emas.")
        return
    if get_user(m.from_user.id):
        await m.answer("Xush kelibsiz! Tugmalardan foydalaning 👇", reply_markup=main_menu(m.from_user.id))
        return
    if get_pending(m.from_user.id):
        await m.answer("⏳ Arizangiz admin tasdiqlashini kutmoqda. Tasdiqlangach sizga xabar keladi.")
        return
    await m.answer("Assalomu alaykum! Ro'yxatdan o'tish uchun <b>ism va familiyangizni</b> yozing:",
                   parse_mode="HTML", reply_markup=ReplyKeyboardRemove())
    await state.set_state(Reg.name)


@dp.message(F.document, F.caption.startswith("/tiklash"))
async def restore_db_cmd(m: Message):
    """Bosh admin davomat.db faylini «/tiklash» izohi bilan yuboradi — bot bazani almashtirib, o'zi qayta yonadi."""
    if m.from_user.id not in SUPER_ADMINS:
        return
    d = m.document
    if d.file_size and d.file_size > 19 * 1024 * 1024:
        await m.answer("❌ Fayl 20 MB dan katta — Telegram orqali yuklab bo'lmaydi.")
        return
    buf = io.BytesIO()
    await bot.download(d, destination=buf)
    data = buf.getvalue()
    if not data.startswith(b"SQLite format 3\x00"):
        await m.answer("❌ Bu SQLite bazasi emas. davomat.db faylini yuboring.")
        return
    chk = RESTORE_FILE + ".check"
    try:
        with open(chk, "wb") as f:
            f.write(data)
        t = sqlite3.connect(chk)
        names = {r[0] for r in t.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        n_users = t.execute("SELECT COUNT(*) FROM users").fetchone()[0] if "users" in names else -1
        t.close()
        if not {"users", "attendance"} <= names:
            await m.answer("❌ Bu davomat bazasiga o'xshamaydi (users/attendance jadvallari yo'q).")
            return
        if os.environ.get("RENDER"):   # Render: qayta yoqilsa fayllar o'chadi, shuning uchun bazani jonli almashtiramiz
            src = sqlite3.connect(chk)
            try:
                src.backup(db)
            finally:
                src.close()
            db.commit()
            live = True
        else:
            os.replace(chk, RESTORE_FILE)
            live = False
    except Exception as e:
        await m.answer(f"❌ Bazani tekshirib bo'lmadi: {e}")
        return
    finally:
        if os.path.exists(chk):
            os.remove(chk)
    if live:
        await m.answer(f"✅ Baza tiklandi ({n_users} ta ishchi). Bot qayta yonmadi, ishlashda davom etadi.")
        return
    await m.answer(f"✅ Baza qabul qilindi ({n_users} ta ishchi). Bot 5–10 soniyada qayta yonadi va yangi bazadan ishlaydi.")
    await asyncio.sleep(1)
    os._exit(3)   # kuzatuvchi (supervisor) botni qayta yoqadi


@dp.message(Command("royxat"))
async def self_register(m: Message, state: FSMContext):
    """Admin ham (yoki istalgan kishi) o'zi ishchi sifatida ro'yxatdan o'tishi uchun."""
    if get_user(m.from_user.id):
        await m.answer("Siz allaqachon ro'yxatdan o'tgansiz.", reply_markup=main_menu(m.from_user.id))
        return
    if get_pending(m.from_user.id):
        await m.answer("⏳ Arizangiz admin tasdiqlashini kutmoqda.")
        return
    await state.clear()
    await m.answer("Ro'yxatdan o'tish uchun <b>ism va familiyangizni</b> yozing:",
                   parse_mode="HTML", reply_markup=ReplyKeyboardRemove())
    await state.set_state(Reg.name)


@dp.message(Reg.name)
async def reg_name(m: Message, state: FSMContext):
    name = re.sub(r"\s+", " ", re.sub(r"[\x00-\x1f\x7f]", " ", m.text or "")).strip().lstrip("=+-@").strip()
    if len(name) < 3 or len(name) > 80:
        await m.answer("Iltimos, to'liq ism-familiyangizni yozing (3–80 belgi).")
        return
    await state.update_data(name=name)
    await m.answer("📱 <b>O'zingizning telefon raqamingizni</b> yuboring.\n"
                   "Pastdagi tugmani bosing yoki raqamni yozing (masalan: +998901234567).",
                   parse_mode="HTML",
                   reply_markup=ReplyKeyboardMarkup(
                       keyboard=[[KeyboardButton(text="📱 Raqamimni yuborish", request_contact=True)]],
                       resize_keyboard=True, one_time_keyboard=True))
    await state.set_state(Reg.phone)


def norm_phone(raw: str):
    """Raqamni +998XXXXXXXXX ko'rinishiga keltiradi; noto'g'ri bo'lsa None."""
    d = re.sub(r"\D", "", raw or "")
    if len(d) == 9:
        d = "998" + d
    if len(d) == 12 and d.startswith("998"):
        return "+" + d
    if 10 <= len(d) <= 15 and (raw or "").strip().startswith("+"):
        return "+" + d      # chet el raqami
    return None


@dp.message(Reg.phone)
async def reg_phone(m: Message, state: FSMContext):
    raw = m.contact.phone_number if m.contact else (m.text or "")
    if m.contact and m.contact.user_id and m.contact.user_id != m.from_user.id:
        await m.answer("Iltimos, o'zingizning raqamingizni yuboring.")
        return
    ph = norm_phone("+" + raw.lstrip("+") if m.contact else raw)
    if not ph:
        await m.answer("❌ Raqam noto'g'ri. Masalan: +998901234567 yoki 901234567")
        return
    await state.update_data(phone=ph)
    await m.answer("👨‍👩‍👦 Endi <b>qarindoshingizning telefon raqamini</b> yozing "
                   "(ota-ona, aka-uka, turmush o'rtog'i va h.k.).\nMasalan: +998901234567",
                   parse_mode="HTML", reply_markup=ReplyKeyboardRemove())
    await state.set_state(Reg.rel_phone)


@dp.message(Reg.rel_phone)
async def reg_rel_phone(m: Message, state: FSMContext):
    ph = norm_phone(m.text or "")
    if not ph:
        await m.answer("❌ Raqam noto'g'ri. Masalan: +998901234567 yoki 901234567")
        return
    data = await state.get_data()
    if ph == data.get("phone"):
        await m.answer("Bu sizning o'zingizning raqamingiz. Iltimos, <b>qarindoshingizning</b> raqamini yozing.",
                       parse_mode="HTML")
        return
    await state.update_data(rel_phone=ph)
    await ask_dept(m, state)


async def ask_dept(m: Message, state: FSMContext):
    depts = db.execute("SELECT * FROM departments ORDER BY name").fetchall()
    if not depts:
        await finish_reg(m, state, None)
        return
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=d["name"], callback_data=f"dept:{d['id']}")] for d in depts])
    await m.answer("Qaysi bo'limda ishlaysiz?", reply_markup=kb)
    await state.set_state(Reg.dept)


@dp.callback_query(Reg.dept, F.data.startswith("dept:"))
async def reg_dept(c: CallbackQuery, state: FSMContext):
    await finish_reg(c.message, state, int(c.data.split(":")[1]), user=c.from_user)
    await c.answer()


async def finish_reg(m: Message, state: FSMContext, dept_id, user=None):
    user = user or m.from_user
    await state.update_data(dept_id=dept_id)
    offs = configured_offices()
    if len(offs) > 1:
        await bot.send_message(user.id, "🏢 Qaysi filialda ishlaysiz?", reply_markup=office_keyboard())
        await state.set_state(Reg.office)
        return
    await state.update_data(office=offs[0][1]["name"] if offs else None)
    await proceed_after_office(user, state)


async def proceed_after_office(user, state: FSMContext):
    data = await state.get_data()
    if FACE_CHECK:
        await bot.send_message(
            user.id, FACE_HELP + "\n\n🔒 Videongiz saqlanmaydi, faqat davomat uchun raqamli yuz kodi olinadi.",
            parse_mode="HTML", reply_markup=ReplyKeyboardRemove())
        await state.set_state(Reg.face)
        return
    await complete_reg(user, state, data.get("dept_id"), None)


@dp.callback_query(Reg.office, F.data.startswith("office:"))
async def reg_office(c: CallbackQuery, state: FSMContext):
    offs = dict(configured_offices())
    idx = int(c.data.split(":")[1])
    if idx not in offs:
        await c.answer("Noto'g'ri tanlov", show_alert=True)
        return
    await state.update_data(office=offs[idx]["name"])
    await c.answer()
    await proceed_after_office(c.from_user, state)


@dp.callback_query(Reg.update_office, F.data.startswith("office:"))
async def update_office(c: CallbackQuery, state: FSMContext):
    offs = dict(configured_offices())
    idx = int(c.data.split(":")[1])
    if idx not in offs:
        await c.answer("Noto'g'ri tanlov", show_alert=True)
        return
    db.execute("UPDATE users SET office=? WHERE id=?", (offs[idx]["name"], c.from_user.id))
    db.commit()
    await state.clear()
    await c.answer()
    await bot.send_message(c.from_user.id, f"✅ Filialingiz: {offs[idx]['name']}.\n"
                                           "Endi «✅ Keldim» yoki «🚪 Ketdim» ni bosing.",
                           reply_markup=main_menu(c.from_user.id))


@dp.message(Reg.face)
async def reg_face(m: Message, state: FSMContext):
    enc, err = await extract_face(m)
    if err:
        await m.answer("❌ " + err)
        return
    if await reject_if_duplicate_face(m, state, enc):
        return
    data = await state.get_data()
    await complete_reg(m.from_user, state, data["dept_id"], enc)


async def complete_reg(user, state: FSMContext, dept_id, enc):
    data = await state.get_data()
    office = data.get("office")
    auto = (not APPROVAL_REQUIRED) or admin_scope(user.id) is not None
    db.execute("INSERT OR REPLACE INTO users(id, name, dept_id, active, face, created, office, pending, phone, rel_phone) "
               "VALUES(?,?,?,?,?,?,?,?,?,?)",
               (user.id, data["name"], dept_id, 1 if auto else 0,
                pack_face(enc.tobytes()) if enc is not None else None,
                now().strftime("%Y-%m-%d"), office, 0 if auto else 1,
                data.get("phone"), data.get("rel_phone")))
    db.commit()
    await state.clear()
    if auto:
        await bot.send_message(user.id, f"✅ Ro'yxatdan o'tdingiz, {data['name']}!\n"
                                        f"Bo'lim: {dept_name(dept_id)}\n"
                                        f"Filial: {office or '—'}", reply_markup=main_menu(user.id))
        await notify_admins_for(dept_id, f"🆕 Yangi ishchi: {data['name']} ({dept_name(dept_id)}, {office or '—'})\n"
                                            f"📱 {data.get('phone') or '—'}\n👨‍👩‍👦 Qarindoshi: {data.get('rel_phone') or '—'}")
        return
    await bot.send_message(user.id, f"✅ Arizangiz yuborildi, {data['name']}!\n"
                                    "⏳ Admin tasdiqlagach sizga xabar beramiz. Shundan keyin davomatni belgilay olasiz.",
                           reply_markup=ReplyKeyboardRemove())
    await notify_admins_for(dept_id, application_text(get_pending(user.id)),
                            reply_markup=review_keyboard(user.id))


@dp.message(StateFilter(Mark.waiting_location, Mark.waiting_face, Reg.update_face, Leave.reason),
            F.text == "❌ Bekor qilish")
async def cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=main_menu(m.from_user.id))


@dp.message(Reg.update_face)
async def update_face(m: Message, state: FSMContext):
    enc, err = await extract_face(m)
    if err:
        await m.answer("❌ " + err)
        return
    if await reject_if_duplicate_face(m, state, enc):
        return
    db.execute("UPDATE users SET face=? WHERE id=?", (pack_face(enc.tobytes()), m.from_user.id))
    db.commit()
    await state.clear()
    await m.answer("✅ Yuzingiz ro'yxatga olindi. Endi «✅ Keldim» ni bosing.", reply_markup=main_menu(m.from_user.id))


# ------------------------------ KELDIM / KETDIM ------------------------------
def lunch_error(rec, action):
    """Abet tugmasini hozir bosib bo'lmasa, sababini qaytaradi."""
    if not rec:
        return "Avval «✅ Keldim» ni bosing."
    if rec["out_time"]:
        return "Siz bugun ishdan ketgansiz."
    if action == "lunch_out" and rec["lunch_out"]:
        return f"Siz bugun {rec['lunch_out'][:5]} da abetga chiqqansiz."
    if action == "lunch_in" and not rec["lunch_out"]:
        return "Avval «🍽 Abetga ketdim» ni bosing."
    if action == "lunch_in" and rec["lunch_in"]:
        return f"Siz bugun {rec['lunch_in'][:5]} da abetdan qaytgansiz."
    return None


def lunch_text(r) -> str:
    if not r["lunch_out"]:
        return ""
    txt = f"{r['lunch_out'][:5]} → {r['lunch_in'][:5] if r['lunch_in'] else '—'}"
    try:
        if r["lunch_late"]:
            txt += f" (+{r['lunch_late']} daq kech)"
    except (IndexError, KeyError):
        pass
    return txt


def lunch_over_min(att_date: str, lunch_out: str, end_dt: datetime) -> int:
    """Abet vaqti (LUNCH_MIN) dan necha daqiqa oshib ketganini qaytaradi (0 = vaqtida)."""
    try:
        out_dt = datetime.strptime(f"{att_date} {lunch_out}", "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ)
    except ValueError:
        return 0
    if out_dt.hour < LATE_OUT_UNTIL_HOUR and end_dt.date() > out_dt.date():
        out_dt += timedelta(days=1)        # abet yarim tundan keyin boshlangan (tungi smena)
    spent = int((end_dt - out_dt).total_seconds() // 60)
    return max(0, spent - get_lunch_min())


def apply_lunch_fine(user, att_date: str, over: int):
    """Abetdan kechikkan daqiqalar uchun jarimani ALOHIDA «lunch» turida yozadi (umumiy jarimaga qo'shiladi).
    Avval oylik BONUS VAQTdan yechiladi, qolgan daqiqalar uchun jarima yoziladi.
    Qayta chaqirilsa yig'ilib ketmaydi, oxirgi hisoblangan natija saqlanadi.
    Qaytaradi: (yozilgan summa, bonusdan yechilgan daqiqa). Kun jarimadan ozod qilingan bo'lsa (0, 0)."""
    uid = user["id"]
    excused = db.execute("SELECT 1 FROM fines WHERE user_id=? AND date=? AND kind IN ('late','lunch') AND amount=0",
                         (uid, att_date)).fetchone()
    covered = 0
    if not excused and get_bonus_min() > 0:
        used = db.execute("SELECT COALESCE(SUM(COALESCE(bonus_used,0)+COALESCE(lunch_bonus_used,0)),0) s FROM attendance "
                          "WHERE user_id=? AND date LIKE ?", (uid, att_date[:7] + "%")).fetchone()["s"]
        mine = db.execute("SELECT COALESCE(lunch_bonus_used,0) m FROM attendance WHERE user_id=? AND date=?",
                          (uid, att_date)).fetchone()
        used -= (mine["m"] if mine else 0)          # shu kunning oldingi hisobi qayta sanalmasin
        covered = min(over, max(0, get_bonus_min() - used))
    db.execute("UPDATE attendance SET lunch_late=?, lunch_bonus_used=? WHERE user_id=? AND date=?",
               (over, covered, uid, att_date))
    amount = 0 if excused else (over - covered) * get_lunch_fine()
    if excused or amount > 0:
        cur = db.execute("UPDATE fines SET amount=? WHERE user_id=? AND date=? AND kind='lunch'", (amount, uid, att_date))
        if cur.rowcount == 0:
            db.execute("INSERT INTO fines(user_id,date,kind,amount) VALUES(?,?,'lunch',?)", (uid, att_date, amount))
    else:
        # bonus butunlay yopdi: 0 summali qator QOLDIRILMAYDI (u «jarimadan ozod» belgisi bilan adashib ketadi)
        db.execute("DELETE FROM fines WHERE user_id=? AND date=? AND kind='lunch'", (uid, att_date))
    db.commit()
    return amount, covered


def lunch_result_text(user, att_date: str, over: int, fine: int, covered: int) -> str:
    """Abetdan kech qolish natijasi: bonus va jarima qatorlari (oddiy matn)."""
    s = ""
    if covered:
        s += f"\n🎁 Bonus vaqtdan {covered} daqiqa yechildi (qoldi: {fmt_min(bonus_left(user['id'], att_date[:7]))})."
    if fine:
        s += f"\nJarima: {money(fine)} ({over - covered} × {money(get_lunch_fine())})"
    elif covered >= over or get_lunch_fine() == 0:
        s += "\nJarima yo'q."
    else:
        s += "\nJarima yo'q (shu kun jarimadan ozod qilingan)."
    return s


def split_lunch_fines():
    """Eski ma'lumot: abet jarimasi «kech qolish» jarimasiga qo'shib yozilgan edi — bir martalik ajratib chiqadi."""
    if meta_get("lunch_split_done") == "1":
        return
    try:
        make_backup()       # o'zgartirishdan oldin to'liq zaxira nusxa
    except Exception:
        logging.exception("Migratsiyadan oldingi zaxira olinmadi")
    n = 0
    for a in db.execute("SELECT user_id, date, lunch_late FROM attendance WHERE lunch_late>0").fetchall():
        f = db.execute("SELECT amount FROM fines WHERE user_id=? AND date=? AND kind='late'",
                       (a["user_id"], a["date"])).fetchone()
        if f is None or f["amount"] <= 0:
            continue
        part = min(f["amount"], a["lunch_late"] * LUNCH_FINE_PER_MIN)
        if part <= 0:
            continue
        rest = f["amount"] - part
        if rest > 0:
            db.execute("UPDATE fines SET amount=? WHERE user_id=? AND date=? AND kind='late'",
                       (rest, a["user_id"], a["date"]))
        else:        # 0 summali «late» qator «ozod qilingan» belgisi bo'lib qoladi — shuning uchun o'chiriladi
            db.execute("DELETE FROM fines WHERE user_id=? AND date=? AND kind='late'", (a["user_id"], a["date"]))
        db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,'lunch',?)",
                   (a["user_id"], a["date"], part))
        n += 1
    db.commit()
    meta_set("lunch_split_done", "1")
    if n:
        logging.info("🍽 %d ta kunning abet jarimasi alohida turga ajratildi.", n)


@dp.message(F.text.in_({"✅ Keldim", "🚪 Ketdim", "🍽 Abetga ketdim", "🍽 Abetdan keldim"}))
async def ask_location(m: Message, state: FSMContext):
    if not get_user(m.from_user.id):
        if get_pending(m.from_user.id):
            await m.answer("⏳ Arizangiz hali admin tomonidan tasdiqlanmagan.")
        else:
            await m.answer("Avval /start orqali ro'yxatdan o'ting.")
        return
    if needs_office(get_user(m.from_user.id)):
        await state.set_state(Reg.update_office)
        await m.answer("🏢 Avval qaysi filialda ishlashingizni tanlang:", reply_markup=office_keyboard())
        return
    if face_required({"✅ Keldim": "in", "🍽 Abetga ketdim": "lunch_out",
                      "🍽 Abetdan keldim": "lunch_in"}.get(m.text, "out")) and not get_user(m.from_user.id)["face"]:
        await state.set_state(Reg.update_face)
        await m.answer("Avval yuzingizni ro'yxatga olishimiz kerak.\n\n" + FACE_HELP,
                       parse_mode="HTML", reply_markup=face_menu())
        return
    action = {"✅ Keldim": "in", "🍽 Abetga ketdim": "lunch_out",
              "🍽 Abetdan keldim": "lunch_in"}.get(m.text, "out")
    user = get_user(m.from_user.id)
    t_now = now()
    today = t_now.strftime("%Y-%m-%d")
    att_date = today
    rec = db.execute("SELECT * FROM attendance WHERE user_id=? AND date=?",
                     (m.from_user.id, today)).fetchone()
    if action in ("out", "lunch_out", "lunch_in") and not rec and t_now.hour < LATE_OUT_UNTIL_HOUR:
        # ish yarim tundan o'tib ketgan: kechagi ochiq yozuvga «Ketdim» va abet yoziladi
        yday = (t_now - timedelta(days=1)).strftime("%Y-%m-%d")
        rec = db.execute("SELECT * FROM attendance WHERE user_id=? AND date=? AND out_time IS NULL",
                         (m.from_user.id, yday)).fetchone()
        if rec:
            att_date = yday
    if action == "in":
        if rec:
            await m.answer(f"Siz bugun allaqachon {rec['in_time'][:5]} da kelgansiz.")
            return
        opens = datetime.combine(t_now.date(), user_schedule(user)[0], tzinfo=TZ) - timedelta(minutes=EARLIEST_IN_MIN)
        if t_now < opens:
            await m.answer(f"⏳ Hali erta. «Keldim» soat {opens:%H:%M} dan ochiladi.")
            return
    if action == "out":
        if not rec:
            await m.answer("Avval «✅ Keldim» ni bosing.")
            return
        if rec["out_time"]:
            await m.answer(f"Siz bugun allaqachon {rec['out_time'][:5]} da ketgansiz.")
            return
        try:
            in_dt = datetime.strptime(f"{att_date} {rec['in_time']}", "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ)
            if (t_now - in_dt).total_seconds() < MIN_STAY_MIN * 60:
                await m.answer(f"⏳ «Keldim» dan beri {MIN_STAY_MIN} daqiqa o'tmagan. Keyinroq urinib ko'ring.")
                return
        except ValueError:
            pass
    if action in ("lunch_out", "lunch_in"):
        error = lunch_error(rec, action)
        if error:
            await m.answer(error)
            return
    await state.set_state(Mark.waiting_location)
    await state.update_data(action=action, att_date=att_date)
    await m.answer("📍 Joylashuvingizni yuboring (pastdagi tugmani bosing).\n"
                   "Faqat ofis hududida qabul qilinadi.", reply_markup=location_menu())


@dp.message(Mark.waiting_location, F.location)
async def got_location(m: Message, state: FSMContext):
    # Boshqadan forward qilingan lokatsiyani rad etamiz
    if getattr(m, "forward_origin", None) or getattr(m, "forward_date", None):
        await m.answer("❌ Forward qilingan joylashuv qabul qilinmaydi. "
                       "Tugma orqali o'zingizning joylashuvingizni yuboring.")
        return

    try:
        age = (now() - m.date).total_seconds()
    except Exception:
        age = 0
    if age > LOC_MAX_AGE_SEC:
        await m.answer("❌ Bu joylashuv eskirgan. «📍 Joylashuvni yuborish» tugmasi orqali hozirgi joylashuvingizni yuboring.")
        return

    acc = m.location.horizontal_accuracy
    noacc = 1 if acc is None else 0     # aniqlik kelmasa — xaritadan tanlangan bo'lishi mumkin: hisobotda belgilanadi
    if getattr(m, "venue", None):       # xaritadan tanlangan joy (venue) — tugma orqali kelmaydi
        await m.answer("❌ Xaritadan tanlangan joy qabul qilinmaydi.\n"
                       "Pastdagi «📍 Joylashuvni yuborish» tugmasi orqali hozirgi joylashuvingizni yuboring.")
        return
    if acc is None and not ALLOW_NO_ACCURACY:
        await m.answer("❌ Joylashuvingiz aniqligi (GPS) kelmadi, shuning uchun qabul qilinmadi.\n"
                       "Telefondagi Telegram ilovasida GPS yoqilgan holda «📍 Joylashuvni yuborish» tugmasini bosing. "
                       "Xaritadan qo'lda tanlangan nuqta qabul qilinmaydi.")
        return
    if STRICT_LOCATION:
        loc = m.location
        # Tugma orqali yuborilganda ham ba'zi qurilmalar (Telegram Desktop, ayrim Android/iOS)
        # horizontal_accuracy bermaydi, shuning uchun None bo'lsa rad etmaymiz.
        # Faqat jonli (live) joylashuv rad etiladi.
        if loc.live_period:
            await m.answer("❌ Jonli joylashuv qabul qilinmaydi.\n"
                           "Pastdagi «📍 Joylashuvni yuborish» tugmasi orqali hozirgi joylashuvingizni yuboring.")
            return
        if MAX_ACCURACY_M and loc.horizontal_accuracy is not None and loc.horizontal_accuracy > MAX_ACCURACY_M:
            await m.answer(f"❌ GPS aniqligi past ({int(loc.horizontal_accuracy)} m). "
                           f"Ochiqroq joyga (deraza yonida/ko'chada) chiqib, qayta yuboring.")
            return

    user = get_user(m.from_user.id)
    if not user:
        await state.clear()
        await m.answer("Siz ro'yxatdan o'chirilgansiz. Admin bilan bog'laning.", reply_markup=ReplyKeyboardRemove())
        return
    lat, lon = m.location.latitude, m.location.longitude
    mine = allowed_offices(user)
    # Barcha filiallargacha masofa (bir-biriga yaqin filiallar adashmasligi uchun)
    all_d = sorted(((o, haversine(lat, lon, o["lat"], o["lon"])) for _, o in configured_offices()),
                   key=lambda x: x[1])
    office, dist = min(((o, haversine(lat, lon, o["lat"], o["lon"])) for o in mine), key=lambda x: x[1])
    bonus = min(acc, GPS_ACCURACY_BONUS_M) if acc else 0   # GPS xatosi uchun yengillik
    in_range = dist - bonus <= MAX_DISTANCE_M
    # STRICT_BRANCH: ishchi o'z filialiga eng yaqin bo'lishi shart (zonalar qoplansa ham boshqa filialda belgilay olmaydi)
    nearest, nearest_d = all_d[0]
    wrong_branch = (STRICT_BRANCH and in_range and nearest is not office
                    and nearest_d <= MAX_DISTANCE_M and nearest_d + 0.5 < dist)
    if not in_range or wrong_branch:
        extra = ""
        if STRICT_BRANCH:
            near = [o for o, d in all_d if o is not office and d <= MAX_DISTANCE_M]
            if near:
                extra = (f"\nℹ️ Siz «{near[0]['name']}» hududidasiz, lekin «{office['name']}» ga biriktirilgansiz. "
                         f"Filialingiz noto'g'ri bo'lsa, adminga murojaat qiling.")
        head = ("❌ Siz boshqa filialdasiz." if wrong_branch
                else "❌ Siz do'kondan uzoqdasiz. Iltimos, do'konga boring va qayta urinib ko'ring.")
        await m.answer(f"{head}\n\n"
                       f"📍 {office['name']} — sizdan {int(dist)} m" + (f" (GPS xatosi ±{int(acc)} m)" if acc else "") + ".\n"
                       f"Belgilash uchun do'kondan {MAX_DISTANCE_M} m ichida bo'lishingiz kerak." + extra,
                       reply_markup=main_menu(m.from_user.id))
        await state.clear()
        return

    await state.update_data(dist=int(dist), office=office["name"], attempts=0, noacc=noacc, loc_ts=_time.time())
    # Soxta GPS belgisi: haqiqiy GPS har safar biroz farq qiladi, bir xil koordinata ikki marta kelmaydi
    prev = db.execute("SELECT lat, lon FROM loc_log WHERE user_id=? ORDER BY id DESC LIMIT 1",
                      (m.from_user.id,)).fetchone()
    db.execute("INSERT INTO loc_log(user_id, ts, lat, lon) VALUES(?,?,?,?)",
               (m.from_user.id, now().strftime("%Y-%m-%d %H:%M:%S"), lat, lon))
    db.execute("DELETE FROM loc_log WHERE user_id=? AND id NOT IN "
               "(SELECT id FROM loc_log WHERE user_id=? ORDER BY id DESC LIMIT 50)", (m.from_user.id, m.from_user.id))
    db.commit()
    if prev and abs(prev["lat"] - lat) < 1e-6 and abs(prev["lon"] - lon) < 1e-6:
        await notify_admins_for(user["dept_id"], f"🕵️ Shubhali joylashuv: {user['name']} — avvalgi belgilashdagi bilan "
                                                 f"aynan bir xil koordinata ({office['name']}). Haqiqiy GPS har doim "
                                                 f"biroz farq qiladi, soxta GPS ishlatilgan bo'lishi mumkin.")
    if noacc and NOTIFY_NO_ACCURACY:
        await notify_admins_for(user["dept_id"], f"⚠️ {user['name']}: GPS aniqligi kelmagan joylashuv qabul qilindi "
                                                 f"({office['name']}, {int(dist)} m). Xaritadan tanlangan bo'lishi mumkin.")
    if face_required((await state.get_data()).get("action")):
        await state.set_state(Mark.waiting_face)
        await m.answer("✅ Joylashuv tasdiqlandi.\n\n" + FACE_HELP, parse_mode="HTML",
                       reply_markup=face_menu())
        return
    await finalize_mark(m, state, int(dist))


@dp.message(Mark.waiting_face)
async def got_face(m: Message, state: FSMContext):
    import face_recognition
    import numpy as np

    data = await state.get_data()
    user = get_user(m.from_user.id)
    if not user:
        await state.clear()
        await m.answer("Siz ro'yxatdan o'chirilgansiz. Admin bilan bog'laning.", reply_markup=ReplyKeyboardRemove())
        return
    if _time.time() - float(data.get("loc_ts", 0) or 0) > LOC_FACE_MAX_SEC:
        await state.clear()
        await m.answer(f"⏱ Joylashuvingiz eskirdi ({LOC_FACE_MAX_SEC // 60} daqiqadan ko'p o'tdi). "
                       "Iltimos, amalni boshidan boshlang va joylashuvni qayta yuboring.",
                       reply_markup=main_menu(m.from_user.id))
        return
    known_raw = unpack_face(user["face"])
    if not known_raw or len(known_raw) != 128 * 8:
        await state.clear()
        await m.answer("Yuz ma'lumotingiz o'chirilgan. «✅ Keldim» ni bosib yuzingizni qayta ro'yxatga oling.",
                       reply_markup=main_menu(m.from_user.id))
        return
    enc, err = await extract_face(m)
    if err:
        await m.answer("❌ " + err)
        return

    known = np.frombuffer(known_raw, dtype=np.float64)
    d = float(face_recognition.face_distance([known], enc)[0])
    if d > FACE_TOLERANCE:
        attempts = data.get("attempts", 0) + 1
        await state.update_data(attempts=attempts)
        if attempts >= MAX_FACE_ATTEMPTS:
            await state.clear()
            await m.answer("❌ Yuz mos kelmadi. Urinishlar tugadi.", reply_markup=main_menu(m.from_user.id))
            await notify_admins_for(
                user["dept_id"], f"🚨 Yuz mos kelmadi: {user['name']} "
                                 f"({MAX_FACE_ATTEMPTS} marta urindi, {now().strftime('%H:%M')})")
        else:
            await m.answer(f"❌ Yuz mos kelmadi. Qayta urinib ko'ring "
                           f"({attempts}/{MAX_FACE_ATTEMPTS}).")
        return
    await finalize_mark(m, state, data["dist"])


async def finalize_mark(m: Message, state: FSMContext, dist: int):
    data = await state.get_data()
    action = data["action"]
    office = data.get("office", "")
    user = get_user(m.from_user.id)
    if not user:
        await state.clear()
        await m.answer("Siz ro'yxatdan o'chirilgansiz. Admin bilan bog'laning.", reply_markup=ReplyKeyboardRemove())
        return
    t = now()
    today, tstr = t.strftime("%Y-%m-%d"), t.strftime("%H:%M:%S")
    noacc = int(data.get("noacc", 0) or 0)

    if action == "in":
        start_dt = datetime.combine(t.date(), user_schedule(user)[0], tzinfo=TZ)
        diff = int((t - start_dt).total_seconds() // 60)
        late = diff - LATE_GRACE_MIN if diff > LATE_GRACE_MIN else 0
        db.execute("INSERT OR IGNORE INTO attendance(user_id,date,in_time,late_min,in_dist,in_office,in_noacc) "
                   "VALUES(?,?,?,?,?,?,?)", (m.from_user.id, today, tstr, late, dist, office, noacc))
        db.commit()
        excused = db.execute("SELECT 1 FROM fines WHERE user_id=? AND date=? AND kind='late' AND amount=0",
                             (m.from_user.id, today)).fetchone()
        if late and excused:
            await m.answer(f"⚠️ Keldingiz: {tstr[:5]}\nKechikish: <b>{late} daqiqa</b>",
                           parse_mode="HTML", reply_markup=main_menu(m.from_user.id))
        elif late:
            per_min = get_late_fine()
            month = today[:7]
            left_before = bonus_left(m.from_user.id, month) if get_bonus_min() > 0 else 0
            covered = min(late, left_before)            # bonus vaqtdan yechiladigan daqiqalar
            if covered:
                db.execute("UPDATE attendance SET bonus_used=? WHERE user_id=? AND date=?",
                           (covered, m.from_user.id, today))
                db.commit()
            fined_min = late - covered
            late_fine = fined_min * per_min
            if late_fine:
                add_fine(m.from_user.id, today, "late", late_fine)
            left_after = left_before - covered
            text = f"⚠️ Keldingiz: {tstr[:5]}\nKechikish: <b>{late} daqiqa</b>\n"
            if get_bonus_min() > 0 and covered == late:
                text += (f"🎁 Bonus vaqtdan <b>{late} daqiqa</b> yechildi — jarima yo'q.\n"
                         f"⏳ Bonus vaqt qoldi: <b>{fmt_min(left_after)}</b>")
            elif covered:
                text += (f"🎁 Bonus vaqtdan {covered} daqiqa yechildi, bonus tugadi.\n"
                         f"Qolgan {fined_min} daqiqa uchun jarima: <b>{money(late_fine)}</b> ({fined_min} × {money(per_min)})")
            else:
                text += f"Jarima: <b>{money(late_fine)}</b> ({late} × {money(per_min)})"
                if get_bonus_min() > 0:
                    text += "\n⏳ Bonus vaqtingiz tugagan."
            await m.answer(text, parse_mode="HTML", reply_markup=main_menu(m.from_user.id))
            await notify_admins_for(
                user["dept_id"], f"⏰ Kech qoldi: {user['name']} — {tstr[:5]} ({late} daqiqa)"
                                 + (f" | bonusdan {covered} daq yechildi (qoldi: {fmt_min(left_after)})" if get_bonus_min() > 0 else "")
                                 + f" | Jarima: {money(late_fine)}")
        else:
            await m.answer(f"✅ Keldingiz: {tstr[:5]} ({office}). Ishingizga omad!", reply_markup=main_menu(m.from_user.id))
    elif action in ("lunch_out", "lunch_in"):
        att_date = data.get("att_date") or today
        rec = db.execute("SELECT * FROM attendance WHERE user_id=? AND date=?", (m.from_user.id, att_date)).fetchone()
        error = lunch_error(rec, action)
        if not error:
            db.execute(f"UPDATE attendance SET {action}=? WHERE user_id=? AND date=?", (tstr, m.from_user.id, att_date))
            db.commit()
        if error:
            text = error
        elif action == "lunch_out":
            back = t + timedelta(minutes=get_lunch_min())
            text = (f"🍽 Abetga ketdingiz: {tstr[:5]}. Yoqimli ishtaha!\n"
                    f"⏱ Abet vaqti {get_lunch_min()} daqiqa — soat <b>{back:%H:%M}</b> gacha qaytib, "
                    f"«🍽 Abetdan keldim» ni bosing.\n"
                    f"Kechiksangiz har daqiqa uchun {money(get_lunch_fine())} jarima.")
        else:
            over = lunch_over_min(att_date, rec["lunch_out"], t)
            text = f"✅ Abetdan keldingiz: {tstr[:5]}"
            if over:
                fine, covered = apply_lunch_fine(user, att_date, over)
                text += f"\n⚠️ Abetdan <b>{over} daqiqa</b> kech qaytdingiz." + esc(lunch_result_text(user, att_date, over, fine, covered))
                if fine or covered:
                    await notify_admins_for(user["dept_id"],
                        f"🍽 Abetdan kech qoldi: {user['name']} — {over} daqiqa"
                        + (f" | bonusdan {covered} daq yechildi" if covered else "") + f" | Jarima: {money(fine)}")
            else:
                text += " — vaqtida qaytdingiz 👍"
        await m.answer(text, parse_mode="HTML", reply_markup=main_menu(m.from_user.id))
    else:
        att_date = data.get("att_date") or today
        db.execute("UPDATE attendance SET out_time=?, out_dist=?, out_office=?, out_noacc=? WHERE user_id=? AND date=?",
                   (tstr, dist, office, noacc, m.from_user.id, att_date))
        db.commit()
        text = f"🚪 Ketdingiz: {tstr[:5]} ({office}). Xayr, ko'rishguncha!"
        lrec = db.execute("SELECT lunch_out, lunch_in FROM attendance WHERE user_id=? AND date=?",
                          (m.from_user.id, att_date)).fetchone()
        if lrec and lrec["lunch_out"] and not lrec["lunch_in"]:     # abetdan qaytmay «Ketdim» bosdi
            over = lunch_over_min(att_date, lrec["lunch_out"], t)
            if over:
                fine, covered = apply_lunch_fine(user, att_date, over)
                text += (f"\n⚠️ «Abetdan keldim» bosilmagan: abet {over} daqiqaga cho'zilgan."
                         + lunch_result_text(user, att_date, over, fine, covered))
                if fine or covered:
                    await notify_admins_for(user["dept_id"],
                        f"🍽 Abetdan qaytmadi: {user['name']} — {over} daqiqa"
                        + (f" | bonusdan {covered} daq yechildi" if covered else "") + f" | Jarima: {money(fine)}")
        end_dt = datetime.combine(t.date(), user_schedule(user)[1], tzinfo=TZ)
        early = int((end_dt - t).total_seconds() // 60)
        if att_date == today and early >= EARLY_OUT_NOTIFY_MIN:
            text += f"\n⚠️ Ish tugashiga {early} daqiqa bor edi — adminga xabar yuborildi."
            fine_amt = min(early * get_late_fine(), MAX_MANUAL_FINE)
            kb = InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(text="✅ Ruxsat berish", callback_data=f"eo:ok:{m.from_user.id}:{att_date}:{early}"),
                InlineKeyboardButton(text=f"💸 Jarima ({money(fine_amt)})", callback_data=f"eo:fn:{m.from_user.id}:{att_date}:{early}")]])
            await notify_admins_for(user["dept_id"], f"🚪 Erta ketdi: {user['name']} — {tstr[:5]} "
                                                     f"(ish tugashiga {early} daqiqa qolgan, {end_dt:%H:%M})\n\n"
                                                     f"Ruxsat berasizmi yoki jarima yozasizmi?", reply_markup=kb)
        await m.answer(text, reply_markup=main_menu(m.from_user.id))
    await state.clear()


@dp.message(Mark.waiting_location)
async def not_location(m: Message):
    await m.answer("Iltimos, «📍 Joylashuvni yuborish» tugmasini bosing yoki «❌ Bekor qilish».")


# --------------------------- ISHCHI: MENING DAVOMATIM ---------------------------
# ------------------------------ RUXSAT SO'RASH ------------------------------
@dp.message(F.text == "🙋 Ruxsat so'rash")
async def leave_start(m: Message, state: FSMContext):
    if not get_user(m.from_user.id):
        await m.answer("Avval /start orqali ro'yxatdan o'ting va admin tasdiqlashini kuting.")
        return
    await state.clear()
    kb = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="Bugun", callback_data="lvd:0"),
        InlineKeyboardButton(text="Ertaga", callback_data="lvd:1")]])
    await m.answer("🙋 Qaysi kun uchun ruxsat so'raysiz?", reply_markup=kb)


@dp.callback_query(F.data.regexp(r"^lvd:[01]$"))
async def leave_day(c: CallbackQuery, state: FSMContext):
    if not get_user(c.from_user.id):
        await c.answer()
        return
    d = now().date() + timedelta(days=int(c.data[4:]))
    await state.set_state(Leave.reason)
    await state.update_data(leave_date=d.strftime("%Y-%m-%d"))
    await c.answer()
    try:
        await c.message.edit_text(f"📅 Ruxsat kuni: {d:%d.%m.%Y}")
    except Exception:
        pass
    await c.message.answer("📝 Sababini yozing (masalan: kasal bo'ldim, oilaviy sabab).",
                           reply_markup=face_menu())


@dp.message(Leave.reason, F.text)
async def leave_reason(m: Message, state: FSMContext):
    user = get_user(m.from_user.id)
    data = await state.get_data()
    ds = data.get("leave_date")
    reason = (m.text or "").strip()[:150]
    if reason.startswith("/"):
        await state.clear()
        await m.answer("Bekor qilindi.", reply_markup=main_menu(m.from_user.id))
        return
    if not user or not ds or not reason:
        await state.clear()
        await m.answer("Xatolik. Qaytadan urinib ko'ring.", reply_markup=main_menu(m.from_user.id))
        return
    if db.execute("SELECT 1 FROM leave_requests WHERE user_id=? AND date=? AND status='pending'",
                  (m.from_user.id, ds)).fetchone():
        await state.clear()
        await m.answer("⏳ Bu kun uchun so'rovingiz allaqachon adminga yuborilgan.", reply_markup=main_menu(m.from_user.id))
        return
    today_cnt = db.execute("SELECT COUNT(*) c FROM leave_requests WHERE user_id=? AND created LIKE ?",
                           (m.from_user.id, now().strftime("%Y-%m-%d") + "%")).fetchone()["c"]
    if today_cnt >= LEAVE_MAX_PER_DAY:
        await state.clear()
        await m.answer("⚠️ Bugun juda ko'p so'rov yubordingiz. Iltimos, adminga to'g'ridan-to'g'ri murojaat qiling.",
                       reply_markup=main_menu(m.from_user.id))
        return
    if db.execute("SELECT 1 FROM leave_requests WHERE user_id=? AND date=? AND status='rejected'",
                  (m.from_user.id, ds)).fetchone():
        await state.clear()
        await m.answer("❌ Bu kun uchun so'rovingiz rad etilgan. Qayta so'rov yubormang — adminga to'g'ridan-to'g'ri murojaat qiling.",
                       reply_markup=main_menu(m.from_user.id))
        return
    if db.execute("SELECT 1 FROM leave_requests WHERE user_id=? AND date=? AND status='approved'",
                  (m.from_user.id, ds)).fetchone():
        await state.clear()
        await m.answer("✅ Bu kun uchun sizga allaqachon ruxsat berilgan.", reply_markup=main_menu(m.from_user.id))
        return
    cur = db.execute("INSERT INTO leave_requests(user_id,date,reason,created) VALUES(?,?,?,?)",
                     (m.from_user.id, ds, reason, now().strftime("%Y-%m-%d %H:%M:%S")))
    db.commit()
    lid = cur.lastrowid
    await state.clear()
    dd = datetime.strptime(ds, "%Y-%m-%d").strftime("%d.%m.%Y")
    await m.answer(f"✅ So'rovingiz adminga yuborildi ({dd}). Javob kelganda sizga xabar beraman.",
                   reply_markup=main_menu(m.from_user.id))
    kb = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Ruxsat berish", callback_data=f"lvok:{lid}"),
        InlineKeyboardButton(text="❌ Rad etish", callback_data=f"lvno:{lid}")]])
    await notify_admins_for(user["dept_id"],
                            f"🙋 Ruxsat so'rovi\n\n👤 {user['name']}\n🏢 Bo'lim: {dept_name(user['dept_id'])}\n"
                            f"📅 Sana: {dd}\n📝 Sabab: {reason}", reply_markup=kb)


@dp.message(Leave.reason)
async def leave_reason_other(m: Message):
    await m.answer("Iltimos, sababni matn bilan yozing yoki «❌ Bekor qilish».")


@dp.callback_query(F.data.regexp(r"^eo:(ok|fn):\d+:\d{4}-\d{2}-\d{2}:\d+$"))
async def early_out_review(c: CallbackQuery):
    """Erta ketgan ishchi: admin «Ruxsat» yoki «Jarima» ni tanlaydi (birinchi bosgan admin hal qiladi)."""
    if admin_scope(c.from_user.id) is None:
        await c.answer("Faqat adminlar uchun.", show_alert=True)
        return
    _, act_, uid_s, ds, mins_s = c.data.split(":")
    uid, mins = int(uid_s), int(mins_s)
    key = f"early:{uid}:{ds}"
    if meta_get(key):
        await c.answer("Bu allaqachon hal qilingan.", show_alert=True)
        try:
            await c.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass
        return
    u = get_user(uid)
    if not u:
        await c.answer("Ishchi topilmadi.", show_alert=True)
        return
    who = c.from_user.full_name
    dd = f"{ds[8:10]}.{ds[5:7]}"
    if act_ == "ok":
        meta_set(key, "ok")
        verdict = f"✅ Ruxsat berildi ({who})"
        notice = f"✅ {dd} kuni erta ketishingizga ruxsat berildi. Jarima yozilmaydi."
        audit(c.from_user.id, "early_ok", uid, f"{ds} — {mins} daq")
    else:
        amount = min(mins * get_late_fine(), MAX_MANUAL_FINE)
        if amount <= 0:
            await c.answer("Jarima summasi 0. Sozlamalarda kechikish jarimasini tekshiring.", show_alert=True)
            return
        meta_set(key, "fine")
        t_ = now()
        db.execute("INSERT INTO manual_fines(user_id,date,amount,reason,by_admin,created) VALUES(?,?,?,?,?,?)",
                   (uid, ds, amount, f"Erta ketgan ({dd}): ish tugashiga {mins} daqiqa qolganda ketdi", c.from_user.id,
                    t_.strftime("%Y-%m-%d %H:%M:%S")))
        db.commit()
        verdict = f"💸 Jarima yozildi: {money(amount)} ({who})"
        notice = f"💸 {dd} kuni erta ketganingiz uchun jarima yozildi: {money(amount)} ({mins} × {money(get_late_fine())})."
        audit(c.from_user.id, "fine_add", uid, f"{money(amount)} — erta ketgan, {mins} daq")
    await c.answer(verdict)
    try:
        await c.message.edit_text((c.message.text or "") + "\n\n" + verdict)
    except Exception:
        pass
    try:
        await bot.send_message(uid, notice)
    except Exception:
        pass


@dp.callback_query(F.data.regexp(r"^(lvok|lvno):\d+$"))
async def leave_review(c: CallbackQuery):
    if admin_scope(c.from_user.id) is None:
        await c.answer("Faqat adminlar uchun.", show_alert=True)
        return
    action, _, lid_s = c.data.partition(":")
    r = db.execute("SELECT * FROM leave_requests WHERE id=?", (int(lid_s),)).fetchone()
    if not r or r["status"] != "pending":
        await c.answer("Bu so'rov allaqachon ko'rib chiqilgan.", show_alert=True)
        try:
            await c.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass
        return
    who = c.from_user.full_name
    dd = datetime.strptime(r["date"], "%Y-%m-%d").strftime("%d.%m.%Y")
    if action == "lvok":
        excuse_day(r["user_id"], r["date"])
        db.execute("UPDATE leave_requests SET status='approved', decided_by=? WHERE id=?", (c.from_user.id, r["id"]))
        verdict = f"✅ Ruxsat berildi ({who})"
        notice = f"✅ {dd} kuni uchun ruxsatingiz tasdiqlandi. Shu kun uchun jarima yozilmaydi."
    else:
        db.execute("UPDATE leave_requests SET status='rejected', decided_by=? WHERE id=?", (c.from_user.id, r["id"]))
        verdict = f"❌ Rad etildi ({who})"
        notice = f"❌ {dd} kuni uchun ruxsat so'rovingiz rad etildi. Savollar bo'lsa, adminga murojaat qiling."
    db.commit()
    audit(c.from_user.id, "leave_ok" if action == "lvok" else "leave_no", r["user_id"], f"{dd} — {r['reason']}")
    await c.answer(verdict)
    try:
        await c.message.edit_text((c.message.text or "") + "\n\n" + verdict)
    except Exception:
        pass
    try:
        await bot.send_message(r["user_id"], notice)
    except Exception:
        pass


@dp.message(F.text == "📅 Mening davomatim")
async def my_attendance(m: Message):
    """Ishchi faqat qachon kelib, qachon ketganini ko'radi (jarima va summalar ko'rsatilmaydi)."""
    user = get_user(m.from_user.id)
    if not user:
        return
    month = now().strftime("%Y-%m")
    rows = db.execute("SELECT * FROM attendance WHERE user_id=? AND date LIKE ? ORDER BY date",
                      (m.from_user.id, month + "%")).fetchall()
    head = f"📅 {month}\n🕒 Ish vaqtingiz: {schedule_text(user)}"
    if not rows:
        if get_bonus_min() > 0:
            head += f"\n⏳ Bonus vaqt: {fmt_min(bonus_left(m.from_user.id, month))} qoldi"
        await m.answer(head + "\n\nBu oy hali yozuv yo'q.")
        return
    lines = [f"{r['date'][8:]}: {r['in_time'][:5]} → {r['out_time'][:5] if r['out_time'] else '—'}"
             + (f"  (🍽 {lunch_text(r)})" if r["lunch_out"] else "") for r in rows]
    if get_bonus_min() > 0:
        head += f"\n⏳ Bonus vaqt: {fmt_min(bonus_left(m.from_user.id, month))} qoldi (oyiga {fmt_min(get_bonus_min())})"
    await m.answer(head + "\n\nKun: keldi → ketdi\n" + "\n".join(lines))


# ------------------------------------ ADMIN ------------------------------------
def need_admin(func):
    async def wrapper(m: Message):
        scope = admin_scope(m.from_user.id)
        if scope is None:
            await m.answer("⛔ Bu buyruq faqat adminlar uchun.")
            return
        return await func(m, scope)
    return wrapper


def need_super(func):
    async def wrapper(m: Message):
        if admin_scope(m.from_user.id) is None:
            await m.answer("⛔ Bu buyruq faqat adminlar uchun.")
            return
        return await func(m)
    return wrapper


@dp.callback_query(F.data.regexp(r"^(appr|rej):\d+$"))
async def review_application(c: CallbackQuery):
    action, _, uid_s = c.data.partition(":")
    uid = int(uid_s)
    row = get_pending(uid)
    if not row:
        await c.answer("Bu ariza allaqachon ko'rib chiqilgan.", show_alert=True)
        try:
            await c.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass
        return
    if not can_review(c.from_user.id, row["dept_id"]):
        await c.answer("Sizda bu arizani ko'rib chiqish huquqi yo'q.", show_alert=True)
        return
    who = c.from_user.full_name
    if action == "appr":
        # created = bugun: kutib turgan kunlar uchun kelmaganlik jarimasi yozilmaydi
        db.execute("UPDATE users SET active=1, pending=0, created=? WHERE id=?",
                   (now().strftime("%Y-%m-%d"), uid))
        db.commit()
        verdict = f"✅ Tasdiqlandi ({who})"
        notice, kb = "✅ Arizangiz tasdiqlandi! Endi davomatni belgilashingiz mumkin 👇", main_menu()
    else:
        db.execute("DELETE FROM users WHERE id=? AND pending=1", (uid,))
        db.commit()
        verdict = f"❌ Rad etildi ({who})"
        notice, kb = ("❌ Arizangiz rad etildi. Savollar bo'lsa adminga murojaat qiling. "
                      "Kerak bo'lsa /start orqali qaytadan ariza berishingiz mumkin."), ReplyKeyboardRemove()
    await c.answer(verdict)
    try:
        await c.message.edit_text(application_text(row) + "\n\n" + verdict)
    except Exception:
        pass
    try:
        await bot.send_message(uid, notice, reply_markup=kb)
    except Exception:
        pass


@dp.message(Command("kutayotganlar"))
@need_admin
async def pending_cmd(m: Message, scope):
    rows = db.execute("SELECT * FROM users WHERE pending=1 AND (:d IS NULL OR dept_id=:d) ORDER BY created",
                      {"d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer("Tasdiqlanishini kutayotgan ariza yo'q ✅")
        return
    for r in rows[:20]:
        await m.answer(application_text(r), reply_markup=review_keyboard(r["id"]))
    if len(rows) > 20:
        await m.answer(f"… va yana {len(rows) - 20} ta ariza. Avvalgilarini ko'rib chiqqach /kutayotganlar ni qayta bosing.")


@dp.message(F.text == "📊 Bugun")
@dp.message(Command("bugun"))
@need_admin
async def today_cmd(m: Message, scope):
    today = now().strftime("%Y-%m-%d")
    rows = db.execute("""
        SELECT u.name, u.dept_id, a.in_time, a.out_time, a.late_min
        FROM users u JOIN attendance a ON a.user_id=u.id
        WHERE a.date=:t AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.in_time""", {"t": today, "d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer("Bugun hali hech kim kelmagan.")
        return
    lines = []
    for r in rows:
        out = r["out_time"][:5] if r["out_time"] else "—"
        late = f" ⚠️{r['late_min']}d" if r["late_min"] else ""
        lines.append(f"• {r['name']} ({dept_name(r['dept_id'])}): {r['in_time'][:5]} → {out}{late}")
    await m.answer(f"📋 Bugun ({today}) — {len(rows)} kishi:\n\n" + "\n".join(lines))


@dp.message(F.text == "❌ Kelmaganlar")
@dp.message(Command("kelmaganlar"))
@need_admin
async def absent_cmd(m: Message, scope):
    today = now().strftime("%Y-%m-%d")
    rows = db.execute("""
        SELECT u.name, u.dept_id FROM users u
        WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d)
          AND NOT EXISTS (SELECT 1 FROM attendance a WHERE a.user_id=u.id AND a.date=:t)
          AND u.id NOT IN (SELECT user_id FROM leave_requests WHERE date=:t AND status='approved')
        ORDER BY u.name""", {"t": today, "d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer("✅ Hamma kelgan!")
        return
    await m.answer(f"❌ Bugun kelmaganlar ({len(rows)}):\n\n" +
                   "\n".join(f"• {r['name']} ({dept_name(r['dept_id'])})" for r in rows))


@dp.message(F.text == "⏰ Kech qolganlar")
@dp.message(Command("kechqolganlar"))
@need_admin
async def late_cmd(m: Message, scope):
    today = now().strftime("%Y-%m-%d")
    rows = db.execute("""
        SELECT u.name, u.dept_id, a.in_time, a.late_min FROM users u
        JOIN attendance a ON a.user_id=u.id
        WHERE a.date=:t AND a.late_min>0 AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.late_min DESC""", {"t": today, "d": scope_param(scope)}).fetchall()
    lrows = db.execute("""
        SELECT u.name, u.dept_id, a.lunch_late FROM users u JOIN attendance a ON a.user_id=u.id
        WHERE a.date=:t AND a.lunch_late>0 AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.lunch_late DESC""", {"t": today, "d": scope_param(scope)}).fetchall()
    if not rows and not lrows:
        await m.answer("Bugun kech qolgan yo'q 👍")
        return
    text = ""
    if rows:
        text += "⏰ Bugun ishga kech qolganlar:\n\n" + "\n".join(
            f"• {r['name']} ({dept_name(r['dept_id'])}): {r['in_time'][:5]} — {r['late_min']} daqiqa"
            for r in rows)
    if lrows:
        text += ("\n\n" if text else "") + "🍽 Abetdan kech qolganlar:\n\n" + "\n".join(
            f"• {r['name']} ({dept_name(r['dept_id'])}): {r['lunch_late']} daqiqa" for r in lrows)
    await m.answer(text)


@dp.message(F.text == "👥 Ishchilar")
@dp.message(Command("ishchilar"))
@need_admin
async def workers_cmd(m: Message, scope):
    users = users_in_scope(scope)
    if not users:
        await m.answer("Ishchilar yo'q.")
        return
    await send_long(m.from_user.id, "👥 Ishchilar:\n\n" + "\n".join(
        f"{u['id']} — {u['name']} ({dept_name(u['dept_id'])}, {u['office'] or '—'}) "
        f"🕒 {schedule_text(u)}" + ("" if (u["work_start"] and u["work_end"]) else " (umumiy)")
        for u in users), parse_mode=None)


# ---------------------------------- EXCEL HISOBOT ----------------------------------
def _no_formulas(wb):
    """Excelda '=' bilan boshlangan matn formula bo'lib ishlamasin (ism orqali hujumga qarshi)."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    c.data_type = "s"


def build_report(scope, month: str, only_date=None) -> bytes:
    year, mon = map(int, month.split("-"))
    first = date(year, mon, 1)
    last = (date(year + (mon == 12), (mon % 12) + 1, 1) - timedelta(days=1))
    end = min(last, now().date())
    workdays = [first + timedelta(days=i) for i in range((end - first).days + 1)
                if is_workday(first + timedelta(days=i))]

    if only_date:   # faqat bitta kun uchun hisobot
        workdays = [only_date] if is_workday(only_date) else []

    users = users_in_scope(scope)
    recs = db.execute("SELECT * FROM attendance WHERE date LIKE ? ORDER BY date",
                      (month + "%",)).fetchall()
    by_user = {}
    for r in recs:
        by_user.setdefault(r["user_id"], {})[r["date"]] = r

    finalize_absences()
    fine_rows = db.execute("SELECT user_id, date, kind, amount FROM fines WHERE date LIKE ?",
                           (month + "%",)).fetchall()
    fine_day = {}
    fine_kind_day = {}
    for f in fine_rows:
        fine_day[(f["user_id"], f["date"])] = fine_day.get((f["user_id"], f["date"]), 0) + f["amount"]
        k_ = (f["user_id"], f["date"], f["kind"])
        fine_kind_day[k_] = fine_kind_day.get(k_, 0) + f["amount"]
    manual_rows = db.execute("SELECT * FROM manual_fines WHERE date LIKE ? ORDER BY date, id",
                             (month + "%",)).fetchall()
    manual_day = {}
    for g in manual_rows:
        if not g["cancelled"]:
            manual_day[(g["user_id"], g["date"])] = manual_day.get((g["user_id"], g["date"]), 0) + g["amount"]
    today_d = now().date()
    excused = {}   # ruxsat berilgan / jarimasi bekor qilingan kunlar: «kelmagan» hisoblanmaydi
    for r_ in db.execute("SELECT user_id, date FROM leave_requests WHERE status='approved' AND date LIKE ?",
                         (month + "%",)):
        excused.setdefault(r_["user_id"], set()).add(r_["date"])
    if get_absent_fine() > 0:
        for f in fine_rows:
            if f["kind"] == "absent" and f["amount"] == 0:
                excused.setdefault(f["user_id"], set()).add(f["date"])

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="2F5597")
    head_font = Font(bold=True, color="FFFFFF")
    late_fill = PatternFill("solid", fgColor="FFE699")
    absent_fill = PatternFill("solid", fgColor="F4B6B6")

    def style_header(ws, ncols):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill, cell.font = head_fill, head_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"

    def autosize(ws):
        for col in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(width + 3, 40)

    # --- 1-varaq: Umumiy ---
    ws = wb.active
    ws.title = "Umumiy"
    ws.append(["№", "Ism-familiya", "Bo'lim", "Ish vaqti", "Ish kunlari", "Kelgan kunlar", "Kelmagan kunlar",
               "Kech qolgan (marta)", "Jami kechikish (daqiqa)", "Jami ishlagan (soat)",
               "Kech qolish jarimasi", "Abet jarimasi", "Kelmaganlik jarimasi", "Qo'lda jarimalar",
               "JAMI JARIMA (so'm)"])
    style_header(ws, 15)
    sum_late_f = sum_lunch_f = sum_abs_f = sum_man_f = 0
    for i, u in enumerate(users, 1):
        days = by_user.get(u["id"], {})
        came = len(days)
        late_n = sum(1 for r in days.values() if r["late_min"] > 0)
        late_sum = sum(r["late_min"] for r in days.values())
        secs = 0
        for r in days.values():
            if r["in_time"] and r["out_time"]:
                a_ = datetime.strptime(r["in_time"], "%H:%M:%S")
                b_ = datetime.strptime(r["out_time"], "%H:%M:%S")
                secs += max(0, (b_ - a_).total_seconds())
        created = u["created"] or "0000-00-00"
        absent = sum(1 for d in workdays if d < today_d and d.strftime("%Y-%m-%d") not in days
                     and d.strftime("%Y-%m-%d") > created
                     and d.strftime("%Y-%m-%d") not in excused.get(u["id"], ()))
        user_workdays = sum(1 for d in workdays if d.strftime("%Y-%m-%d") >= created)
        late_f = sum(f["amount"] for f in fine_rows if f["user_id"] == u["id"] and f["kind"] == "late")
        lunch_f = sum(f["amount"] for f in fine_rows if f["user_id"] == u["id"] and f["kind"] == "lunch")
        abs_f = sum(f["amount"] for f in fine_rows if f["user_id"] == u["id"] and f["kind"] == "absent")
        man_f = sum(g["amount"] for g in manual_rows if g["user_id"] == u["id"] and not g["cancelled"])
        sum_late_f += late_f
        sum_lunch_f += lunch_f
        sum_abs_f += abs_f
        sum_man_f += man_f
        ws.append([i, u["name"], dept_name(u["dept_id"]), schedule_text(u), user_workdays, came, absent,
                   late_n, late_sum, round(secs / 3600, 1), late_f, lunch_f, abs_f, man_f,
                   late_f + lunch_f + abs_f + man_f])
    ws.append(["", "JAMI", "", "", "", "", "", "", "", "", sum_late_f, sum_lunch_f, sum_abs_f, sum_man_f,
               sum_late_f + sum_lunch_f + sum_abs_f + sum_man_f])
    for c in range(1, 16):
        ws.cell(row=ws.max_row, column=c).font = Font(bold=True)
    autosize(ws)

    # --- 2-varaq: Kunlik tafsilot ---
    ws2 = wb.create_sheet("Kunlik")
    ws2.append(["Sana", "Ism-familiya", "Bo'lim", "Keldi", "Ketdi", "Kechikish (daq)",
                "Filialdan masofa (m)", "Holat", "Jarima (so'm)", "Filial", "GPS", "Abetga ketdi", "Abetdan keldi",
                "Abetdan kech (daq)"])
    style_header(ws2, 14)
    for d in workdays:
        ds = d.strftime("%Y-%m-%d")
        for u in users:
            created = u["created"] or "0000-00-00"
            if ds < created:        # hali ro'yxatdan o'tmagan kunlar jadvalga kirmaydi
                continue
            r = by_user.get(u["id"], {}).get(ds)
            fine = fine_day.get((u["id"], ds), 0) + manual_day.get((u["id"], ds), 0)
            if r:
                status = "Kech qoldi" if r["late_min"] else "Vaqtida"
                ws2.append([ds, u["name"], dept_name(u["dept_id"]), r["in_time"][:5],
                            r["out_time"][:5] if r["out_time"] else "", r["late_min"],
                            r["in_dist"], status, fine, r["in_office"] or "",
                            "⚠️ aniqlik yo'q" if r["in_noacc"] else "",
                            (r["lunch_out"] or "")[:5], (r["lunch_in"] or "")[:5], r["lunch_late"] or ""])
                if r["late_min"]:
                    for c in range(1, 12):
                        ws2.cell(row=ws2.max_row, column=c).fill = late_fill
            else:
                if d < today_d and ds <= created:
                    # ro'yxatdan o'tgan kuni kelmagan: jarima yozilmaydi, qizil bo'yalmaydi
                    ws2.append([ds, u["name"], dept_name(u["dept_id"]), "", "", "", "", "Ro'yxat kuni", fine, ""])
                    continue
                if ds in excused.get(u["id"], ()):
                    ws2.append([ds, u["name"], dept_name(u["dept_id"]), "", "", "", "", "Ruxsat bilan", fine, ""])
                    continue
                status = "Hali kelmadi" if d >= today_d else "Kelmadi"
                ws2.append([ds, u["name"], dept_name(u["dept_id"]), "", "", "", "", status, fine, ""])
                for c in range(1, 12):
                    ws2.cell(row=ws2.max_row, column=c).fill = absent_fill
    autosize(ws2)

    # --- 3-varaq: Faqat kech qolganlar (sana bilan) ---
    ws3 = wb.create_sheet("Kech qolganlar")
    ws3.append(["Sana", "Ism-familiya", "Bo'lim", "Kelgan vaqti", "Kechikish (daq)", "Jarima (so'm)"])
    style_header(ws3, 6)
    wd_set = {d.strftime("%Y-%m-%d") for d in workdays}
    late_list = []
    for u in users:
        for ds_, r in by_user.get(u["id"], {}).items():
            if ds_ in wd_set and r["late_min"] > 0:
                late_list.append((ds_, u["name"], dept_name(u["dept_id"]), r["in_time"][:5],
                                  r["late_min"], fine_kind_day.get((u["id"], ds_, "late"), 0)))
    late_list.sort()
    for row in late_list:
        ws3.append(list(row))
        for c in range(1, 7):
            ws3.cell(row=ws3.max_row, column=c).fill = late_fill
    ws3.append(["JAMI", f"{len(late_list)} marta", "", "", sum(x[4] for x in late_list),
                sum(x[5] for x in late_list)])
    for c in range(1, 7):
        ws3.cell(row=ws3.max_row, column=c).font = Font(bold=True)
    autosize(ws3)

    # --- 3.1-varaq: Abetdan kech qolganlar ---
    ws3b = wb.create_sheet("Abetdan kech qolganlar")
    ws3b.append(["Sana", "Ism-familiya", "Bo'lim", "Abetga ketdi", "Abetdan keldi", "Kechikish (daq)", "Jarima (so'm)"])
    style_header(ws3b, 7)
    lunch_list = []
    for u in users:
        for ds_, r in by_user.get(u["id"], {}).items():
            if ds_ in wd_set and (r["lunch_late"] or 0) > 0:
                lunch_list.append((ds_, u["name"], dept_name(u["dept_id"]), (r["lunch_out"] or "")[:5],
                                   (r["lunch_in"] or "")[:5] or "qaytmadi", r["lunch_late"],
                                   fine_kind_day.get((u["id"], ds_, "lunch"), 0)))
    lunch_list.sort()
    for row in lunch_list:
        ws3b.append(list(row))
        for c in range(1, 8):
            ws3b.cell(row=ws3b.max_row, column=c).fill = late_fill
    ws3b.append(["JAMI", f"{len(lunch_list)} marta", "", "", "", sum(x[5] for x in lunch_list),
                 sum(x[6] for x in lunch_list)])
    for c in range(1, 8):
        ws3b.cell(row=ws3b.max_row, column=c).font = Font(bold=True)
    autosize(ws3b)

    # --- 4-varaq: Qo'lda yozilgan jarimalar (sabab bilan) ---
    ws4 = wb.create_sheet("Qo'lda jarimalar")
    ws4.append(["Jarima №", "Sana", "Ism-familiya", "Bo'lim", "Summa (so'm)", "Sabab", "Holat"])
    style_header(ws4, 7)
    uid_map = {u["id"]: u for u in users}
    man_total = 0
    for g in manual_rows:
        u = uid_map.get(g["user_id"])
        if not u or (only_date and g["date"] != only_date.strftime("%Y-%m-%d")):
            continue
        ws4.append([g["id"], g["date"], u["name"], dept_name(u["dept_id"]), g["amount"], g["reason"],
                    "Bekor qilingan" if g["cancelled"] else "Amalda"])
        if not g["cancelled"]:
            man_total += g["amount"]
    ws4.append(["JAMI", "", "", "", man_total, "", ""])
    for c in range(1, 8):
        ws4.cell(row=ws4.max_row, column=c).font = Font(bold=True)
    autosize(ws4)

    if not only_date:   # --- 5-varaq: Oylik hisob-kitob ---
        ws5 = wb.create_sheet("Oylik hisob")
        ws5.append(["Ism-familiya", "Bo'lim", "Oylik", "Mukofot", "Jarimalar", "Avans", "Qo'lga tegadi"])
        style_header(ws5, 7)
        totals = [0] * 5
        for u in users:
            p = pay_summary(u["id"], month)
            vals = [p["salary"], p["bonus"], p["fines"], p["advance"], p["net"]]
            totals = [x + y for x, y in zip(totals, vals)]
            ws5.append([u["name"], dept_name(u["dept_id"]), *vals])
        ws5.append(["JAMI", "", *totals])
        for c in range(1, 8):
            ws5.cell(row=ws5.max_row, column=c).font = Font(bold=True)
        autosize(ws5)

    _no_formulas(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@dp.message(F.text == "📑 Excel hisobot")
@dp.message(Command("hisobot"))
@need_admin
async def report_cmd(m: Message, scope):
    parts = (m.text or "").split() if (m.text or "").startswith("/") else []
    month = parts[1] if len(parts) > 1 else now().strftime("%Y-%m")
    try:
        datetime.strptime(month, "%Y-%m")
    except ValueError:
        await m.answer("Format: /hisobot 2026-10")
        return
    data = build_report(scope, month)
    await m.answer_document(BufferedInputFile(data, filename=f"davomat_{month}.xlsx"),
                            caption=f"📊 {month} oyi hisoboti")


# -------------------------- BOSH ADMIN: BO'LIM VA ADMINLAR --------------------------
@dp.message(Command("bolimlar"))
@need_super
async def depts_cmd(m: Message):
    rows = db.execute("SELECT * FROM departments ORDER BY id").fetchall()
    await m.answer("🏢 Bo'limlar:\n\n" + "\n".join(f"{r['id']} — {r['name']}" for r in rows)
                   if rows else "Bo'limlar yo'q. /bolim_qosh Nom")


@dp.message(Command("bolim_qosh"))
@need_super
async def dept_add(m: Message):
    parts = (m.text or "").split(maxsplit=1)
    name = parts[1].strip() if len(parts) > 1 else ""
    if len(name) < 2:
        await m.answer("Format: /bolim_qosh Bo'lim nomi")
        return
    try:
        db.execute("INSERT INTO departments(name) VALUES(?)", (name,))
        db.commit()
    except sqlite3.IntegrityError:
        await m.answer("Bunday bo'lim allaqachon bor.")
        return
    audit(m.from_user.id, "dept_add", None, name)
    await m.answer(f"✅ Bo'lim qo'shildi: {name}\n/bolimlar — ro'yxat va ID lar")


@dp.message(Command("adminlar"))
@need_super
async def admins_cmd(m: Message):
    lines = [f"{uid} — admin (fayldagi asosiy)" for uid in sorted(SUPER_ADMINS)]
    for r in db.execute("SELECT user_id, dept_id FROM admins ORDER BY user_id").fetchall():
        u = db.execute("SELECT name FROM users WHERE id=?", (r["user_id"],)).fetchone()
        who = f" ({u['name']})" if u else ""
        lines.append(f"{r['user_id']}{who} — admin")
    await m.answer("👮 Adminlar:\n\n" + "\n".join(lines))


@dp.message(Command("admin_qosh"))
@need_super
async def admin_add(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /admin_qosh ID")
        return
    uid = int(p[1])
    if admin_scope(uid) is not None:
        await m.answer("Bu foydalanuvchi allaqachon admin.")
        return
    db.execute("INSERT OR REPLACE INTO admins(user_id, dept_id) VALUES(?,NULL)", (uid,))
    db.commit()
    audit(m.from_user.id, "admin_add", uid)
    await m.answer(f"✅ {uid} admin qilindi (hamma huquqlar bilan).")
    await set_app_button(uid)
    try:
        await bot.send_message(uid, "👮 Siz admin etib tayinlandingiz. /start ni bosing.")
    except Exception:
        await m.answer("ℹ️ Unga xabar yuborib bo'lmadi: u botda /start bosmagan bo'lishi mumkin.")


@dp.message(Command("admin_ochir"))
@need_super
async def admin_del(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /admin_ochir ID")
        return
    if int(p[1]) in SUPER_ADMINS:
        await m.answer("Bu adminni bot orqali olib tashlab bo'lmaydi (u fayl ichida: SUPER_ADMINS).")
        return
    cur = db.execute("DELETE FROM admins WHERE user_id=?", (int(p[1]),))
    db.commit()
    if cur.rowcount:
        try:
            await bot.set_chat_menu_button(chat_id=int(p[1]), menu_button=MenuButtonDefault())
        except Exception:
            pass
    if cur.rowcount:
        audit(m.from_user.id, "admin_del", int(p[1]))
    await m.answer("🗑 Admin olib tashlandi." if cur.rowcount else "Bunday admin topilmadi.")


@dp.message(Command("filiallar"))
@need_super
async def offices_cmd(m: Message):
    lines = []
    for i, o in enumerate(OFFICES, 1):
        ok = o.get("lat") is not None and o.get("lon") is not None
        cnt = db.execute("SELECT COUNT(*) c FROM users WHERE active=1 AND office=?", (o["name"],)).fetchone()["c"]
        pos = f" | {o['lat']}, {o['lon']}" if ok else ""
        lines.append(f"{i} — {o['name']} | ishchilar: {cnt}{pos}" + ("" if ok else " | ⚠️ koordinata yozilmagan"))
    await m.answer("🏢 Filiallar (bot hozir shu koordinatalar bilan ishlayapti):\n\n" + "\n".join(lines) +
                   f"\n\n📄 Ishlayotgan fayl: {os.path.abspath(__file__)}\n🗄 Baza: {os.path.abspath(DB_FILE)}\n"
                   "Koordinatani o'zgartirgan bo'lsangiz, fayl saqlangach botni QAYTA ISHGA TUSHIRING.")


@dp.message(Command("ishchi_filial"))
@need_super
async def worker_office(m: Message):
    p = (m.text or "").split()
    offs = {i + 1: o for i, o in configured_offices()}
    if len(p) < 3 or not (p[1].isdigit() and p[2].isdigit()) or int(p[2]) not in offs:
        await m.answer("Format: /ishchi_filial ISHCHI_ID FILIAL_NO\n"
                       "Filial raqamlari uchun /filiallar ni ko'ring.")
        return
    if not db.execute("SELECT 1 FROM users WHERE id=? AND active=1", (int(p[1]),)).fetchone():
        await m.answer("Bunday ishchi topilmadi.")
        return
    db.execute("UPDATE users SET office=? WHERE id=?", (offs[int(p[2])]["name"], int(p[1])))
    db.commit()
    audit(m.from_user.id, "office", int(p[1]), offs[int(p[2])]["name"])
    await m.answer(f"✅ Filial o'zgartirildi: {offs[int(p[2])]['name']}")


@dp.message(Command("bolim_ochir"))
@need_super
async def dept_del(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /bolim_ochir ID")
        return
    db.execute("UPDATE users SET dept_id=NULL WHERE dept_id=?", (int(p[1]),))
    db.execute("DELETE FROM admins WHERE dept_id=?", (int(p[1]),))
    db.execute("DELETE FROM departments WHERE id=?", (int(p[1]),))
    db.commit()
    audit(m.from_user.id, "dept_del", None, p[1])
    await m.answer("🗑 Bo'lim o'chirildi.")


@dp.message(Command("ishchi_bolim"))
@need_super
async def worker_dept(m: Message):
    p = (m.text or "").split()
    if len(p) < 3 or not (p[1].isdigit() and p[2].isdigit()):
        await m.answer("Format: /ishchi_bolim ISHCHI_ID BOLIM_ID")
        return
    db.execute("UPDATE users SET dept_id=? WHERE id=?", (int(p[2]), int(p[1])))
    db.commit()
    audit(m.from_user.id, "worker_dept", int(p[1]), p[2])
    await m.answer("✅ Bo'lim o'zgartirildi.")


@dp.message(F.text == "⚙️ Boshqa")
@need_admin
async def more_cmd(m: Message, scope):
    await m.answer(admin_commands_text(m.from_user.id), parse_mode="HTML")


@dp.message(Command("kunlik"))
@need_admin
async def daily_cmd(m: Message, scope):
    finalize_absences()
    await send_long(m.from_user.id, morning_text(scope))


@dp.message(F.text == "💸 Jarimalar")
@dp.message(Command("jarimalar"))
@need_admin
async def fines_cmd(m: Message, scope):
    parts = (m.text or "").split() if (m.text or "").startswith("/") else []
    month = parts[1] if len(parts) > 1 else now().strftime("%Y-%m")
    try:
        datetime.strptime(month, "%Y-%m")
    except ValueError:
        await m.answer("Format: /jarimalar 2026-10")
        return
    finalize_absences()
    rows = db.execute("""
        SELECT u.name,
          COALESCE((SELECT SUM(amount) FROM fines f
                    WHERE f.user_id=u.id AND f.date LIKE :m AND f.kind='late'), 0)   AS late_f,
          COALESCE((SELECT SUM(amount) FROM fines f
                    WHERE f.user_id=u.id AND f.date LIKE :m AND f.kind='lunch'), 0)  AS lunch_f,
          COALESCE((SELECT SUM(amount) FROM fines f
                    WHERE f.user_id=u.id AND f.date LIKE :m AND f.kind='absent'), 0) AS abs_f,
          COALESCE((SELECT SUM(amount) FROM manual_fines g
                    WHERE g.user_id=u.id AND g.date LIKE :m AND g.cancelled=0), 0)   AS man_f
        FROM users u WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d)""",
                      {"m": month + "%", "d": scope_param(scope)}).fetchall()
    rows = sorted((r for r in rows if r["late_f"] + r["lunch_f"] + r["abs_f"] + r["man_f"] > 0),
                  key=lambda r: -(r["late_f"] + r["lunch_f"] + r["abs_f"] + r["man_f"]))
    if not rows:
        await m.answer(f"{month} oyida jarima yo'q 👍")
        return
    total = sum(r["late_f"] + r["lunch_f"] + r["abs_f"] + r["man_f"] for r in rows)
    lines = [f"• {esc(r['name'])}: kech qolish {money(r['late_f'])}"
             + (f", abet {money(r['lunch_f'])}" if r["lunch_f"] else "")
             + f", kelmagan {money(r['abs_f'])}"
             + (f", qo'lda {money(r['man_f'])}" if r["man_f"] else "")
             + f" → <b>{money(r['late_f'] + r['lunch_f'] + r['abs_f'] + r['man_f'])}</b>" for r in rows]
    await send_long(m.from_user.id, f"💸 <b>{month} jarimalar</b>\n\n" + "\n".join(lines) +
                    f"\n\n<b>Jami: {money(total)}</b>")


def parse_day(text):
    """«21.10.2026» (kun.oy.yil) — yoki eski «2026-10-21» — ni «2026-10-21» ko'rinishiga keltiradi; noto'g'ri bo'lsa None."""
    t = (text or "").strip()
    for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(t, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


@dp.message(Command("jarima_ochir"))
@need_super
async def fine_cancel(m: Message):
    p = (m.text or "").split()
    ds = None
    try:
        uid = int(p[1])
        ds = parse_day(p[2])
    except (IndexError, ValueError):
        pass
    if ds is None:
        await m.answer("Format: /jarima_ochir ISHCHI_ID 21.10.2026  (kun.oy.yil)\n"
                       "(Kasallik/ruxsat uchun kelajak kunga ham oldindan ishlatsa bo'ladi)")
        return
    u = get_user(uid)
    if not u:
        await m.answer("Bunday ishchi topilmadi.")
        return
    dd = datetime.strptime(ds, "%Y-%m-%d").strftime("%d.%m.%Y")
    restored = excuse_day(uid, ds)   # kechikish va kelmaganlik jarimasi ikkalasi ham 0; kelajak kunga ham ishlaydi
    audit(m.from_user.id, "fine_cancel", uid, ds + (f", bonus qaytdi {fmt_min(restored)}" if restored else ""))
    await m.answer(f"✅ {u['name']}: {dd} kuni uchun jarima bekor qilindi." + (f"\n🎁 Bonus vaqt qaytarildi: {fmt_min(restored)}" if restored else ""))


@dp.message(Command("yuz_reset"))
@need_super
async def face_reset(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /yuz_reset ISHCHI_ID\n(Ishchi keyingi «Keldim»da yuzini qayta ro'yxatdan o'tkazadi)")
        return
    db.execute("UPDATE users SET face=NULL WHERE id=?", (int(p[1]),))
    db.commit()
    audit(m.from_user.id, "face_reset", int(p[1]))
    await m.answer("✅ Yuz ma'lumoti o'chirildi. Ishchi qayta ro'yxatga oladi.")


def build_worker_archive(wid: int) -> bytes:
    """Ishchining butun ma'lumotlari (davomat, jarimalar) — o'chirishdan oldin Excel fayl."""
    u = db.execute("SELECT * FROM users WHERE id=?", (wid,)).fetchone()
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="2F5597")
    head_font = Font(bold=True, color="FFFFFF")

    def sheet(ws, headers, rows):
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.fill, cell.font = head_fill, head_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(list(r))
        ws.freeze_panes = "A2"
        for col in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(width + 3, 40)

    ws = wb.active
    ws.title = "Ishchi"
    keys = u.keys()
    sheet(ws, ["Ma'lumot", "Qiymat"], [
        ("Ism", u["name"]),
        ("Telegram ID", u["id"]),
        ("Bo'lim", dept_name(u["dept_id"])),
        ("Filial", u["office"] if "office" in keys else ""),
        ("Ro'yxatdan o'tgan sana", u["created"] if "created" in keys else ""),
        ("O'chirilgan vaqt", now().strftime("%Y-%m-%d %H:%M")),
    ])
    # ---- Pul hisobi: oylar bo'yicha jamlama + barcha pul yozuvlari SANA bo'yicha ----
    def _dmy(ds):
        return f"{ds[8:10]}.{ds[5:7]}.{ds[:4]}" if ds and len(ds) >= 10 else (ds or "")

    ledger = []   # (sana, vaqt, turi, summa, izoh)
    for r in db.execute("SELECT * FROM pay_ops WHERE user_id=? AND cancelled=0", (wid,)):
        ledger.append((r["date"] or "", (r["created"] or "")[11:16], PAY_KINDS.get(r["kind"], r["kind"]),
                       r["amount"] or 0, r["note"] or ""))
    for r in db.execute("SELECT * FROM manual_fines WHERE user_id=? AND cancelled=0", (wid,)):
        ledger.append((r["date"] or "", (r["created"] or "")[11:16], "Jarima", r["amount"] or 0, r["reason"] or ""))
    for r in db.execute("SELECT * FROM fines WHERE user_id=? AND amount>0", (wid,)):
        ledger.append((r["date"] or "", "", "Jarima", r["amount"] or 0,
                       {"late": "Kech qolgan", "lunch": "Abetdan kech qolgan"}.get(r["kind"], "Ishga kelmagan")))
    ledger.sort(key=lambda x: (x[0], x[1]))

    months = set()
    for q in ("SELECT date FROM attendance WHERE user_id=?", "SELECT date FROM fines WHERE user_id=?",
              "SELECT date FROM manual_fines WHERE user_id=? AND cancelled=0",
              "SELECT date FROM pay_ops WHERE user_id=? AND cancelled=0"):
        for r in db.execute(q, (wid,)):
            if r[0]:
                months.add(r[0][:7])
    cur_ym = now().strftime("%Y-%m")
    for r in db.execute("SELECT month FROM salaries WHERE user_id=?", (wid,)):
        if r["month"] and r["month"] <= cur_ym:
            months.add(r["month"])

    month_rows, tot = [], {"salary": 0, "bonus": 0, "fines": 0, "advance": 0, "net": 0}
    for ym in sorted(months):
        p = pay_summary(wid, ym)
        month_rows.append((p["month"], p["salary"], p["bonus"], p["fines"], p["advance"], p["net"]))
        for k in tot:
            tot[k] += p[k]
    month_rows.append(("JAMI", tot["salary"], tot["bonus"], tot["fines"], tot["advance"], tot["net"]))
    sheet(wb.create_sheet("Oylar bo'yicha"),
          ["Oy", "Oylik", "Mukofot", "Jarimalar", "Avans (olgan pul)", "Qo'lga tegadi"], month_rows)

    ws_l = wb.create_sheet("Pul yozuvlari (sana)")
    sheet(ws_l, ["Sana", "Vaqt", "Turi", "Summa (so'm)", "Izoh"],
          [(_dmy(d), tm, kind, amount, note) for d, tm, kind, amount, note in ledger])
    sums = {"Avans": 0, "Mukofot": 0, "Jarima": 0}
    for _d, _t, kind, amount, _n in ledger:
        if kind in sums:
            sums[kind] += amount
    ws_l.append([])
    for label, key in (("JAMI AVANS (olgan pul)", "Avans"), ("JAMI MUKOFOT", "Mukofot"), ("JAMI JARIMA", "Jarima")):
        ws_l.append(["", "", label, sums[key]])
        ws_l.cell(row=ws_l.max_row, column=3).font = Font(bold=True)
        ws_l.cell(row=ws_l.max_row, column=4).font = Font(bold=True)
    for sh in (wb["Oylar bo'yicha"], ws_l):
        for row in sh.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, (int, float)):
                    c.number_format = "#,##0"
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for row in ws_l.iter_rows(min_row=2):
        if row[2].value == "Avans":
            for c in row:
                c.fill = yellow
    for c in wb["Oylar bo'yicha"][wb["Oylar bo'yicha"].max_row]:
        c.font = Font(bold=True)

    att = db.execute("SELECT * FROM attendance WHERE user_id=? ORDER BY date", (wid,)).fetchall()
    sheet(wb.create_sheet("Davomat"),
          ["Sana", "Keldi", "Ketdi", "Kechikish (daq)", "Kelish masofa (m)", "Ketish masofa (m)",
           "Kelgan filial", "Ketgan filial", "Abetga ketdi", "Abetdan keldi"],
          [(a["date"], a["in_time"], a["out_time"], a["late_min"], a["in_dist"], a["out_dist"],
            a["in_office"], a["out_office"], a["lunch_out"], a["lunch_in"]) for a in att])
    fn = db.execute("SELECT date, kind, amount FROM fines WHERE user_id=? ORDER BY date", (wid,)).fetchall()
    sheet(wb.create_sheet("Avto jarimalar"), ["Sana", "Turi", "Summa"],
          [(f["date"], {"late": "Kechikish", "lunch": "Abetdan kech"}.get(f["kind"], "Kelmagan"), f["amount"]) for f in fn])
    mf = db.execute("SELECT * FROM manual_fines WHERE user_id=? ORDER BY date, id", (wid,)).fetchall()
    sheet(wb.create_sheet("Qo'lda jarimalar"), ["Sana", "Summa", "Sabab", "Bekor qilingan", "Yozilgan vaqt"],
          [(g["date"], g["amount"], g["reason"], "Ha" if g["cancelled"] else "Yo'q", g["created"]) for g in mf])
    lv = db.execute("SELECT * FROM leave_requests WHERE user_id=? ORDER BY date, id", (wid,)).fetchall()
    st_names = {"approved": "Tasdiqlangan", "rejected": "Rad etilgan", "pending": "Kutilmoqda"}
    sheet(wb.create_sheet("Ruxsatlar"), ["Sana", "Sabab", "Holat", "So'ralgan vaqt"],
          [(r["date"], r["reason"], st_names.get(r["status"], r["status"]), r["created"]) for r in lv])
    sheet(wb.create_sheet("Oylik"), ["Qaysi oydan", "Oylik"],
          [(r["month"], r["amount"]) for r in
           db.execute("SELECT * FROM salaries WHERE user_id=? ORDER BY month", (wid,))])
    sheet(wb.create_sheet("Mukofot va avans"), ["Sana", "Turi", "Summa", "Izoh", "Bekor qilingan"],
          [(r["date"], PAY_KINDS.get(r["kind"], r["kind"]), r["amount"], r["note"], "Ha" if r["cancelled"] else "Yo'q")
           for r in db.execute("SELECT * FROM pay_ops WHERE user_id=? ORDER BY date, id", (wid,))])
    _no_formulas(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


async def purge_worker(wid: int, admin_id: int):
    """Avval Excel faylni adminga yuboradi, keyin ishchini bazadan butunlay o'chiradi.
    Qaytaradi: (ok, xabar)."""
    u = db.execute("SELECT * FROM users WHERE id=?", (wid,)).fetchone()
    if not u:
        return False, "Ishchi topilmadi."
    try:
        data = build_worker_archive(wid)
        safe = re.sub(r"[^\w\-]+", "_", u["name"] or str(wid))
        await bot.send_document(
            admin_id, BufferedInputFile(data, filename=f"ishchi_{safe}_{wid}.xlsx"),
            caption=f"🗑 {u['name']} o'chirildi. Uning barcha ma'lumotlari shu faylda.")
    except Exception as e:
        logging.warning("Ishchi arxivi yuborilmadi: %s", e)
        return False, "Excel faylni yuborib bo'lmadi, shuning uchun ishchi o'chirilmadi. Qayta urinib ko'ring."
    for q in ("DELETE FROM attendance WHERE user_id=?", "DELETE FROM fines WHERE user_id=?",
              "DELETE FROM manual_fines WHERE user_id=?", "DELETE FROM leave_requests WHERE user_id=?",
              "DELETE FROM salaries WHERE user_id=?", "DELETE FROM pay_ops WHERE user_id=?",
              "DELETE FROM users WHERE id=?"):
        db.execute(q, (wid,))
    db.commit()
    audit(admin_id, "worker_delete", wid, u["name"])
    return True, f"🗑 {u['name']} butunlay o'chirildi."


@dp.message(Command("ishchi_ochir"))
@need_super
async def worker_del(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /ishchi_ochir ISHCHI_ID")
        return
    ok, msg = await purge_worker(int(p[1]), m.from_user.id)
    await m.answer(msg)


# ------------------- ADMIN: QO'LDA JARIMA VA ALOHIDA ISH VAQTI -------------------
class Adm(StatesGroup):
    fine_amount = State()
    fine_reason = State()
    fine_confirm = State()
    sched_time = State()


PICK_PAGE = 8


def worker_picker(scope, action, page=0):
    users = users_in_scope(scope)
    pages = max(1, (len(users) + PICK_PAGE - 1) // PICK_PAGE)
    page = min(max(page, 0), pages - 1)
    rows = [[InlineKeyboardButton(text=u["name"], callback_data=f"pk:{action}:{u['id']}")]
            for u in users[page * PICK_PAGE:(page + 1) * PICK_PAGE]]
    if pages > 1:
        nav = []
        if page > 0:
            nav.append(InlineKeyboardButton(text="◀️", callback_data=f"pg:{action}:{page - 1}"))
        nav.append(InlineKeyboardButton(text=f"{page + 1}/{pages}", callback_data=f"pg:{action}:{page}"))
        if page < pages - 1:
            nav.append(InlineKeyboardButton(text="▶️", callback_data=f"pg:{action}:{page + 1}"))
        rows.append(nav)
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def edit_or_send(c: CallbackQuery, text: str):
    try:
        await c.message.edit_text(text)
    except Exception:
        await bot.send_message(c.from_user.id, text)


@dp.message(Command("bekor"))
async def cancel_cmd(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=main_menu(m.from_user.id) if get_user(m.from_user.id) else None)


@dp.callback_query(F.data.regexp(r"^pg:(fine|sched):\d+$"))
async def picker_page(c: CallbackQuery):
    scope = admin_scope(c.from_user.id)
    if scope is None:
        await c.answer("Faqat adminlar uchun.", show_alert=True)
        return
    _, action, page = c.data.split(":")
    try:
        await c.message.edit_reply_markup(reply_markup=worker_picker(scope, action, int(page)))
    except Exception:
        pass
    await c.answer()


@dp.callback_query(F.data.regexp(r"^pk:(fine|sched):\d+$"))
async def picker_choose(c: CallbackQuery, state: FSMContext):
    scope = admin_scope(c.from_user.id)
    _, action, uid_s = c.data.split(":")
    u = get_user(int(uid_s))
    if scope is None or not u or not can_manage(scope, u):
        await c.answer("Ishchi topilmadi yoki ruxsat yo'q.", show_alert=True)
        return
    await c.answer()
    await state.clear()
    await state.update_data(uid=u["id"])
    if action == "fine":
        await state.set_state(Adm.fine_amount)
        await bot.send_message(c.from_user.id, f"💸 {u['name']} uchun jarima.\n\n"
                                               "Summani yozing (so'mda), masalan: 50000\n\nBekor qilish: /bekor")
    else:
        await state.set_state(Adm.sched_time)
        await bot.send_message(c.from_user.id, f"🕒 {u['name']} — hozirgi ish vaqti: {schedule_text(u)}\n\n"
                                               "Yangi ish vaqtini yozing, masalan: 10:00-19:00\n"
                                               "Umumiy vaqtga qaytarish uchun: umumiy\n\nBekor qilish: /bekor")


# ---- jarima
async def ask_fine_confirm(admin_id, state: FSMContext, u, amount, reason):
    await state.set_state(Adm.fine_confirm)
    await state.update_data(uid=u["id"], amount=amount, reason=reason)
    kb = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Yuborish", callback_data="fc:ok"),
        InlineKeyboardButton(text="❌ Bekor qilish", callback_data="fc:no")]])
    await bot.send_message(admin_id, f"💸 Jarimani tasdiqlang\n\n👤 {u['name']}\n💰 Summa: {money(amount)}\n"
                                     f"📝 Sabab: {reason}\n\nTasdiqlaysizmi?",
                           reply_markup=kb)


@dp.message(F.text == "➕ Jarima yozish")
@dp.message(Command("jarima"))
async def fine_cmd(m: Message, state: FSMContext):
    scope = admin_scope(m.from_user.id)
    if scope is None:
        await m.answer("⛔ Bu buyruq faqat adminlar uchun.")
        return
    parts = (m.text or "").split(maxsplit=3) if (m.text or "").startswith("/") else ["/jarima"]
    if len(parts) == 1:
        await state.clear()
        if not users_in_scope(scope):
            await m.answer("Ishchilar yo'q.")
            return
        await m.answer("💸 Jarima yozish. Ishchini tanlang:", reply_markup=worker_picker(scope, "fine"))
        return
    u = get_user(int(parts[1])) if parts[1].isdigit() else None
    amount = parse_amount(parts[2]) if len(parts) > 2 else None
    reason = parts[3].strip() if len(parts) > 3 else ""
    if not u or not can_manage(scope, u) or amount is None or not (3 <= len(reason) <= 300):
        await m.answer("Format: /jarima ISHCHI_ID SUMMA sabab\n"
                       "Masalan: /jarima 123456789 50000 Bejik taqmagan\n\n"
                       "Yoki shunchaki /jarima deb yozib, ishchini tugmadan tanlang.\n"
                       f"(Summa 1 dan {money(MAX_MANUAL_FINE)} gacha, sabab 3–300 belgi)")
        return
    await ask_fine_confirm(m.from_user.id, state, u, amount, reason)


@dp.message(Adm.fine_amount, F.text, ~F.text.startswith("/"))
async def fine_amount_step(m: Message, state: FSMContext):
    amount = parse_amount(m.text)
    if amount is None:
        await m.answer(f"❌ Summani raqam bilan yozing, masalan: 50000 (eng ko'pi {money(MAX_MANUAL_FINE)})")
        return
    await state.update_data(amount=amount)
    await state.set_state(Adm.fine_reason)
    await m.answer("✍️ Jarima sababini yozing (masalan: Bejik taqmagan).\n\nBekor qilish: /bekor")


@dp.message(Adm.fine_reason, F.text, ~F.text.startswith("/"))
async def fine_reason_step(m: Message, state: FSMContext):
    reason = m.text.strip()
    if not (3 <= len(reason) <= 300):
        await m.answer("❌ Sabab 3 tadan 300 tagacha belgi bo'lsin.")
        return
    data = await state.get_data()
    u = get_user(data.get("uid"))
    scope = admin_scope(m.from_user.id)
    if not u or scope is None or not can_manage(scope, u):
        await state.clear()
        await m.answer("Ishchi topilmadi yoki ruxsat yo'q.")
        return
    await ask_fine_confirm(m.from_user.id, state, u, data["amount"], reason)


@dp.callback_query(Adm.fine_confirm, F.data.in_({"fc:ok", "fc:no"}))
async def fine_confirm_step(c: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await state.clear()
    await c.answer()
    scope = admin_scope(c.from_user.id)
    if c.data == "fc:no" or scope is None:
        await edit_or_send(c, "❌ Jarima yozilmadi (bekor qilindi).")
        return
    u = get_user(data.get("uid"))
    if not u or not can_manage(scope, u):
        await edit_or_send(c, "❌ Ishchi topilmadi yoki ruxsat yo'q.")
        return
    t = now()
    cur = db.execute("INSERT INTO manual_fines(user_id,date,amount,reason,by_admin,created) VALUES(?,?,?,?,?,?)",
                     (u["id"], t.strftime("%Y-%m-%d"), data["amount"], data["reason"], c.from_user.id,
                      t.strftime("%Y-%m-%d %H:%M:%S")))
    db.commit()
    fid = cur.lastrowid
    audit(c.from_user.id, "fine_add", u["id"], f"#{fid} {money(data['amount'])} — {data['reason']}")
    await edit_or_send(c, f"✅ Jarima #{fid} yozildi: {u['name']} — {money(data['amount'])} ({data['reason']}).")


@dp.message(Command("qolda_jarimalar"))
@need_admin
async def manual_fines_cmd(m: Message, scope):
    parts = (m.text or "").split()
    month = parts[1] if len(parts) > 1 else now().strftime("%Y-%m")
    try:
        datetime.strptime(month, "%Y-%m")
    except ValueError:
        await m.answer("Format: /qolda_jarimalar 2026-10")
        return
    rows = db.execute("""SELECT g.*, u.name FROM manual_fines g JOIN users u ON u.id=g.user_id
        WHERE g.date LIKE :m AND (:d IS NULL OR u.dept_id=:d) ORDER BY g.date, g.id""",
                      {"m": month + "%", "d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer(f"{month} oyida qo'lda yozilgan jarima yo'q.")
        return
    total = sum(r["amount"] for r in rows if not r["cancelled"])
    lines = [f"#{r['id']} · {r['date'][8:]}.{r['date'][5:7]} · {esc(r['name'])} — {money(r['amount'])} — "
             f"{esc(r['reason'])}" + (" ❌ bekor qilingan" if r["cancelled"] else "") for r in rows]
    await send_long(m.from_user.id, f"📝 <b>{month}: qo'lda yozilgan jarimalar</b>\n\n" + "\n".join(lines) +
                    f"\n\n<b>Jami: {money(total)}</b>\n\nBekor qilish: /jarima_bekor RAQAM")


@dp.message(Command("jarima_bekor"))
@need_admin
async def manual_fine_cancel(m: Message, scope):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /jarima_bekor RAQAM\n(Raqamlarni /qolda_jarimalar da ko'rasiz)")
        return
    g = db.execute("SELECT g.*, u.name, u.dept_id FROM manual_fines g JOIN users u ON u.id=g.user_id "
                   "WHERE g.id=?", (int(p[1]),)).fetchone()
    if not g or not (scope == "ALL" or g["dept_id"] == scope):
        await m.answer("Bunday jarima topilmadi.")
        return
    if g["cancelled"]:
        await m.answer("Bu jarima allaqachon bekor qilingan.")
        return
    db.execute("UPDATE manual_fines SET cancelled=1 WHERE id=?", (g["id"],))
    db.commit()
    audit(m.from_user.id, "fine_manual_cancel", g["user_id"], f"#{g['id']} {money(g['amount'])} — {g['reason']}")
    await m.answer(f"✅ Jarima #{g['id']} bekor qilindi: {g['name']} — {money(g['amount'])}.")


# ---- alohida ish vaqti
async def apply_schedule(admin_id, u, text) -> bool:
    t = (text or "").strip().lower()
    if t in ("umumiy", "standart", "default", "reset"):
        db.execute("UPDATE users SET work_start=NULL, work_end=NULL WHERE id=?", (u["id"],))
        db.commit()
        done = f"✅ {u['name']}: umumiy ish vaqti ({WORK_START:%H:%M}–{WORK_END:%H:%M})."
        note = f"🕒 Ish vaqtingiz umumiy vaqtga qaytarildi: {WORK_START:%H:%M}–{WORK_END:%H:%M}."
    else:
        sch = parse_schedule(text)
        if not sch:
            await bot.send_message(admin_id, "❌ Format: 10:00-19:00 (boshlanish tugashdan oldin bo'lsin).\n"
                                             "Umumiy vaqtga qaytarish uchun: umumiy")
            return False
        s, e = sch
        db.execute("UPDATE users SET work_start=?, work_end=? WHERE id=?",
                   (s.strftime("%H:%M"), e.strftime("%H:%M"), u["id"]))
        db.commit()
        done = f"✅ {u['name']}: ish vaqti {s:%H:%M}–{e:%H:%M} qilib belgilandi."
        note = f"🕒 Sizning ish vaqtingiz o'zgartirildi: {s:%H:%M}–{e:%H:%M}."
    audit(admin_id, "schedule", u["id"], done)
    try:
        await bot.send_message(u["id"], note)
    except Exception:
        done += "\n⚠️ Ishchiga xabar yetib bormadi."
    await bot.send_message(admin_id, done)
    return True


@dp.message(Command("ish_vaqti"))
async def schedule_cmd(m: Message, state: FSMContext):
    scope = admin_scope(m.from_user.id)
    if scope is None:
        await m.answer("⛔ Bu buyruq faqat adminlar uchun.")
        return
    parts = (m.text or "").split(maxsplit=2)
    if len(parts) == 1:
        await state.clear()
        if not users_in_scope(scope):
            await m.answer("Ishchilar yo'q.")
            return
        await m.answer("🕒 Ish vaqti. Ishchini tanlang:", reply_markup=worker_picker(scope, "sched"))
        return
    u = get_user(int(parts[1])) if parts[1].isdigit() else None
    if not u or not can_manage(scope, u):
        await m.answer("Format: /ish_vaqti ISHCHI_ID 10:00-19:00\n"
                       "Umumiy vaqtga qaytarish: /ish_vaqti ISHCHI_ID umumiy\n"
                       "Yoki shunchaki /ish_vaqti deb yozib, ishchini tugmadan tanlang.")
        return
    if len(parts) == 2:
        custom = "alohida" if (u["work_start"] and u["work_end"]) else "umumiy"
        await m.answer(f"🕒 {u['name']}: {schedule_text(u)} ({custom})")
        return
    await apply_schedule(m.from_user.id, u, parts[2])


@dp.message(Adm.sched_time, F.text, ~F.text.startswith("/"))
async def schedule_step(m: Message, state: FSMContext):
    data = await state.get_data()
    u = get_user(data.get("uid"))
    scope = admin_scope(m.from_user.id)
    if not u or scope is None or not can_manage(scope, u):
        await state.clear()
        await m.answer("Ishchi topilmadi yoki ruxsat yo'q.")
        return
    if await apply_schedule(m.from_user.id, u, m.text):
        await state.clear()


# ------------------------------- OPEN APP (MINI APP) -------------------------------
WEBAPP_HTML = r"""<!DOCTYPE html>
<html lang="uz"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Davomat</title>
<style>
:root{color-scheme:light;--bg:#fbf9f4;--tx:#15171c;--hint:#6b7280;--card:#f3efe6;--btn:#a9791c;--btx:#ffffff;
--red:#e5484d;--grn:#2da44e;--org:#b8860b;--gold1:#d4af5a;--gold2:#a87b1a;--dark:#15171c}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{background:#fbf9f4}body{margin:0;background:var(--bg);color:var(--tx);font:15px/1.35 -apple-system,Roboto,Arial,sans-serif;padding-bottom:30px}
.top{position:sticky;top:0;z-index:5;background:var(--bg);padding:8px 10px 6px;border-bottom:1px solid var(--card)}
.tabs,.periods{display:flex;gap:6px;overflow-x:auto;scrollbar-width:none}
.tabs::-webkit-scrollbar,.periods::-webkit-scrollbar{display:none}
.tab{flex:0 0 auto;padding:8px 13px;border-radius:18px;background:var(--card);font-weight:600;white-space:nowrap;cursor:pointer}
.tab.on{background:var(--btn);color:var(--btx)}
.tab small{opacity:.8;font-weight:500;margin-left:3px}
.periods{margin-top:7px}
.gears{display:flex;gap:6px}.gears .gear{flex:1}
.gear{margin-top:7px;width:100%;border:1px solid var(--card);background:var(--card);border-radius:10px;padding:8px;font-size:14px;font-weight:600;color:inherit}
.chip{flex:0 0 auto;padding:5px 11px;border-radius:14px;border:1px solid var(--card);color:var(--hint);font-size:13px;cursor:pointer}
.chip.on{border-color:var(--btn);color:var(--btn);font-weight:600}
.search{width:100%;margin-top:7px;padding:8px 11px;border-radius:10px;border:1px solid var(--card);background:var(--card);color:var(--tx);font-size:16px;outline:none}
.sum{display:grid;grid-template-columns:repeat(3,1fr);gap:7px;padding:10px}
.sc{background:var(--card);border-radius:12px;padding:9px 8px;text-align:center}
.sc b{display:block;font-size:15px;margin-bottom:2px}.sc span{font-size:11.5px;color:var(--hint)}
.sc.red b{color:var(--red)}.sc.org b{color:var(--org)}
.bh{display:flex;justify-content:space-between;align-items:baseline;padding:12px 12px 4px;font-weight:700;font-size:15px}
.bh span{font-weight:500;font-size:12.5px;color:var(--hint)}
.w{background:var(--card);border-radius:13px;margin:6px 10px;padding:10px 12px}
.r1{display:flex;justify-content:space-between;gap:8px;align-items:flex-start}
.nm{font-weight:650;word-break:break-word}.dp{font-size:12px;color:var(--hint)}
.tot{font-weight:700;white-space:nowrap}.tot.z{color:var(--grn)}.tot.f{color:var(--red)}
.sts{display:flex;flex-wrap:wrap;gap:6px}.sts .st{margin-top:5px}
.st{display:inline-block;font-size:11.5px;font-weight:600;padding:2px 8px;border-radius:9px;margin-top:5px}
.st.ok{background:#2da44e22;color:var(--grn)}.st.late{background:#e5484d22;color:var(--red)}
.st.abs{background:#e5484d22;color:var(--red)}.st.wait,.st.off,.st.leave{background:#8884;color:var(--hint)}
.r2{display:flex;flex-wrap:wrap;gap:4px 12px;margin-top:6px;font-size:13px;color:var(--hint)}
.r2 b{color:var(--tx);font-weight:600}
.wrap{position:relative;margin:6px 10px;border-radius:13px;overflow:hidden;background:#e5484d}
.wrap .w{margin:0;position:relative;transition:transform .2s;touch-action:pan-y;user-select:none;-webkit-user-select:none;cursor:pointer}
.wrap.open .w{transform:translateX(-104px)}
.delbtn{position:absolute;right:0;top:0;bottom:0;width:104px;border:0;background:#e5484d;color:#fff;font-weight:700;font-size:15px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;cursor:pointer}
.delbtn i{font-style:normal;font-size:24px}
.hint{font-size:13px;color:var(--hint);padding:0 14px 2px;line-height:1.4}
.ov{position:fixed;top:0;left:0;right:0;bottom:0;background:#0006;display:none;align-items:flex-end;justify-content:center;z-index:20}
.ov.on{display:flex}
.sheet{background:#fff;width:100%;max-width:520px;border-radius:22px 22px 0 0;padding:20px 16px calc(26px + env(safe-area-inset-bottom,0px));max-height:92vh;max-height:92dvh;overflow:auto;overscroll-behavior:contain;-webkit-overflow-scrolling:touch}
.sheet h3{margin:0 0 6px;font-size:20px}.sheet p{margin:0 0 12px;color:var(--hint);font-size:15.5px;line-height:1.4}
.sheet label{display:block;margin-top:12px;font-weight:600;font-size:15px}
.bt{display:block;width:100%;min-height:54px;border:0;border-radius:14px;font-size:17.5px;font-weight:650;margin-top:10px;cursor:pointer;background:var(--card);color:var(--tx)}
.bt.red{background:var(--red);color:#fff}.bt.blue{background:var(--btn);color:#fff}.bt:disabled{opacity:.5}
.inp{width:100%;min-height:52px;font-size:18px;padding:10px 12px;border:1px solid #d1d5db;border-radius:12px;margin-top:6px;background:#fff;color:var(--tx);outline:none}
.amts{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}
.amts span{padding:10px 14px;border-radius:12px;background:var(--card);font-weight:600;font-size:15px;cursor:pointer}
.sec{font-weight:700;font-size:16.5px;margin:20px 0 4px}
.sheet .sum{padding:8px 0 4px}
.day{display:flex;justify-content:space-between;gap:10px;padding:10px 0;border-bottom:1px solid var(--card);font-size:15px}
.day b{white-space:nowrap}.day .dd{color:var(--hint);margin-right:6px}
.trow{display:flex;gap:10px;align-items:center;margin-top:4px}.trow .inp{flex:1;text-align:center}
.sub{font-size:13.5px;color:var(--hint);margin-top:4px}
.toast{position:fixed;left:50%;bottom:30px;transform:translateX(-50%);background:#111827;color:#fff;padding:13px 20px;border-radius:14px;z-index:30;font-size:16px;display:none;max-width:90%;text-align:center}
.empty,.err{text-align:center;color:var(--hint);padding:40px 20px}.err{color:var(--red)}
.upd{text-align:center;font-size:11.5px;color:var(--hint);padding:12px}

body{padding-bottom:calc(104px + env(safe-area-inset-bottom,0px))}
.nav{position:fixed;left:50%;transform:translateX(-50%);bottom:calc(14px + env(safe-area-inset-bottom,0px));z-index:15;display:flex;gap:4px;padding:6px;width:min(92%,380px);
border-radius:32px;background:rgba(255,255,255,.72);-webkit-backdrop-filter:blur(18px) saturate(1.6);backdrop-filter:blur(18px) saturate(1.6);
border:1px solid rgba(17,24,39,.10);box-shadow:0 8px 28px rgba(17,24,39,.16),inset 0 1px 0 rgba(255,255,255,.9)}
.nb{flex:1;border:0;background:none;display:flex;flex-direction:column;align-items:center;gap:3px;padding:9px 6px 8px;border-radius:26px;color:#4b5563;
font:600 12.5px -apple-system,Roboto,Arial,sans-serif;cursor:pointer;transition:background .2s,color .2s}
.nb svg{width:26px;height:26px;stroke:currentColor;fill:none;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round}
.nb.on{color:var(--org);background:rgba(240,140,0,.12);box-shadow:inset 0 0 0 1px rgba(240,140,0,.38)}
.toast{bottom:112px}
.abs{display:flex;flex-wrap:wrap;gap:8px;padding:8px 12px 0}
.ab{padding:9px 14px;border-radius:18px;background:var(--card);font-weight:600;cursor:pointer;border:1px solid transparent}
.ab small{opacity:.7;font-weight:500;margin-left:5px}
.ab.on{border-color:var(--org);background:rgba(240,140,0,.10);color:#b86e00}
.setl{padding:6px 12px 0}
.setb{display:flex;align-items:center;gap:14px;width:100%;margin-top:10px;padding:16px 14px;border:0;border-radius:16px;background:var(--card);color:var(--tx);text-align:left;cursor:pointer;font:inherit}
.setb i{font-style:normal;font-size:28px}.setb span{flex:1}.setb b{display:block;font-size:17px}
.setb small{display:block;margin-top:3px;font-size:13.5px;color:var(--hint)}.setb em{font-style:normal;font-size:26px;color:var(--hint)}
.sch{flex:0 0 auto;padding:5px 11px;border-radius:14px;border:1px solid var(--card);color:var(--hint);font-size:13px;cursor:pointer}
.sch.on{border-color:var(--btn);color:var(--btn);font-weight:600}
.st-row{display:flex;align-items:center;gap:10px}
.st-rk{width:34px;text-align:center;font-size:22px;font-weight:700;color:var(--hint)}
.st-in{flex:1;min-width:0}.st-in b{display:block;font-size:16px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.st-in small{color:var(--hint);font-size:12.5px}
.st-bar{height:6px;border-radius:3px;background:#e5e7eb;margin-top:6px;overflow:hidden}.st-bar i{display:block;height:100%;background:var(--org);border-radius:3px}
.st-v{text-align:right}.st-v b{display:block;font-size:15px;color:var(--red)}.st-v small{font-size:12px;color:var(--hint)}
.annf{padding:6px 12px 0}.annf label{display:block;margin-top:12px;font-weight:600;font-size:15px}
.ta{min-height:140px;resize:vertical;font-family:inherit;font-size:16px;line-height:1.4}
#annh .w .r2 span{white-space:pre-line;word-break:break-word}

/* ===== BOSH SAHIFA (dashboard) ===== */
#homev{padding:14px 14px 0}
.hd{display:flex;align-items:center;gap:12px}
.logo{width:48px;height:48px;border-radius:50%;background:radial-gradient(circle at 30% 25%,#2a2d35,#0f1115);display:flex;align-items:center;justify-content:center;box-shadow:0 4px 12px rgba(0,0,0,.25)}
.logo svg{width:26px;height:26px;fill:var(--gold1)}
.hd .tt{flex:1}.hd .tt b{display:block;font-size:20px;letter-spacing:.2px}.hd .tt span{color:var(--hint);font-size:14px}
.gbtn{width:44px;height:44px;border:0;border-radius:14px;background:#fff;box-shadow:0 3px 10px rgba(0,0,0,.10);display:flex;align-items:center;justify-content:center;cursor:pointer}
.gbtn svg{width:22px;height:22px;stroke:#2a2d35;fill:none;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
.hero{position:relative;overflow:hidden;margin-top:14px;border-radius:22px;padding:22px 18px;min-height:118px;color:#fff;
background:linear-gradient(115deg,#15171c 0%,#1d2027 55%,#2b2f38 100%);box-shadow:0 8px 22px rgba(0,0,0,.22)}
.hero:before{content:"";position:absolute;right:-40px;top:-30px;width:210px;height:210px;border-radius:50%;
background:radial-gradient(circle,rgba(212,175,90,.30),rgba(212,175,90,0) 68%)}
.hero:after{content:"";position:absolute;right:0;top:0;bottom:0;width:46%;
background:repeating-linear-gradient(90deg,rgba(255,255,255,.05) 0 2px,transparent 2px 26px),linear-gradient(0deg,rgba(212,175,90,.10),transparent);
-webkit-mask-image:linear-gradient(90deg,transparent,#000 45%);mask-image:linear-gradient(90deg,transparent,#000 45%)}
.hero small{display:block;color:#cfd2d8;font-size:15px;position:relative;z-index:1}
.hero b{display:block;font-size:22px;margin:2px 0 10px;position:relative;z-index:1;word-break:break-word;max-width:75%}
.badge{position:relative;z-index:1;display:inline-flex;align-items:center;gap:6px;padding:6px 12px;border-radius:12px;font-size:14px;font-weight:600;color:#2a1e00;
background:linear-gradient(180deg,#e2c477,#b98d2b)}
.badge svg{width:16px;height:16px;fill:#2a1e00}
.kp{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-top:14px}
.kc{background:#fff;border-radius:20px;padding:14px 6px 12px;text-align:center;box-shadow:0 4px 14px rgba(0,0,0,.07)}
.kc i{width:44px;height:44px;border-radius:50%;display:flex;align-items:center;justify-content:center;margin:0 auto 6px;font-style:normal;font-size:22px}
.kc i svg{width:24px;height:24px}
.kc b{display:block;font-size:30px;line-height:1.1}.kc span{font-size:13.5px;color:var(--hint)}
.kc.a i{background:#e4eefc}.kc.b i{background:#e1f5e8}.kc.c i{background:#fde6e6}
.pc{display:flex;align-items:center;gap:16px;margin-top:14px;background:#fff;border-radius:22px;padding:16px;box-shadow:0 4px 14px rgba(0,0,0,.07)}
.ring{position:relative;width:104px;height:104px;flex:0 0 auto}
.ring svg{width:104px;height:104px;transform:rotate(-90deg)}
.ring .bgc{stroke:#e3f1e7}.ring .fgc{stroke:#1f9d55;transition:stroke-dashoffset .6s}
.ring b{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;font-size:25px}
.pc .pi{flex:1;border-left:1px solid #e5e7eb;padding-left:16px}
.pc .pi b{display:block;font-size:20px}.pc .pi span{display:block;color:var(--hint);font-size:14px;margin-top:2px}
.pc .pi em{display:block;font-style:normal;font-size:13.5px;margin-top:8px;color:#1f7a45;font-weight:600;line-height:1.5}
.gold{display:flex;align-items:center;gap:12px;width:100%;margin-top:14px;border:0;border-radius:18px;padding:18px 18px;color:#fff;font:700 18px -apple-system,Roboto,Arial,sans-serif;
background:linear-gradient(180deg,#d8b45f,#a87b1a);box-shadow:0 6px 16px rgba(168,123,26,.40);cursor:pointer;text-align:left}
.gold span{flex:1;text-align:center}.gold svg{width:28px;height:28px;stroke:#fff;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.tiles{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:14px}
.tl{display:flex;align-items:center;gap:10px;background:#fff;border:0;border-radius:18px;padding:12px;box-shadow:0 4px 14px rgba(0,0,0,.07);cursor:pointer;text-align:left;font:inherit;color:var(--tx)}
.tl .ic{flex:0 0 auto;width:46px;height:46px;border-radius:50%;background:#f7edd6;display:flex;align-items:center;justify-content:center}
.tl .ic svg{width:24px;height:24px;stroke:#3a2a05;fill:none;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round}
.tl span{flex:1;font-weight:600;font-size:15px;line-height:1.25}.tl em{font-style:normal;color:#9aa0a6;font-size:22px}
.ah{display:flex;align-items:center;justify-content:space-between;margin:20px 2px 8px;font-weight:700;font-size:18px}
.ah a{color:var(--org);font-size:15px;font-weight:600;cursor:pointer}
.act{background:#fff;border-radius:20px;padding:4px 14px;box-shadow:0 4px 14px rgba(0,0,0,.07)}
.ar{display:flex;align-items:center;gap:12px;padding:11px 0;border-bottom:1px solid #eee}.ar:last-child{border:0}
.av{flex:0 0 auto;width:44px;height:44px;border-radius:50%;display:flex;align-items:center;justify-content:center;color:#fff;font-weight:700;font-size:15px}
.ar .an{flex:1;min-width:0;font-weight:600;font-size:16px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pill{flex:0 0 auto;padding:5px 12px;border-radius:14px;font-size:13.5px;font-weight:600}
.pill.in{background:#e1f5e8;color:#1f7a45}.pill.late{background:#fff1d6;color:#a35f00}.pill.out{background:#eceef1;color:#4b5563}
.ar .tm{flex:0 0 auto;width:48px;text-align:right;color:var(--hint);font-size:14px}
.okb{display:flex;align-items:center;gap:12px;margin-top:16px;border-radius:20px;padding:14px;background:linear-gradient(90deg,#dff3e6,#eaf7ee);color:#14391f;font-weight:600;font-size:14.5px}
.okb .mg{flex:0 0 auto;width:42px;height:42px;border-radius:50%;background:#fff;display:flex;align-items:center;justify-content:center}
.okb .mg svg{width:22px;height:22px;stroke:#1f9d55;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.okb span{flex:1}.okb .ck{flex:0 0 auto;width:30px;height:30px;border-radius:50%;background:#1f9d55;display:flex;align-items:center;justify-content:center}
.okb .ck svg{width:18px;height:18px;stroke:#fff;fill:none;stroke-width:3;stroke-linecap:round;stroke-linejoin:round}
.nav{width:min(94%,430px)!important}.nb{font-size:11px!important;padding:9px 2px 8px!important}.nb svg{width:24px!important;height:24px!important}
.w{box-shadow:0 2px 8px rgba(0,0,0,.05)}
/* ===== Ishchi oynasi (profil) ===== */
.sheet{background:#fff}
.bk{display:flex;align-items:center;margin:-8px -6px 6px}
.bkb{border:0;background:none;font-size:34px;line-height:1;padding:2px 12px 6px;color:#15171c;cursor:pointer}
.bt{background:#f4f3ef;border:1px solid #e7e3d8;box-shadow:0 3px 9px rgba(0,0,0,.07);color:var(--tx)}
.bt.blue{background:linear-gradient(180deg,#dbb862,#a87b1a);border-color:#b98d2b;color:#fff;box-shadow:0 6px 16px rgba(168,123,26,.38),inset 0 1px 0 rgba(255,255,255,.35);text-shadow:0 1px 1px rgba(90,60,0,.25)}
.bt.red{background:linear-gradient(180deg,#ee6a6e,#d93b40);border-color:#d33;color:#fff;box-shadow:0 6px 16px rgba(217,59,64,.32)}
.bt.nxt{display:flex;align-items:center;justify-content:space-between;padding:0 18px;text-align:left}
.bt.nxt em{font-style:normal;font-size:26px;color:#9aa0a6}
.sheet .sc{border:1px solid #e3e6ea;background:#f1f3f6;padding:12px 6px}
.sheet .sc.red{background:#fde8e8;border-color:#f3b4b4}
.sheet .sc.org{background:#fff3dc;border-color:#efd199}
.sheet .sc.org b{color:#b8821a}
.sheet .inp[type=time]{text-align:center;box-shadow:0 2px 6px rgba(0,0,0,.05)}
.sheet .inp[type=time]#te{background:#fff8e8;border-color:#e9cf93}
.sheet .sec{margin-top:22px}
/* 4 ta karta */
.kp{grid-template-columns:repeat(4,1fr)!important;gap:8px!important}
.kc{padding:12px 2px 9px!important;cursor:pointer;transition:transform .12s}
.kc:active{transform:scale(.96)}
.kc i{width:38px!important;height:38px!important}.kc i svg{width:21px!important;height:21px!important}
.kc b{font-size:26px!important}
.kc span{display:block;font-size:11.5px!important;line-height:1.2;min-height:28px;padding:0 2px}
.kc.d i{background:#fff1d6}
.pill.abs{background:#fde6e6;color:#c0262b}
</style></head><body>
<div id="homev"><div class="empty">Yuklanmoqda…</div></div>
<div id="main" style="display:none">
<div class="top">
  <div class="tabs" id="tabs"></div>
  <div class="periods" id="periods"></div>
  <input class="search" id="q" placeholder="🔎 Ishchi ismi bo'yicha qidirish">
</div>
<div id="app"><div class="empty">Yuklanmoqda…</div></div>
</div>
<div id="annv" style="display:none"></div>
<div id="stv" style="display:none"></div>
<div id="setv" style="display:none">
  <div class="bh">⚙️ Sozlamalar<span></span></div>
  <div class="hint">Jarima summalari, bayram kunlari va navbatchilikni shu yerdan o'zgartirasiz.</div>
  <div class="setl">
    <button class="setb" id="gear"><i>💸</i><span><b>Jarima summalari</b><small id="setf">…</small></span><em>›</em></button>
    <button class="setb" id="hol"><i>📅</i><span><b>Bayram kunlari</b><small id="seth">…</small></span><em>›</em></button>
    <button class="setb" id="lun"><i>🍽</i><span><b>Abet vaqti</b><small id="setl2">…</small></span><em>›</em></button>
    <button class="setb" id="bon"><i>⏳</i><span><b>Bonus vaqt</b><small id="setbn">…</small></span><em>›</em></button>
    <button class="setb" id="dut"><i>🛡</i><span><b>Navbatchilik</b><small id="setd">…</small></span><em>›</em></button>
  </div>
</div>
<nav class="nav">
  <button class="nb on" data-v="home"><svg viewBox="0 0 24 24"><path d="M3 11l9-8 9 8v10a1 1 0 0 1-1 1h-5v-7H9v7H4a1 1 0 0 1-1-1z"/></svg>Bosh sahifa</button>
  <button class="nb" data-v="main"><svg viewBox="0 0 24 24"><circle cx="9" cy="8" r="3.2"/><path d="M3 20v-1a5 5 0 0 1 5-5h2a5 5 0 0 1 5 5v1"/><path d="M16 5.2a3.2 3.2 0 0 1 0 5.6M18.5 14.3A5 5 0 0 1 21 19v1"/></svg>Xodimlar</button>
  <button class="nb" data-v="ann"><svg viewBox="0 0 24 24"><path d="M3 11v2a1 1 0 0 0 1 1h2l5 4V6L6 10H4a1 1 0 0 0-1 1z"/><path d="M15 9a4 4 0 0 1 0 6"/><path d="M18 6.5a8 8 0 0 1 0 11"/></svg>E'lonlar</button>
  <button class="nb" data-v="st"><svg viewBox="0 0 24 24"><path d="M5 21V11M12 21V4M19 21v-7"/></svg>Statistika</button>
  <button class="nb" data-v="set"><svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>Sozlamalar</button>
</nav>
<div class="ov" id="ov"><div class="sheet" id="sheet"></div></div>
<div class="toast" id="toast"></div>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<script>
let tg = window.Telegram && Telegram.WebApp;
function initData(){
  try{ return (window.Telegram && Telegram.WebApp && Telegram.WebApp.initData) || new URLSearchParams(location.hash.slice(1)).get("tgWebAppData") || ""; }
  catch(e){ return ""; }
}
function sdkInit(){
  tg = window.Telegram && Telegram.WebApp;
  if (tg) { tg.ready(); tg.expand(); try { tg.setBackgroundColor("#fbf9f4"); tg.setHeaderColor("#fbf9f4"); } catch(e){} }
}
sdkInit();
const PERIODS = [["today","Bugun"],["month","Shu oy"],["prev","O'tgan oy"]];
const API = (new URLSearchParams(location.search).get("api") || "").replace(/\/$/, "");
let period = "month", branch = "all", data = null, q = "";
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const money = n => Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ") + " so'm";
function dur(m){ m = Math.round(m); if(!m) return "0 daq"; const h = Math.floor(m/60), r = m%60;
  return (h ? h + " soat " : "") + (r ? r + " daq" : ""); }
const STL = {ok:"✅ Vaqtida keldi", late:"⏰ Kech keldi", abs:"❌ Kelmagan", wait:"⏳ Hali kelmagan", off:"💤 Dam olish kuni", leave:"🙋 Ruxsat bilan"};

async function load(){
  for(let i=0;i<20 && !initData();i++){ await new Promise(r=>setTimeout(r,150)); }   // initData tayyor bo'lguncha kutamiz (~3 s)
  if(!data){ try{ const c = localStorage.getItem("dv_" + period); if(c){ data = JSON.parse(c); render(); } }catch(e){} }   // oxirgi ma'lumotni darrov ko'rsatamiz
  try{
    const r = await fetch(API + "/api/data", {method:"POST", headers:{"Content-Type":"application/json"},
      body: JSON.stringify({initData: initData(), period})});
    if(!r.ok){ throw new Error(r.status === 403 ? "Bu oyna faqat adminlar uchun." : "Server xatosi ("+r.status+")"); }
    data = await r.json(); render(); if(view === "ann") updateAnn(); if(view === "set") updateSet();
    try{ localStorage.setItem("dv_" + period, JSON.stringify(data)); }catch(e){}
  }catch(e){
    const msg = e.message === "Failed to fetch" ? "Bot bilan aloqa yo'q. Bot kompyuteri yoqilganini tekshiring va tugmani qaytadan bosing." : e.message;
    document.getElementById("app").innerHTML = '<div class="err">⚠️ '+esc(msg)+'</div>';
    if(!data) document.getElementById("homev").innerHTML = '<div class="err">⚠️ '+esc(msg)+'</div>'; }
}
function drawBars(){
  const t = document.getElementById("tabs"), p = document.getElementById("periods");
  const all = data ? data.workers.length : 0;
  let h = '<div class="tab '+(branch==="all"?"on":"")+'" data-b="all">Barchasi<small>'+all+'</small></div>';
  if(data) for(const b of data.branches){
    const n = data.workers.filter(w => w.branch === b.key).length;
    if(b.key === "none" && !n) continue;
    h += '<div class="tab '+(branch===b.key?"on":"")+'" data-b="'+esc(b.key)+'">'+esc(b.label)+'<small>'+n+'</small></div>';
  }
  t.innerHTML = h;
  p.innerHTML = PERIODS.map(x => '<div class="chip '+(period===x[0]?"on":"")+'" data-p="'+x[0]+'">'+x[1]+'</div>').join("");
}
function card(w){
  const sgn = n => (n > 0 ? "+" : n < 0 ? "-" : "") + Math.abs(n) + " daq";
  let st = "";
  if(w.today){
    const t = w.today;
    if(t.in){
      st = '<span class="st '+(t.in_delta < 0 ? "late" : "ok")+'">Keldi '+esc(t.in)+(t.in_delta ? " · "+sgn(t.in_delta) : "")+'</span>';
      if(t.out) st += '<span class="st '+(t.out_delta < 0 ? "late" : "ok")+'">Ketdi '+esc(t.out)+(t.out_delta ? " · "+sgn(t.out_delta) : "")+'</span>';
      if(t.lunch) st += '<span class="st wait">🍽 Abet '+esc(t.lunch)+'</span>';
      if(t.noacc) st += '<span class="st wait">📍 GPS aniqlik yo\'q</span>';
    } else {
      st = '<span class="st '+t.state+'">'+STL[t.state]+'</span>';
    }
    st = '<div class="sts">'+st+'</div>';
  }
  const parts = [];
  parts.push('⏰ Kech qolgan: <b>'+w.late_cnt+' marta</b>' + (w.late_min ? ' · <b>'+dur(w.late_min)+'</b>' : ''));
  if(w.abs_cnt) parts.push('❌ Kelmagan: <b>'+w.abs_cnt+' kun</b>');
  if(data && data.bonus_min) parts.push('⏳ Bonus: <b>'+dur(w.bonus_left || 0)+'</b> qoldi');
  const br = [];
  if(w.late_f) br.push("kech qolish "+money(w.late_f));
  if(w.lunch_f) br.push("abet "+money(w.lunch_f));
  if(w.abs_f) br.push("kelmagan "+money(w.abs_f));
  if(w.man_f) br.push("qo'lda "+money(w.man_f));
  return '<div class="wrap" data-id="'+w.id+'"><button class="delbtn" data-del="'+w.id+'"><i>🗑</i>O\'chirish</button><div class="w" data-id="'+w.id+'"><div class="r1"><div><div class="nm">'+esc(w.name)+'</div><div class="dp">'+esc(w.dept)+'</div></div>'+
    '<div class="tot '+(w.total?'f':'z')+'">'+(w.total?money(w.total):'Jarima yo\'q')+'</div></div>'+st+
    '<div class="r2">'+parts.map(x=>'<span>'+x+'</span>').join("")+'</div>'+
    (w.pay && (w.pay.salary||w.pay.bonus||w.pay.advance) ? '<div class="r2"><span>💰 Qo\'lga ('+w.pay.month+'): <b>'+money(w.pay.net)+'</b></span></div>' : '')+
    (br.length?'<div class="r2"><span>💸 '+br.join(" · ")+'</span></div>':'')+'</div></div>';
}
function sums(list){
  const t = list.reduce((a,w)=>({f:a.f+w.total,m:a.m+w.late_min,c:a.c+w.late_cnt}),{f:0,m:0,c:0});
  return '<div class="sum"><div class="sc red"><b>'+money(t.f)+'</b><span>Jami jarima</span></div>'+
    '<div class="sc org"><b>'+dur(t.m)+'</b><span>Jami kechikish</span></div>'+
    '<div class="sc"><b>'+t.c+' marta</b><span>Kech qolish</span></div></div>';
}
function render(){
  drawBars();
  let list = data.workers.filter(w => branch==="all" || w.branch===branch);
  if(q) list = list.filter(w => w.name.toLowerCase().includes(q));
  const sorter = (a,b) => b.total-a.total || b.late_min-a.late_min || a.name.localeCompare(b.name);
  let h = sums(list);
  if(!list.length) h += '<div class="empty">Ishchi topilmadi</div>';
  else if(branch==="all"){
    for(const b of data.branches){
      const g = list.filter(w => w.branch===b.key).sort(sorter);
      if(!g.length) continue;
      const tf = g.reduce((s,w)=>s+w.total,0), tm = g.reduce((s,w)=>s+w.late_min,0);
      h += '<div class="bh">'+esc(b.label)+' <span>'+g.length+' ishchi · '+money(tf)+' · '+dur(tm)+'</span></div>'+g.map(card).join("");
    }
  } else h += list.sort(sorter).map(card).join("");
  h += '<div class="upd">'+esc(data.period_label)+' · yangilandi '+esc(data.updated)+'</div>';
  document.getElementById("app").innerHTML = h;
  drawHome();
}
document.addEventListener("click", e => {
  const t = e.target.closest(".tab"), c = e.target.closest(".chip");
  if(t){ branch = t.dataset.b; render(); window.scrollTo(0,0); }
  if(c){ period = c.dataset.p; load(); }
});
document.getElementById("q").addEventListener("input", e => { q = e.target.value.trim().toLowerCase(); if(data) render(); });

let busy = false, sw = null;
const ov = document.getElementById("ov"), sheetEl = document.getElementById("sheet");
const byId = id => data.workers.find(w => w.id === id);
const brName = k => { const b = data.branches.find(x => x.key === k); return b ? b.label : ""; };
function toast(m){ const t = document.getElementById("toast"); t.textContent = m; t.style.display = "block"; setTimeout(() => t.style.display = "none", 3200); }
function openOv(html){ sheetEl.innerHTML = html; ov.classList.add("on"); busy = true; try{ tg && tg.BackButton && tg.BackButton.show(); }catch(e){} }
function closeOv(){ ov.classList.remove("on"); sheetEl.innerHTML = ""; busy = false; try{ tg && tg.BackButton && tg.BackButton.hide(); }catch(e){} }
try{ if(tg && tg.BackButton) tg.BackButton.onClick(() => { if(busy) closeOv(); }); }catch(e){}
function closeSwipes(except){ document.querySelectorAll(".wrap.open").forEach(x => { if(x !== except) x.classList.remove("open"); }); }
ov.addEventListener("click", e => { if(e.target === ov) closeOv(); });

async function act(action, id, extra){
  try{
    const r = await fetch(API + "/api/action", {method:"POST", headers:{"Content-Type":"application/json"},
      body: JSON.stringify(Object.assign({initData: initData(), action, user_id: id, period}, extra || {}))});
    const j = await r.json().catch(() => ({}));
    if(r.ok && j.ok){ closeOv(); closeSwipes(); toast(j.message || "Tayyor"); await load(); return true; }
    toast("⚠️ " + (j.message || "Xatolik yuz berdi"));
  }catch(e){ toast("⚠️ Bot bilan aloqa yo'q"); }
  return false;
}
function confirmBox(title, text, okLabel, cls, onOk){
  openOv('<h3>'+title+'</h3><p>'+text+'</p><button class="bt '+cls+'" id="okb">'+okLabel+'</button><button class="bt" id="nob">Yo\'q, bekor qilish</button>');
  document.getElementById("nob").onclick = closeOv;
  document.getElementById("okb").onclick = async function(){ this.disabled = true; this.textContent = "Kuting…"; const ok = await onOk(); if(!ok){ this.disabled = false; this.textContent = okLabel; } };
}
function askDelete(id){
  const w = byId(id); if(!w) return;
  confirmBox("🗑 " + esc(w.name) + " o'chirilsinmi?", "Ishchining barcha ma'lumotlari botdan butunlay o'chadi. Oldin Excel fayl sifatida botga yuboriladi.",
    "Ha, o'chirish", "red", () => act("delete", id));
}
const LK = {advance:["💵","Avans","-"], bonus:["🎁","Mukofot","+"], mfine:["✍️","Jarima (qo'lda)","-"],
  late:["⏰","Kech qolgan","-"], lunch:["🍽","Abetdan kech qolgan","-"], absent:["❌","Kelmagan","-"]};
function ledgerHtml(p){
  if(!p.ledger || !p.ledger.length) return `<div class="sub">Bu oy uchun yozuv yo'q</div>`;
  const ib = `style="border:0;background:none;font-size:18px;padding:6px 10px"`;
  return p.ledger.map(g => {
    const k = LK[g.kind] || ["•", g.kind, "-"], plus = k[2] === "+";
    let btn = "";
    if(g.kind === "advance" || g.kind === "bonus") btn = `<button data-op="${g.id}" ${ib}>🗑</button>`;
    else if(g.kind === "mfine") btn = `<button data-fe="${g.id}" ${ib}>✏️</button><button data-fd="${g.id}" ${ib}>🗑</button>`;
    return `<div class="day"><span><span class="dd">${esc(g.date)}</span>${k[0]} ${k[1]}` +
      (g.note ? `<br><span class="dd">${esc(g.note)}</span>` : "") + `</span>` +
      `<span style="white-space:nowrap"><b style="color:${plus ? "#16a34a" : "#dc2626"}">${plus ? "+" : "−"}${money(g.amount)}</b>${btn}</span></div>`;
  }).join("");
}
const DST = {ok:"✅ Vaqtida", late:"⏰ Kech", abs:"❌ Kelmagan", off:"💤 Dam olish kuni", wait:"⏳ Hali kelmagan", leave:"🙋 Ruxsatli", none:"—"};
async function openSheet(id){
  try{ await openSheetInner(id); }
  catch(e){ console.error(e); closeOv(); toast("⚠️ Profilni ochib bo'lmadi, qayta urinib ko'ring"); }
}
async function openSheetInner(id){
  const w = byId(id); if(!w) return;
  openOv('<h3>'+esc(w.name)+'</h3><p>Yuklanmoqda…</p>'); sheetEl.dataset.id = id;
  let p;
  const ctl = new AbortController(), tm = setTimeout(() => ctl.abort(), 15000);   // 15 soniyada javob kelmasa — "Yuklanmoqda" da qotib qolmaydi
  try{
    const r = await fetch(API + "/api/worker", {method:"POST", headers:{"Content-Type":"application/json"}, signal: ctl.signal,
      body: JSON.stringify({initData: initData(), user_id: id, period})});
    if(!r.ok) throw new Error("x");
    p = await r.json();
  }catch(e){ closeOv(); toast("⚠️ Ma'lumotni olib bo'lmadi"); return; }
  finally{ clearTimeout(tm); }
  if(!busy || sheetEl.dataset.id != id) return;
  const k = p.week, sc = p.schedule;
  let h = '<div id="pgA"><div class="bk"><button class="bkb" data-s="close">‹</button></div><h3>'+esc(p.name)+'</h3><p>'+esc(p.dept)+(brName(p.branch)?' · '+esc(brName(p.branch)):'')+'</p>';
  const y = p.pay, row = (a, b) => '<div class="day"><span>'+a+'</span><b>'+b+'</b></div>';
  h += '<div class="sec" style="margin-top:4px">💰 Hisob-kitob — '+y.month+'</div>'+
    row('Oylik maosh', money(y.salary)) + row('➕ Mukofot', money(y.bonus)) + row('➖ Jarimalar', money(y.fines)) +
    row('➖ Avans', money(y.advance)) + row('<b>Qo\'lga tegadi</b>', money(y.net)) +
    '<div class="sec">📜 Sana bo\'yicha — '+y.month+'</div>'+ledgerHtml(p)+
    '<button class="bt blue" data-s="salary">💰 Oylik maoshni kiritish</button>'+
    '<button class="bt" data-s="bonus">🎁 Mukofot yozish</button>'+
    '<button class="bt" data-s="advance">💵 Avans yozish</button>'+
    '<button class="bt" id="pfile">📑 Excel faylni olish</button>'+
    '<button class="bt nxt" data-pg="B"><span>🕒 Ish vaqti va amallar</span><em>›</em></button>';
  h += '<div class="sec">📅 Oxirgi 7 kun</div>'+
    '<div class="sum"><div class="sc red"><b>'+money(k.total)+'</b><span>Jarima</span></div>'+
    '<div class="sc org"><b>'+(k.late_min?dur(k.late_min):"0 daq")+'</b><span>Kech qolgan ('+k.late_cnt+' marta)</span></div>'+
    '<div class="sc"><b>'+k.abs_cnt+' kun</b><span>Kelmagan</span></div></div>';
  const br = [];
  if(k.late_f) br.push("kech qolish "+money(k.late_f));
  if(k.lunch_f) br.push("abet "+money(k.lunch_f));
  if(k.abs_f) br.push("kelmagan "+money(k.abs_f));
  if(k.man_f) br.push("qo'lda "+money(k.man_f));
  if(br.length) h += '<div class="sub">💸 '+br.join(" · ")+'</div>';
  h += p.days.map(d => '<div class="day"><span><span class="dd">'+esc(d.label)+'</span>'+DST[d.state]+
    (d.in ? ' · '+esc(d.in) : '')+(d.state==="late" ? ' ('+d.late+' daq)' : '')+(d.lunch ? '<br><span class="dd">🍽 '+esc(d.lunch)+'</span>' : '')+'</span>'+
    '<b>'+(d.fine ? money(d.fine) : '')+'</b></div>').join("");
  h += '</div><div id="pgB" style="display:none"><div class="bk"><button class="bkb" data-pg="A">‹</button></div><h3>Ish vaqti va amallar</h3><p>'+esc(p.name)+'</p><div class="sub" style="margin:0 0 6px">Hozir: <b>'+esc(sc.start)+' – '+esc(sc.end)+'</b> ('+
    (sc.custom ? "alohida belgilangan" : "umumiy vaqt")+')</div>'+
    '<div class="trow"><input class="inp" type="time" id="ts" value="'+esc(sc.start)+'"><span>—</span><input class="inp" type="time" id="te" value="'+esc(sc.end)+'"></div>'+
    '<button class="bt blue" id="tsave">💾 Ish vaqtini saqlash</button>'+
    (sc.custom ? '<button class="bt" id="tgen">↩️ Umumiy vaqtga qaytarish ('+esc(sc.gstart)+' – '+esc(sc.gend)+')</button>' : '');
  h += '<div class="sec">Boshqa amallar</div>'+
    '<button class="bt" data-s="fine">💸 Jarima yozish</button>'+
    '<button class="bt" data-s="unfine">🧾 Jarimani o\'chirish</button>'+
    '<button class="bt" data-s="office">🏢 Filialini o\'zgartirish</button>'+
    '<button class="bt red" data-s="del">🗑 Ishchini o\'chirish</button>'+
    '<button class="bt" data-s="close">Yopish</button></div>';
  sheetEl.innerHTML = h;
  sheetEl.querySelectorAll("[data-pg]").forEach(x => x.onclick = () => {
    document.getElementById("pgA").style.display = x.dataset.pg === "A" ? "" : "none";
    document.getElementById("pgB").style.display = x.dataset.pg === "B" ? "" : "none";
    sheetEl.scrollTop = 0;
  });
  sheetEl.querySelectorAll("[data-op]").forEach(x => x.onclick = () => confirmBox("Yozuv o'chirilsinmi?", "<b>"+esc(p.name)+"</b> uchun tanlangan mukofot/avans bekor qilinadi.",
    "Ha, o'chirish", "red", () => act("pay_del", id, {op_id: +x.dataset.op})));
  sheetEl.querySelectorAll("[data-fd]").forEach(x => x.onclick = () => {
    const g = p.mfines.find(v => v.id === +x.dataset.fd);
    confirmBox("Jarima o'chirilsinmi?", "<b>"+esc(p.name)+"</b> · "+esc(g.date)+" · <b>"+money(g.amount)+"</b>",
      "Ha, o'chirish", "red", () => act("mfine_del", id, {fine_id: g.id}));
  });
  sheetEl.querySelectorAll("[data-fe]").forEach(x => x.onclick = () => {
    const g = p.mfines.find(v => v.id === +x.dataset.fe);
    openOv('<h3>✏️ Jarima summasi</h3><p>'+esc(p.name)+' · '+esc(g.date)+'</p><label>Yangi summa (so\'m)</label><input class="inp" id="ea" inputmode="numeric" value="'+g.amount+'">'+
      '<button class="bt blue" id="ego">Davom etish</button><button class="bt" data-s="close">Bekor qilish</button>');
    document.getElementById("ego").onclick = () => {
      const a = parseInt(document.getElementById("ea").value.replace(/\D/g, ""), 10);
      if(!a){ toast("Summani yozing"); return; }
      confirmBox("Tasdiqlaysizmi?", "<b>"+esc(p.name)+"</b>: "+money(g.amount)+" → <b>"+money(a)+"</b>",
        "Ha, saqlash", "blue", () => act("mfine_edit", id, {fine_id: g.id, amount: a}));
    };
  });
  document.getElementById("pfile").onclick = () => {
    const td = new Date(), pad = n => (n < 10 ? "0" : "") + n;
    const iso = d => d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
    const prev10 = new Date(td.getFullYear(), td.getMonth() - 1, 10), cur10 = new Date(td.getFullYear(), td.getMonth(), 10);
    openOv('<h3>📑 Excel fayl</h3><p>'+esc(p.name)+' — qaysi davr kerak?</p>'+
      '<button class="bt blue" id="pf_cur">📅 Shu oy</button>'+
      '<button class="bt" id="pf_prev">⏮ O\'tgan oy</button>'+
      '<div class="sec">🗓 Yoki sanani o\'zingiz tanlang</div>'+
      '<label>Qaysi sanadan</label><input class="inp" type="date" id="pf_from" value="'+iso(prev10)+'">'+
      '<label>Qaysi sanagacha</label><input class="inp" type="date" id="pf_to" value="'+iso(cur10)+'">'+
      '<button class="bt blue" id="pf_rng">Davom etish</button>'+
      '<button class="bt" data-s="close">Bekor qilish</button>');
    const ask = (extra, title) => {
      openOv('<h3>Tasdiqlaysizmi?</h3><p><b>'+esc(p.name)+'</b><br>'+title+'<br><br>Fayl kimga yuborilsin?</p>'+
        '<button class="bt blue" id="pfs_me">👤 O\'zimga yuborilsin</button>'+
        '<button class="bt" id="pfs_w">📨 '+esc(p.name)+'ga yuborilsin</button>'+
        '<button class="bt" data-s="close">Bekor qilish</button>');
      const go = async (btn, target) => {
        btn.disabled = true; btn.textContent = "Kuting…";
        await act("pay_file", id, Object.assign({target: target}, extra));
      };
      document.getElementById("pfs_me").onclick = function(){ go(this, "me"); };
      document.getElementById("pfs_w").onclick = function(){ go(this, "worker"); };
    };
    document.getElementById("pf_cur").onclick = () => ask({period: "cur"}, "Shu oy");
    document.getElementById("pf_prev").onclick = () => ask({period: "prev"}, "O\'tgan oy");
    document.getElementById("pf_rng").onclick = () => {
      const f = document.getElementById("pf_from").value, t = document.getElementById("pf_to").value;
      if(!f || !t){ toast("Ikkala sanani tanlang"); return; }
      if(f > t){ toast("Boshlanish sanasi oxirgisidan keyin bo\'lmasin"); return; }
      const fm = x => x.slice(8, 10) + "." + x.slice(5, 7) + "." + x.slice(0, 4);
      ask({date_from: f, date_to: t}, fm(f) + " — " + fm(t));
    };
  };
  const payForm = (kind, title) => {
    openOv('<h3>'+title+'</h3><p>'+esc(p.name)+' · '+y.month+'</p><label>Summa (so\'m)</label><input class="inp" id="pa" inputmode="numeric" value="'+(kind === "salary" && y.salary ? y.salary : "")+'">'+
      (kind === "salary" ? '' : '<label>Izoh (ixtiyoriy)</label><input class="inp" id="pn" maxlength="150" placeholder="'+(kind === "bonus" ? "Masalan: mijoz bilan yaxshi gaplashdi" : "Masalan: shaxsiy ehtiyoj uchun")+'">')+
      '<button class="bt blue" id="pgo">Davom etish</button><button class="bt" data-s="close">Bekor qilish</button>');
    document.getElementById("pgo").onclick = () => {
      const a = parseInt(document.getElementById("pa").value.replace(/\D/g, ""), 10);
      if(isNaN(a) || (kind !== "salary" && !a)){ toast("Summani yozing"); return; }
      const n = kind === "salary" ? "" : document.getElementById("pn").value.trim();
      confirmBox("Tasdiqlaysizmi?", "<b>"+esc(p.name)+"</b> · "+title+": <b>"+money(a)+"</b>", "Ha, saqlash", "blue", () => act(kind, id, {amount: a, note: n}));
    };
  };
  [["salary","💰 Oylik maosh"],["bonus","🎁 Mukofot"],["advance","💵 Avans"]].forEach(([k, t]) => {
    sheetEl.querySelector('[data-s="'+k+'"]').onclick = () => payForm(k, t);
  });
  const reopen = async f => {
    const onB = document.getElementById("pgB") && document.getElementById("pgB").style.display !== "none";
    const ok = await f();
    if(ok){ await openSheet(id); if(onB){ const b = sheetEl.querySelector('[data-pg="B"]'); if(b) b.click(); } }
    return ok;
  };
  document.getElementById("tsave").onclick = () => {
    const a = document.getElementById("ts").value, b = document.getElementById("te").value;
    if(!a || !b){ toast("Boshlanish va tugash vaqtini tanlang"); return; }
    if(a >= b){ toast("Boshlanish vaqti tugashdan oldin bo'lsin"); return; }
    confirmBox("🕒 Ish vaqti o'zgartirilsinmi?", "<b>"+esc(p.name)+"</b> uchun yangi ish vaqti: <b>"+esc(a)+" – "+esc(b)+"</b>.<br>Ishchiga botda xabar yuboriladi.",
      "Ha, o'zgartirish", "blue", () => reopen(() => act("schedule", id, {start: a, end: b})));
  };
  const g = document.getElementById("tgen");
  if(g) g.onclick = () => confirmBox("↩️ Umumiy vaqtga qaytarilsinmi?", "<b>"+esc(p.name)+"</b> uchun umumiy ish vaqti qo'yiladi: <b>"+esc(sc.gstart)+" – "+esc(sc.gend)+"</b>.",
      "Ha, qaytarish", "blue", () => reopen(() => act("schedule", id, {general: true})));
}
const ymd = d => d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
const dmy = s => s.split("-").reverse().join(".");
const MONTHS = ["Yanvar","Fevral","Mart","Aprel","May","Iyun","Iyul","Avgust","Sentyabr","Oktyabr","Noyabr","Dekabr"];
function dateSel(id, off0, off1){
  const n = new Date((data && data.today ? data.today : ymd(new Date())) + "T12:00:00"), y = n.getFullYear();
  const a = y + (off0 === undefined ? -1 : off0), b = y + (off1 === undefined ? 1 : off1);
  let d = '<select class="inp" id="'+id+'_d">', m = '<select class="inp" id="'+id+'_m">', yy = '<select class="inp" id="'+id+'_y">';
  for(let i = 1; i <= 31; i++) d += '<option value="'+i+'"'+(i === n.getDate() ? " selected" : "")+'>'+i+'</option>';
  MONTHS.forEach((t, i) => { m += '<option value="'+(i+1)+'"'+(i === n.getMonth() ? " selected" : "")+'>'+t+'</option>'; });
  for(let i = a; i <= b; i++) yy += '<option value="'+i+'"'+(i === y ? " selected" : "")+'>'+i+'</option>';
  return '<div class="trow">'+d+'</select>'+m+'</select>'+yy+'</select></div><div class="sub">kun · oy · yil</div>';
}
function readDate(id){
  const d = +document.getElementById(id+"_d").value, m = +document.getElementById(id+"_m").value, y = +document.getElementById(id+"_y").value;
  const t = new Date(y, m - 1, d);
  if(t.getFullYear() !== y || t.getMonth() !== m - 1 || t.getDate() !== d){ toast("Bunday sana yo'q. Kun va oyni tekshiring"); return ""; }
  return y + "-" + String(m).padStart(2, "0") + "-" + String(d).padStart(2, "0");
}
function askUnfine(id){
  const w = byId(id); if(!w) return;
  const t = new Date((data.today || ymd(new Date())) + "T12:00:00"), y = new Date(t); y.setDate(t.getDate() - 1);
  const ts = ymd(t), ys = ymd(y);
  openOv('<h3>🧾 Qaysi kun jarimasi o\'chirilsin?</h3><p>'+esc(w.name)+'</p>'+
    '<button class="bt" data-u="'+ts+'">📅 Bugun — '+dmy(ts)+'</button>'+
    '<button class="bt" data-u="'+ys+'">📅 Kecha — '+dmy(ys)+'</button>'+
    '<label>Boshqa sana</label>'+dateSel("ud")+
    '<button class="bt blue" id="ugo">Davom etish</button><button class="bt" data-s="close">Bekor qilish</button>');
  const pick = ds => confirmBox("🧾 " + dmy(ds) + " kuni jarimasi o'chirilsinmi?",
    "<b>"+esc(w.name)+"</b> uchun <b>"+dmy(ds)+"</b> kuni yozilgan kech qolish / kelmaganlik jarimasi bekor qilinadi. Qo'lda yozilgan jarimalar o'zgarmaydi.",
    "Ha, o'chirish", "red", () => act("cancel_fine", id, {date: ds}));
  document.querySelectorAll("[data-u]").forEach(x => x.onclick = () => pick(x.dataset.u));
  document.getElementById("ugo").onclick = () => {
    const v = readDate("ud"); if(!v) return;
    pick(v);
  };
}
function fineForm(id){
  const w = byId(id); if(!w) return;
  openOv('<h3>💸 Jarima yozish</h3><p>'+esc(w.name)+'</p>'+
    '<label>Summa (so\'m)</label><input class="inp" id="fa" inputmode="numeric" placeholder="Masalan: 30000">'+
    '<div class="amts"><span data-a="10000">10 000</span><span data-a="30000">30 000</span><span data-a="50000">50 000</span><span data-a="100000">100 000</span></div>'+
    '<label>Sababi</label><input class="inp" id="fr" maxlength="150" placeholder="Masalan: ruxsatsiz ketdi">'+
    '<button class="bt blue" id="fgo">Davom etish</button><button class="bt" data-s="close">Bekor qilish</button>');
  document.querySelectorAll(".amts span").forEach(x => x.onclick = () => { document.getElementById("fa").value = x.dataset.a; });
  document.getElementById("fgo").onclick = () => {
    const a = parseInt(document.getElementById("fa").value.replace(/\D/g, ""), 10), r = document.getElementById("fr").value.trim();
    if(!a){ toast("Summani yozing"); return; }
    if(!r){ toast("Sababini yozing"); return; }
    confirmBox("Jarimani tasdiqlaysizmi?", "<b>"+esc(w.name)+"</b>ga <b>"+money(a)+"</b> jarima yoziladi.<br>Sabab: "+esc(r)+"",
      "Ha, jarima yozish", "red", () => act("fine", id, {amount: a, reason: r}));
  };
}
function finesSetting(){
  if(!data) return;
  openOv('<h3>⚙️ Jarima summalari</h3><p>Yangi summa faqat bundan keyingi jarimalarga qo\'llanadi. Yozilgan jarimalar o\'zgarmaydi.</p>'+
    '<label>Kech qolgan HAR BIR DAQIQA uchun (so\'m)</label><input class="inp" id="sl" inputmode="numeric" value="'+data.late_fine+'">'+
    '<label>Umuman kelmagan kun uchun (so\'m)</label><input class="inp" id="sa" inputmode="numeric" value="'+data.absent_fine+'">'+
    '<button class="bt blue" id="sgo">Saqlash</button><button class="bt" data-s="close">Bekor qilish</button>');
  document.getElementById("sgo").onclick = () => {
    const l = parseInt(document.getElementById("sl").value.replace(/\D/g, ""), 10), a = parseInt(document.getElementById("sa").value.replace(/\D/g, ""), 10);
    if(isNaN(l) || isNaN(a)){ toast("Summalarni yozing"); return; }
    confirmBox("Jarima summalarini saqlaysizmi?", "Kech qolish: <b>"+money(l)+"</b> har daqiqaga<br>Kelmagan: <b>"+money(a)+"</b>", "Ha, saqlash", "blue", () => act("fines_setting", 0, {late_fine: l, absent_fine: a}));
  };
}
document.getElementById("gear").onclick = finesSetting;
function holidaysForm(){
  if(!data) return;
  const list = data.holidays || [];
  let h = '<h3>📅 Bayram kunlari</h3><p>Bu kunlarda jarima yozilmaydi va eslatma yuborilmaydi.</p>'+
    '<label>Sana qo\'shish</label>'+dateSel("hd", 0, 2)+
    '<button class="bt blue" id="hadd">➕ Qo\'shish</button>';
  if(list.length) h += '<div class="sec">Belgilangan kunlar</div>' + list.map(d =>
    '<div class="day"><span>'+esc(d.split("-").reverse().join("."))+'</span><b><button class="hdel" data-d="'+esc(d)+'" style="border:0;background:none;font-size:20px">🗑</button></b></div>').join("");
  openOv(h + '<button class="bt" data-s="close">Yopish</button>');
  document.getElementById("hadd").onclick = () => {
    const v = readDate("hd"); if(!v) return;
    act("holiday_add", 0, {date: v}).then(ok => { if(ok) holidaysForm(); });
  };
  document.querySelectorAll(".hdel").forEach(x => x.onclick = () => act("holiday_del", 0, {date: x.dataset.d}).then(ok => { if(ok) holidaysForm(); }));
}
document.getElementById("hol").onclick = holidaysForm;
let gdBranch = null;
function dutyForm(){
  if(!data) return;
  const brs = realBranches();
  if(!brs.length){ toast("Filiallar sozlanmagan"); return; }
  if(!brs.some(b => b.key === gdBranch)) gdBranch = brs[0].key;
  const b = brs.find(x => x.key === gdBranch);
  const g = data.guard || {days: [], items: []};
  const ws = data.workers.filter(w => w.branch === b.key).sort((a, b2) => a.name.localeCompare(b2.name));
  const WD = ["Yak", "Du", "Se", "Ch", "Pa", "Ju", "Sh"];
  let h = '<h3>🛡 Navbatchilik</h3><p>Filialni tanlang va har bir kunga bitta ishchini belgilang. Navbatchiga botda bir kun oldin xabar boradi.</p>'+
    '<label>Filial</label><select class="inp" id="gbr">'+brs.map(x => '<option value="'+esc(x.key)+'"'+(x.key === gdBranch ? ' selected' : '')+'>'+esc(x.label)+'</option>').join("")+'</select>';
  if(!ws.length) h += '<div class="sub">Bu filialda ishchi yo\'q.</div>';
  g.days.forEach((ds, k) => {
    const cur = g.items.find(x => x.date === ds && x.office === b.name);
    const dt = new Date(ds + "T12:00:00");
    const lab = (k === 0 ? "Bugun" : k === 1 ? "Ertaga" : WD[dt.getDay()]) + " · " + ds.split("-").reverse().slice(0, 2).join(".");
    h += '<label>'+lab+'</label><select class="inp gsel" data-d="'+esc(ds)+'"'+(ws.length ? '' : ' disabled')+'><option value="0">— belgilanmagan —</option>'+
      ws.map(w => '<option value="'+w.id+'"'+(cur && cur.id === w.id ? ' selected' : '')+'>'+esc(w.name)+'</option>').join("")+'</select>';
  });
  openOv(h + '<button class="bt" data-s="close">Yopish</button>');
  document.getElementById("gbr").onchange = function(){ gdBranch = this.value; dutyForm(); };
  document.querySelectorAll(".gsel").forEach(x => x.onchange = () => {
    const id = +x.value, w = byId(id), pr = x.dataset.d.split("-").reverse().join(".");
    act("guard_set", 0, {date: x.dataset.d, office: b.name, worker: id}).then(ok => { dutyForm(); });
  });
}
document.getElementById("dut").onclick = dutyForm;
function bonusForm(){
  if(!data) return;
  const m = data.bonus_min || 0;
  openOv('<h3>⏳ Bonus vaqt</h3><p>Har bir ishchiga <b>oyiga</b> shuncha kechikish vaqti beriladi. Kech kelsa yoki abetdan kech qaytsa, kechikkan daqiqalar shu bonusdan yechiladi va bonus tugaguncha jarima yozilmaydi. Har oy boshida bonus yangidan beriladi. 0 yozsangiz, bonus o\'chadi.</p>'+
    '<label>Soat</label><input class="inp" id="bh" inputmode="numeric" value="'+Math.floor(m/60)+'">'+
    '<label>Daqiqa</label><input class="inp" id="bm" inputmode="numeric" value="'+(m%60)+'">'+
    '<button class="bt blue" id="bgo">Saqlash</button><button class="bt" data-s="close">Bekor qilish</button>');
  document.getElementById("bgo").onclick = () => {
    const h = parseInt(document.getElementById("bh").value.replace(/\D/g, ""), 10) || 0, mi = parseInt(document.getElementById("bm").value.replace(/\D/g, ""), 10) || 0;
    const tot = h * 60 + mi;
    if(tot > 6000){ toast("Juda katta qiymat (eng ko\'pi 100 soat)"); return; }
    confirmBox("Bonus vaqtni saqlaysizmi?", tot ? "Har bir ishchiga oyiga: <b>"+dur(tot)+"</b>" : "Bonus vaqt <b>o\'chiriladi</b>", "Ha, saqlash", "blue", () => act("bonus_setting", 0, {bonus_min: tot}));
  };
}
function lunchForm(){
  if(!data) return;
  const m = data.lunch_min || 30;
  openOv('<h3>🍽 Abet vaqti</h3><p>Xodim «Abetga ketdim» ni bosgandan boshlab shuncha vaqt beriladi. Undan kech qaytsa, har bir kechikkan daqiqaga jarima yoziladi. Yangi vaqt faqat bundan keyingi abetlarga qo\'llanadi.</p>'+
    '<label>Soat</label><input class="inp" id="lh" inputmode="numeric" value="'+Math.floor(m/60)+'">'+
    '<label>Daqiqa</label><input class="inp" id="lm" inputmode="numeric" value="'+(m%60)+'">'+
    '<div class="amts"><span data-lm="30">30 daq</span><span data-lm="45">45 daq</span><span data-lm="60">1 soat</span><span data-lm="90">1.5 soat</span></div>'+
    '<label>Kechiksa — har bir daqiqa uchun jarima (so\'m)</label><input class="inp" id="lf" inputmode="numeric" value="'+(data.lunch_fine != null ? data.lunch_fine : 2000)+'">'+
    '<button class="bt blue" id="lgo">Saqlash</button><button class="bt" data-s="close">Bekor qilish</button>');
  sheetEl.querySelectorAll("[data-lm]").forEach(x => x.onclick = () => {
    const v = +x.dataset.lm; document.getElementById("lh").value = Math.floor(v/60); document.getElementById("lm").value = v % 60; });
  document.getElementById("lgo").onclick = () => {
    const h = parseInt(document.getElementById("lh").value.replace(/\D/g, ""), 10) || 0, mi = parseInt(document.getElementById("lm").value.replace(/\D/g, ""), 10) || 0;
    const tot = h * 60 + mi;
    if(tot < 1){ toast("Abet vaqti kamida 1 daqiqa bo\'lsin"); return; }
    if(tot > 480){ toast("Juda katta qiymat (eng ko\'pi 8 soat)"); return; }
    const lf = parseInt(document.getElementById("lf").value.replace(/\D/g, ""), 10);
    if(isNaN(lf)){ toast("Jarima summasini yozing"); return; }
    confirmBox("Abet vaqtini saqlaysizmi?", "Abet vaqti: <b>"+dur(tot)+"</b><br>Kechiksa: har daqiqaga <b>"+money(lf)+"</b>", "Ha, saqlash", "blue", () => act("lunch_setting", 0, {lunch_min: tot, lunch_fine: lf}));
  };
}
document.getElementById("lun").onclick = lunchForm;
document.getElementById("bon").onclick = bonusForm;
function officeForm(id){
  const w = byId(id); if(!w) return;
  let h = '<h3>🏢 Filialni tanlang</h3><p>'+esc(w.name)+'</p>';
  data.branches.filter(b => b.key !== "none").forEach(b => { h += '<button class="bt" data-o="'+b.key+'">'+esc(b.label)+' — '+esc(b.name)+'</button>'; });
  openOv(h + '<button class="bt" data-s="close">Bekor qilish</button>');
  document.querySelectorAll("[data-o]").forEach(x => x.onclick = () => {
    const b = data.branches.find(y => y.key === x.dataset.o);
    confirmBox("🏢 Filialni o'zgartirish", "<b>"+esc(w.name)+"</b> ni <b>"+esc(b.label)+"</b> ga o'tkazaymi?", "Ha, o'tkazish", "blue", () => act("office", id, {office: b.key}));
  });
}
sheetEl.addEventListener("click", e => {
  const b = e.target.closest("[data-s]"); if(!b) return;
  const id = parseInt(sheetEl.dataset.id, 10), k = b.dataset.s;
  if(k === "close") closeOv(); else if(k === "fine") fineForm(id); else if(k === "unfine") askUnfine(id); else if(k === "office") officeForm(id); else if(k === "del") askDelete(id);
});
document.addEventListener("click", e => { const d = e.target.closest(".delbtn"); if(d) askDelete(parseInt(d.dataset.del, 10)); });
document.addEventListener("pointerdown", e => {
  const w = e.target.closest(".w"); if(!w || busy) return;
  closeSwipes(w.parentNode);
  sw = {el: w, wrap: w.parentNode, x: e.clientX, y: e.clientY, moved: false, open: w.parentNode.classList.contains("open"), t: 0};
});
document.addEventListener("pointermove", e => {
  if(!sw) return;
  const dx = e.clientX - sw.x, dy = e.clientY - sw.y;
  if(!sw.moved && Math.abs(dx) > 8 && Math.abs(dx) > Math.abs(dy)){ sw.moved = true; sw.el.style.transition = "none"; }
  if(sw.moved){ sw.t = Math.max(-104, Math.min(0, (sw.open ? -104 : 0) + dx)); sw.el.style.transform = "translateX(" + sw.t + "px)"; }
});
let swipedAt = 0;
function endSwipe(cancel){
  if(!sw) return;
  const s = sw; sw = null;
  s.el.style.transition = ""; s.el.style.transform = "";
  if(s.moved){ s.wrap.classList.toggle("open", s.t < -52); swipedAt = Date.now(); }
}
// Ishchi kartasini bosish: Android'da barmoq sal qimirlasa brauzer pointercancel yuboradi va bosish yo'qolardi.
// "click" esa ikkala telefonda ham ishonchli ishlaydi.
document.addEventListener("click", e => {
  const w = e.target.closest(".wrap > .w");
  if(!w || busy || e.target.closest(".delbtn")) return;
  if(Date.now() - swipedAt < 400) return;   // surish tugagach tasodifan ochilib ketmasin
  const wrap = w.parentNode;
  if(wrap.classList.contains("open")){ wrap.classList.remove("open"); return; }
  openSheet(parseInt(w.dataset.id, 10));
});
document.addEventListener("pointerup", () => endSwipe(false));
document.addEventListener("pointercancel", () => endSwipe(true));
let view = "home", annPick = null, annBuilt = false;
const mainEl = document.getElementById("main"), annEl = document.getElementById("annv");
const stEl = document.getElementById("stv");
let stPeriod = "month", stBranch = "all", stData = null;
function setView(v){
  view = v; closeSwipes();
  mainEl.style.display = v === "main" ? "" : "none";
  document.getElementById("homev").style.display = v === "home" ? "" : "none";
  annEl.style.display = v === "ann" ? "" : "none";
  stEl.style.display = v === "st" ? "" : "none";
  document.getElementById("setv").style.display = v === "set" ? "" : "none";
  document.querySelectorAll(".nb").forEach(b => b.classList.toggle("on", b.dataset.v === v));
  if(v === "ann"){ if(!annBuilt) buildAnn(); updateAnn(); }
  if(v === "set") updateSet();
  if(v === "st") loadStat();
  if(v === "home") drawHome();
  window.scrollTo(0, 0);
}
document.querySelectorAll(".nb").forEach(b => b.onclick = () => setView(b.dataset.v));
async function loadStat(){
  drawStat();
  const per = stPeriod;
  try{
    const r = await fetch(API + "/api/data", {method:"POST", headers:{"Content-Type":"application/json"},
      body: JSON.stringify({initData: initData(), period: per})});
    if(!r.ok) throw new Error("Server xatosi (" + r.status + ")");
    const d = await r.json();
    stData = {p: per, d: d};
    if(view === "st") drawStat();
  }catch(e){
    if(view === "st" && !(stData && stData.p === stPeriod)) stEl.innerHTML = '<div class="err">⚠️ Bot bilan aloqa yo\'q yoki xatolik: '+esc(e.message)+'</div>';
  }
}
function drawStat(){
  const pers = [["month","Shu oy"],["prev","O'tgan oy"]];
  let h = '<div class="bh">📊 Statistika<span></span></div>'+
    '<div class="hint">Oy bo\'yicha eng ko\'p ishga kech kelganlar 1-o\'rindan boshlab turadi.</div>'+
    '<div class="periods" style="padding:8px 12px 0">'+pers.map(x => '<div class="sch '+(stPeriod===x[0]?"on":"")+'" data-sp="'+x[0]+'">'+x[1]+'</div>').join("")+'</div>';
  const d = (stData && stData.p === stPeriod) ? stData.d : null;
  if(!d){ stEl.innerHTML = h + '<div class="empty">Yuklanmoqda…</div>'; return; }
  h += '<div class="abs"><div class="ab '+(stBranch==="all"?"on":"")+'" data-sb="all">Barchasi</div>'+
    d.branches.filter(b => b.key !== "none" || d.workers.some(w => w.branch === "none")).map(b =>
      '<div class="ab '+(stBranch===b.key?"on":"")+'" data-sb="'+esc(b.key)+'">'+esc(b.label)+'</div>').join("")+'</div>';
  const ws = d.workers.filter(w => stBranch === "all" || w.branch === stBranch);
  const late = ws.filter(w => w.late_cnt > 0).sort((a,b) => b.late_min - a.late_min || b.late_cnt - a.late_cnt || a.name.localeCompare(b.name));
  const tm = late.reduce((s,w) => s + w.late_min, 0), tc = late.reduce((s,w) => s + w.late_cnt, 0), tf = late.reduce((s,w) => s + w.late_f, 0);
  h += '<div class="sum"><div class="sc org"><b>'+dur(tm)+'</b><span>Jami kechikish</span></div>'+
    '<div class="sc"><b>'+tc+' marta</b><span>Kech qolish</span></div>'+
    '<div class="sc red"><b>'+money(tf)+'</b><span>Kechikish jarimasi</span></div></div>';
  h += '<div class="bh">⏰ Eng ko\'p kech kelganlar<span>'+esc(d.period_label)+'</span></div>';
  if(!late.length) h += '<div class="empty">Bu oy hech kim kech qolmagan 🎉</div>';
  else {
    const top = late[0].late_min || 1, medal = ["🥇","🥈","🥉"];
    h += late.map((w,i) => '<div class="w st-row"><div class="st-rk">'+(i < 3 ? medal[i] : (i+1))+'</div>'+
      '<div class="st-in"><b>'+esc(w.name)+'</b><small>'+esc(brName2(d, w.branch))+' · '+w.late_cnt+' marta kech qolgan</small>'+
      '<div class="st-bar"><i style="width:'+Math.max(4, Math.round(w.late_min / top * 100))+'%"></i></div></div>'+
      '<div class="st-v"><b>'+dur(w.late_min)+'</b><small>'+money(w.late_f)+'</small></div></div>').join("");
  }
  const ok = ws.length - late.length;
  if(ok > 0) h += '<div class="upd">✅ Kech qolmagan ishchilar: '+ok+' ta</div>';
  stEl.innerHTML = h;
}
function brName2(d, k){ const b = d.branches.find(x => x.key === k); return b ? b.label : ""; }
stEl.addEventListener("click", e => {
  const sp = e.target.closest(".sch"), sb = e.target.closest("[data-sb]");
  if(sp){ stPeriod = sp.dataset.sp; loadStat(); }
  else if(sb){ stBranch = sb.dataset.sb; drawStat(); }
});
function updateSet(){
  if(!data) return;
  document.getElementById("setf").textContent = "Kech qolish: har daqiqaga " + money(data.late_fine) + " · Kelmagan: " + money(data.absent_fine);
  document.getElementById("setl2").textContent = "Abetga " + dur(data.lunch_min || 30) + " · kechiksa har daqiqaga " + money(data.lunch_fine != null ? data.lunch_fine : 2000);
  document.getElementById("setbn").textContent = data.bonus_min ? "Har bir ishchiga oyiga " + dur(data.bonus_min) : "O'chirilgan";
  const n = (data.holidays || []).length;
  document.getElementById("seth").textContent = n ? n + " ta bayram kuni belgilangan" : "Hozircha belgilanmagan";
  const gi = (data.guard && data.guard.items) || [];
  document.getElementById("setd").textContent = gi.length
    ? "Keyingi " + (data.guard.days || []).length + " kunga " + gi.length + " ta navbatchi belgilangan"
    : "Hozircha navbatchi belgilanmagan";
}
function realBranches(){ return data ? data.branches.filter(b => b.key !== "none") : []; }
function annRecipients(){
  if(!data || !annPick) return 0;
  if(annPick.size >= realBranches().length) return data.workers.length;
  return data.workers.filter(w => annPick.has(w.branch)).length;
}
function buildAnn(){
  annBuilt = true;
  annEl.innerHTML = "<div class='bh'>📢 E'lon yuborish<span></span></div>"+
    "<div class='hint'>Qaysi filial ishchilariga yuboramiz? Bir nechtasini tanlash mumkin.</div>"+
    "<div class='abs' id='annb'></div><div class='sub' id='annc' style='padding:8px 14px 0'></div>"+
    "<div class='annf'><label>E'lon matni</label><textarea class='inp ta' id='annt' maxlength='3500' placeholder='Masalan: Ertaga soat 9:00 da yig&#39;ilish bo&#39;ladi.'></textarea>"+
    "<button class='bt blue' id='anngo'>📢 Yuborish</button>"+
    "<div class='sub'>Rasm yoki video yuborish uchun botdagi «📢 E'lonlar» tugmasidan foydalaning.</div></div>"+
    "<div class='bh' style='margin-top:10px'>Oxirgi e'lonlar<span></span></div><div id='annh'></div>";
  annEl.addEventListener("click", e => {
    const c = e.target.closest(".ab");
    if(c){
      const k = c.dataset.k, all = realBranches().map(b => b.key);
      if(k === "all") annPick = new Set(all);
      else if(annPick.has(k)) annPick.delete(k); else annPick.add(k);
      updateAnn(); return;
    }
    if(e.target.closest("#anngo")) sendAnn();
  });
}
function updateAnn(){
  if(!annBuilt) return;
  const box = document.getElementById("annb");
  if(!data){ box.innerHTML = "<div class='sub'>Yuklanmoqda…</div>"; return; }
  const bs = realBranches();
  if(!annPick) annPick = new Set(bs.map(b => b.key));
  box.innerHTML = bs.map(b => {
    const n = data.workers.filter(w => w.branch === b.key).length, on = annPick.has(b.key);
    return "<div class='ab "+(on ? "on" : "")+"' data-k='"+esc(b.key)+"'>"+(on ? "✅ " : "⬜ ")+esc(b.label)+"<small>"+n+"</small></div>";
  }).join("") + "<div class='ab' data-k='all'>👥 Hammasi</div>";
  document.getElementById("annc").innerHTML = "Tanlangan: <b>"+annRecipients()+" ta ishchi</b>";
  const hist = data.anns || [];
  document.getElementById("annh").innerHTML = hist.length ? hist.map(a =>
    "<div class='w'><div class='r1'><div class='nm'>"+esc(a.ts)+"</div><div class='tot "+(a.sent === null ? "" : "z")+"'>"+(a.sent === null ? "⏳ yuborilmoqda" : a.sent+"/"+a.total+" ta")+"</div></div>"+
    "<div class='dp'>"+esc(a.branches)+"</div><div class='r2'><span>"+esc(a.text)+"</span></div></div>").join("")
    : "<div class='empty' style='padding:20px'>Hali e'lon yuborilmagan</div>";
}
function sendAnn(){
  const ta = document.getElementById("annt"), text = ta.value.trim(), n = annRecipients();
  if(!annPick || !annPick.size){ toast("Kamida bitta filialni tanlang"); return; }
  if(!n){ toast("Tanlangan filiallarda ishchi yo'q"); return; }
  if(text.length < 2){ toast("E'lon matnini yozing"); return; }
  const names = realBranches().filter(b => annPick.has(b.key)).map(b => b.label).join(", ");
  confirmBox("📢 E'lon yuborilsinmi?", "<b>"+n+" ta ishchiga</b> ("+esc(names)+") yuboriladi:<br><br><i style='white-space:pre-line'>"+esc(text.length > 300 ? text.slice(0, 300)+"…" : text)+"</i>",
    "Ha, yuborish", "blue", async () => { const ok = await act("announce", 0, {branches: Array.from(annPick), text}); if(ok) ta.value = ""; return ok; });
}

const IC = {
  crown:'<svg viewBox="0 0 24 24"><path d="M3 8l4.5 4L12 5l4.5 7L21 8l-2 11H5z"/></svg>',
  users:'<svg viewBox="0 0 24 24" fill="none" stroke="#2f6fdb" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.2"/><path d="M3 20v-1a5 5 0 0 1 5-5h2a5 5 0 0 1 5 5v1"/><path d="M16 5.2a3.2 3.2 0 0 1 0 5.6M18.5 14.3A5 5 0 0 1 21 19v1"/></svg>',
  ok:'<svg viewBox="0 0 24 24" fill="none" stroke="#1f9d55" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
  no:'<svg viewBox="0 0 24 24" fill="none" stroke="#e5484d" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M6 6l12 12M18 6L6 18"/></svg>',
  gear:'<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>',
  cal:'<svg viewBox="0 0 24 24"><rect x="4" y="5" width="16" height="15" rx="2.5"/><path d="M8 3v4M16 3v4M4 10h16M9 15l2 2 4-4"/></svg>',
  chev:'<svg viewBox="0 0 24 24"><path d="M9 6l6 6-6 6"/></svg>',
  clock:'<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
  down:'<svg viewBox="0 0 24 24"><path d="M12 4v11M7 11l5 5 5-5M5 20h14"/></svg>',
  bars:'<svg viewBox="0 0 24 24"><path d="M5 21V11M12 21V4M19 21v-7"/></svg>',
  team:'<svg viewBox="0 0 24 24"><circle cx="9" cy="8" r="3.2"/><path d="M3 20v-1a5 5 0 0 1 5-5h2a5 5 0 0 1 5 5v1"/><path d="M16 5.2a3.2 3.2 0 0 1 0 5.6M18.5 14.3A5 5 0 0 1 21 19v1"/></svg>',
  horn:'<svg viewBox="0 0 24 24"><path d="M3 11v2a1 1 0 0 0 1 1h2l5 4V6L6 10H4a1 1 0 0 0-1 1z"/><path d="M15 9a4 4 0 0 1 0 6"/></svg>',
  tick:'<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
  late:'<svg viewBox="0 0 24 24" fill="none" stroke="#d9822b" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/></svg>'
};
const AVC = ["#2f3640","#a87b1a","#3d6b5a","#5b4b8a","#9a4b3c","#2f6fdb"];
function ini(n){ return n.trim().split(/\s+/).slice(0,2).map(x => x[0] || "").join("").toUpperCase(); }
function colOf(n){ let h = 0; for(const c of n) h = (h*31 + c.charCodeAt(0)) >>> 0; return AVC[h % AVC.length]; }
function adminName(){
  try{ const u = tg && tg.initDataUnsafe && tg.initDataUnsafe.user;
    if(u){ const n = [u.first_name, u.last_name].filter(Boolean).join(" "); return n || u.username || "Admin"; } }catch(e){}
  return "Admin";
}
function todayText(){
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec((data && data.today) || "");
  const d = m ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date();
  return d.getDate() + " " + MONTHS[d.getMonth()] + " " + d.getFullYear();
}
function drawHome(){
  const el = document.getElementById("homev");
  if(!data) return;
  const ws = data.workers, total = ws.length;
  const st = w => (w.today && w.today.state) || "";
  const came = ws.filter(w => w.today && w.today.in).length;
  const absn = ws.filter(w => st(w) === "abs").length;
  const late = ws.filter(w => st(w) === "late").length;
  const wait = ws.filter(w => st(w) === "wait").length;
  const exp = ws.filter(w => st(w) !== "off" && st(w) !== "leave").length;
  const pct = exp ? Math.round(came * 100 / exp) : 0;
  const C = 2 * Math.PI * 46, off = C * (1 - pct / 100);
  const ev = [];
  for(const w of ws){ const t = w.today; if(!t || !t.in) continue;
    ev.push({n: w.name, k: t.state === "late" ? "late" : "in", t: t.in});
    if(t.out) ev.push({n: w.name, k: "out", t: t.out}); }
  ev.sort((a, b) => b.t.localeCompare(a.t));
  const LBL = {in:"Keldi", late:"Kech keldi", out:"Ketdi"};
  const rows = ev.slice(0, 5).map(e => '<div class="ar"><div class="av" style="background:'+colOf(e.n)+'">'+esc(ini(e.n))+'</div>'+
    '<div class="an">'+esc(e.n)+'</div><span class="pill '+e.k+'">'+LBL[e.k]+'</span><div class="tm">'+esc(e.t)+'</div></div>').join("");
  const sub = [];
  if(late) sub.push("⏰ Kech qolgan: "+late);
  if(wait) sub.push("⏳ Hali kelmagan: "+wait);
  if(!exp) sub.push("Bugun ish kuni emas");
  el.innerHTML =
   '<div class="hd"><div class="logo">'+IC.crown+'</div><div class="tt"><b>Davomat Bot</b><span>Admin Panel</span></div>'+
     '<button class="gbtn" data-go="settings">'+IC.gear+'</button></div>'+
   '<div class="hero"><small>Xush kelibsiz,</small><b>'+esc(adminName())+'</b><span class="badge">'+IC.crown+'Administrator</span></div>'+
   '<div class="kp">'+
     '<div class="kc a" data-ls="all"><i>'+IC.users+'</i><b>'+total+'</b><span>Xodimlar</span></div>'+
     '<div class="kc b" data-ls="came"><i>'+IC.ok+'</i><b>'+came+'</b><span>Kelganlar</span></div>'+
     '<div class="kc d" data-ls="late"><i>'+IC.late+'</i><b>'+late+'</b><span>Kech qolganlar</span></div>'+
     '<div class="kc c" data-ls="abs"><i>'+IC.no+'</i><b>'+absn+'</b><span>Kelmaganlar</span></div></div>'+
   '<div class="pc"><div class="ring"><svg viewBox="0 0 104 104"><circle class="bgc" cx="52" cy="52" r="46" fill="none" stroke-width="10"/>'+
     '<circle class="fgc" cx="52" cy="52" r="46" fill="none" stroke-width="10" stroke-linecap="round" stroke-dasharray="'+C.toFixed(1)+'" stroke-dashoffset="'+off.toFixed(1)+'"/></svg><b>'+pct+'%</b></div>'+
     '<div class="pi"><b>Davomat foizi</b><span>Bugungi kun</span><em>'+(sub.join("<br>") || "✅ Hammasi joyida")+'</em></div></div>'+
   '<div class="ah"><span>🕒 Oxirgi faoliyat<small style="display:block;margin:2px 0 0 30px;font-size:14px;font-weight:500;color:var(--hint)">'+esc(todayText())+'</small></span><a data-go="today">Barchasi →</a></div>'+
   '<div class="act">'+(rows || '<div class="empty" style="padding:22px 10px">Bugun hali faoliyat yo\'q</div>')+'</div>';
}
function stPill(w){
  const t = w.today || {}, k = t.state;
  if(t.in) return k === "late" ? ["late", "Kech " + t.in] : ["in", "Keldi " + t.in];
  return ({abs:["abs","Kelmagan"], wait:["out","Kutilmoqda"], off:["out","Dam olish"], leave:["out","Ruxsat bilan"]})[k] || ["out","—"];
}
function showList(kind){
  if(!data) return;
  const ws = data.workers, st = w => (w.today && w.today.state) || "";
  const byIn = (a, b) => b.today.in.localeCompare(a.today.in);
  let list, title;
  if(kind === "came"){ list = ws.filter(w => w.today && w.today.in).sort(byIn); title = "✅ Kelganlar"; }
  else if(kind === "late"){ list = ws.filter(w => st(w) === "late").sort(byIn); title = "⏰ Kech qolganlar"; }
  else if(kind === "abs"){ list = ws.filter(w => st(w) === "abs").sort((a, b) => a.name.localeCompare(b.name)); title = "❌ Kelmaganlar"; }
  else { list = ws.slice().sort((a, b) => a.name.localeCompare(b.name)); title = "👥 Barcha xodimlar"; }
  const row = w => { const pl = stPill(w), t = w.today || {};
    return '<div class="ar" data-wid="'+w.id+'" style="cursor:pointer"><div class="av" style="background:'+colOf(w.name)+'">'+esc(ini(w.name))+'</div>'+
      '<div class="an">'+esc(w.name)+'<small style="display:block;color:var(--hint);font-weight:500;font-size:12.5px">'+esc(w.dept)+(t.out ? ' · Ketdi '+esc(t.out) : '')+'</small></div>'+
      '<span class="pill '+pl[0]+'">'+esc(pl[1])+'</span></div>'; };
  const box = l => '<div class="act" style="box-shadow:none;border:1px solid #eee">'+l.map(row).join("")+'</div>';
  let h = '<h3>'+title+' — '+list.length+'</h3>';
  h += list.length ? box(list) : '<p>Hozircha hech kim yo\'q</p>';
  if(kind === "abs"){ const wt = ws.filter(w => st(w) === "wait");
    if(wt.length) h += '<div class="sec">⏳ Hali vaqti kelmagan — '+wt.length+'</div>' + box(wt); }
  openOv(h + '<button class="bt" data-s="close">Yopish</button>');
  sheetEl.querySelectorAll("[data-wid]").forEach(x => x.onclick = () => openTimes(+x.dataset.wid));
}
function openTimes(id){
  const w = byId(id); if(!w) return;
  const t = w.today || {}, row = (a, b) => '<div class="day"><span>'+a+'</span><b>'+(b || "—")+'</b></div>';
  openOv('<h3>'+esc(w.name)+'</h3><p>'+esc(todayText())+'</p>'+
    row("✅ Keldi", t.in) + row("🚪 Ketdi", t.out) +
    row("🍽 Abetga ketdi", t.lunch_out) + row("🍽 Abetdan keldi", t.lunch_in) +
    '<button class="bt" data-s="close">Yopish</button>');
}
let repBusy = false;
async function sendReport(){
  if(repBusy) return; repBusy = true; toast("⏳ Hisobot tayyorlanmoqda…");
  try{
    const r = await fetch(API + "/api/action", {method:"POST", headers:{"Content-Type":"application/json"},
      body: JSON.stringify({initData: initData(), action: "report_xlsx", period})});
    const j = await r.json().catch(() => ({}));
    toast(r.ok && j.ok ? (j.message || "Tayyor") : "⚠️ " + (j.message || "Xatolik yuz berdi"));
  }catch(e){ toast("⚠️ Bot bilan aloqa yo'q"); }
  repBusy = false;
}
document.getElementById("homev").addEventListener("click", e => {
  const ls = e.target.closest("[data-ls]"); if(ls){ showList(ls.dataset.ls); return; }
  const g = e.target.closest("[data-go]"); if(!g) return;
  const k = g.dataset.go;
  if(k === "today"){ period = "today"; branch = "all"; setView("main"); load(); }
  else if(k === "workers") setView("main");
  else if(k === "settings") setView("set");
  else if(k === "stat") setView("st");
  else if(k === "report") sendReport();
});
drawBars(); load(); setInterval(() => { if(!busy && !document.querySelector(".wrap.open")) load(); }, 60000);
</script></body></html>"""


def _tg_user_id(init_data: str):
    """Telegram initData imzosini tekshiradi; to'g'ri bo'lsa foydalanuvchi ID sini qaytaradi."""
    try:
        pairs = dict(parse_qsl(init_data, keep_blank_values=True))
        got_hash = pairs.pop("hash", None)
        if not got_hash:
            return None
        check = "\n".join(f"{k}={v}" for k, v in sorted(pairs.items()))
        secret = hmac.new(b"WebAppData", TOKEN.encode(), hashlib.sha256).digest()
        calc = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(calc, got_hash):
            return None
        if now().timestamp() - int(pairs.get("auth_date", "0")) > 86400:
            return None
        return int(json.loads(pairs["user"])["id"])
    except Exception:
        return None


def _branch_key(office):
    for i, o in enumerate(OFFICES):
        if o["name"] == office:
            return str(i + 1)
    return "none"


MAX_SALARY = 1_000_000_000
PAY_KINDS = {"bonus": "Mukofot", "advance": "Avans"}


def pay_month(period) -> str:
    """"prev" = o'tgan oy, qolgan hollarda joriy oy (YYYY-MM)."""
    first = now().date().replace(day=1)
    return f"{(first - timedelta(days=1)) if period == 'prev' else first:%Y-%m}"


def salary_for(uid, ym: str) -> int:
    r = (db.execute("SELECT amount FROM salaries WHERE user_id=? AND month<=? ORDER BY month DESC LIMIT 1",
                    (uid, ym)).fetchone()
         or db.execute("SELECT amount FROM salaries WHERE user_id=? ORDER BY month LIMIT 1", (uid,)).fetchone())
    return r["amount"] if r else 0


def pay_summary(uid, ym: str) -> dict:
    """Qo'lga = oylik + bonus - jarimalar - avans."""
    like = ym + "-%"

    def total(sql, *extra):
        return db.execute(sql, (uid, like, *extra)).fetchone()[0] or 0

    ops = "SELECT SUM(amount) FROM pay_ops WHERE user_id=? AND date LIKE ? AND cancelled=0 AND kind=?"
    salary = salary_for(uid, ym)
    bonus, advance = total(ops, "bonus"), total(ops, "advance")
    fines = (total("SELECT SUM(amount) FROM fines WHERE user_id=? AND date LIKE ?")
             + total("SELECT SUM(amount) FROM manual_fines WHERE user_id=? AND date LIKE ? AND cancelled=0"))
    return {"month": f"{ym[5:]}.{ym[:4]}", "salary": salary, "bonus": bonus, "advance": advance,
            "fines": fines, "net": salary + bonus - fines - advance}


def pay_range(body):
    """Open App so'rovidan (date_from, date_to) ni oladi; bo'lmasa period (cur/prev) bo'yicha butun oy.
    Qaytaradi: (d1, d2) 'YYYY-MM-DD' yoki None (sana noto'g'ri)."""
    f, t = body.get("date_from"), body.get("date_to")
    if f and t:
        try:
            a = datetime.strptime(str(f), "%Y-%m-%d").date()
            b = datetime.strptime(str(t), "%Y-%m-%d").date()
        except ValueError:
            return None
        if a > b or (b - a).days > 366:
            return None
        return a.strftime("%Y-%m-%d"), b.strftime("%Y-%m-%d")
    ym = pay_month(body.get("period"))
    first = datetime.strptime(ym + "-01", "%Y-%m-%d").date()
    nxt = (first.replace(day=28) + timedelta(days=4)).replace(day=1)
    last = min(nxt - timedelta(days=1), now().date()) if ym == f"{now():%Y-%m}" else nxt - timedelta(days=1)
    return first.strftime("%Y-%m-%d"), last.strftime("%Y-%m-%d")


def build_pay_file(wid: int, d1: str, d2: str) -> bytes:
    """Bitta ishchining hisob-kitobi d1..d2 (YYYY-MM-DD) oralig'i uchun: har bir yozuv sana, vaqt va izohi bilan."""
    u = get_user(wid)
    rows = []   # (sana, vaqt, turi, summa, izoh)
    for r in db.execute("SELECT * FROM pay_ops WHERE user_id=? AND date BETWEEN ? AND ? AND cancelled=0", (wid, d1, d2)):
        rows.append((r["date"], (r["created"] or "")[11:16], PAY_KINDS[r["kind"]], r["amount"], r["note"] or ""))
    for r in db.execute("SELECT * FROM manual_fines WHERE user_id=? AND date BETWEEN ? AND ? AND cancelled=0", (wid, d1, d2)):
        rows.append((r["date"], (r["created"] or "")[11:16], "Jarima", r["amount"], r["reason"] or ""))
    for r in db.execute("SELECT * FROM fines WHERE user_id=? AND date BETWEEN ? AND ? AND amount>0", (wid, d1, d2)):
        rows.append((r["date"], "", "Jarima", r["amount"],
                     {"late": "Kech qolgan", "lunch": "Abetdan kech qolgan"}.get(r["kind"], "Kelmagan")))
    bonus = sum(r[3] for r in rows if r[2] == "Mukofot")
    advance = sum(r[3] for r in rows if r[2] == "Avans")
    fines = sum(r[3] for r in rows if r[2] == "Jarima")
    # Oylik maosh kunlarga proporsional: har bir oy uchun (oylik × shu oyga tushgan kunlar ÷ oydagi kunlar)
    a = datetime.strptime(d1, "%Y-%m-%d").date()
    b = datetime.strptime(d2, "%Y-%m-%d").date()
    salary_f, cur = 0.0, a
    while cur <= b:
        nxt = (cur.replace(day=28) + timedelta(days=4)).replace(day=1)
        month_last = nxt - timedelta(days=1)
        part_end = min(b, month_last)
        days_in = (part_end - cur).days + 1
        salary_f += salary_for(wid, f"{cur:%Y-%m}") * days_in / month_last.day
        cur = nxt
    salary = int(round(salary_f))
    total_days = (b - a).days + 1
    p = {"month": f"{d1[8:10]}.{d1[5:7]}.{d1[:4]} — {d2[8:10]}.{d2[5:7]}.{d2[:4]}",
         "salary": salary, "bonus": bonus, "advance": advance, "fines": fines,
         "net": salary + bonus - fines - advance}

    wb = Workbook()
    ws = wb.active
    ws.title = "Hisob-kitob"
    bold = Font(bold=True)
    ws.append([f"{u['name']} — {p['month']}"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(["Sana", "Vaqt", "Turi", "Summa (so'm)", "Izoh"])
    for c in ws[3]:
        c.fill, c.font = PatternFill("solid", fgColor="2F5597"), Font(bold=True, color="FFFFFF")
    for d, tm, kind, amount, note in sorted(rows):
        ws.append([f"{d[8:10]}.{d[5:7]}.{d[:4]}", tm, kind, amount, note])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"
        ws.cell(row=ws.max_row, column=5).alignment = Alignment(wrap_text=True, vertical="top")
    ws.append([])
    for label, key in (("Oylik maosh", "salary"), ("Mukofot", "bonus"), ("Jarimalar", "fines"),
                       ("Avans", "advance"), ("QO'LGA TEGADI", "net")):
        ws.append(["", "", label if key != "salary" else f"Oylik maosh ({total_days} kun)", p[key]])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"
    ws.cell(row=ws.max_row, column=3).font = ws.cell(row=ws.max_row, column=4).font = bold
    for col, width in zip("ABCDE", (13, 8, 18, 16, 50)):
        ws.column_dimensions[col].width = width
    _no_formulas(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def webapp_data(scope, period: str) -> dict:
    finalize_absences()
    t = now()
    if period == "today":
        d1 = d2 = t.strftime("%Y-%m-%d")
        label = f"Bugun — {t:%d.%m.%Y}"
    else:
        first = t.date().replace(day=1)
        if period == "prev":
            last_prev = first - timedelta(days=1)
            first, last = last_prev.replace(day=1), last_prev
        else:
            last = t.date()
        d1, d2 = first.strftime("%Y-%m-%d"), last.strftime("%Y-%m-%d")
        label = f"{first:%d.%m.%Y} — {last:%d.%m.%Y}"
    rows = db.execute("""
        SELECT u.id, u.name, u.dept_id, u.office, u.work_start, u.work_end,
          (SELECT COUNT(*) FROM attendance a WHERE a.user_id=u.id AND a.date BETWEEN :a AND :b AND a.late_min>0) AS late_cnt,
          (SELECT COALESCE(SUM(a.late_min),0) FROM attendance a WHERE a.user_id=u.id AND a.date BETWEEN :a AND :b AND a.late_min>0) AS late_min,
          (SELECT COALESCE(SUM(f.amount),0) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='late') AS late_f,
          (SELECT COALESCE(SUM(f.amount),0) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='lunch') AS lunch_f,
          (SELECT COUNT(*) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='absent' AND f.amount>0) AS abs_cnt,
          (SELECT COALESCE(SUM(f.amount),0) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='absent') AS abs_f,
          (SELECT COALESCE(SUM(g.amount),0) FROM manual_fines g WHERE g.user_id=u.id AND g.date BETWEEN :a AND :b AND g.cancelled=0) AS man_f
        FROM users u WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d) ORDER BY u.name""",
                      {"a": d1, "b": d2, "d": scope_param(scope)}).fetchall()
    today = t.strftime("%Y-%m-%d")
    leave_today = {r["user_id"] for r in db.execute(
        "SELECT user_id FROM leave_requests WHERE date=? AND status='approved'", (today,))}
    att = {r["user_id"]: r for r in db.execute(
        "SELECT user_id, in_time, out_time, late_min, in_noacc, lunch_out, lunch_in, lunch_late FROM attendance WHERE date=?", (today,))}
    workers = []
    for r in rows:
        s, e_end = user_schedule(r)
        a = att.get(r["id"])
        if a:
            def _mins(x):
                return int(x[:2]) * 60 + int(x[3:5])
            in_t = a["in_time"] or ""
            # + = erta keldi, - = kech keldi
            in_delta = -a["late_min"] if a["late_min"] > 0 else max(0, _mins(f"{s:%H:%M}") - _mins(in_t)) if in_t else 0
            out_t = (a["out_time"] or "")[:5]
            # + = ish vaqtidan keyin ketdi, - = vaqtidan oldin ketdi
            out_delta = (_mins(out_t) - _mins(f"{e_end:%H:%M}")) if out_t else 0
            st = {"state": "late" if a["late_min"] > 0 else "ok", "in": in_t[:5],
                  "late": a["late_min"], "in_delta": in_delta, "out": out_t, "out_delta": out_delta,
                  "noacc": int(a["in_noacc"] or 0), "lunch": lunch_text(a),
                  "lunch_out": (a["lunch_out"] or "")[:5], "lunch_in": (a["lunch_in"] or "")[:5]}
        elif not is_workday(t.date()):
            st = {"state": "off"}
        elif r["id"] in leave_today:
            st = {"state": "leave"}
        else:
            st = {"state": "wait" if t.time() <= s else "abs"}
        workers.append({
            "id": r["id"], "name": r["name"], "dept": dept_name(r["dept_id"]),
            "branch": _branch_key(r["office"]),
            "late_cnt": r["late_cnt"], "late_min": r["late_min"], "late_f": r["late_f"], "lunch_f": r["lunch_f"],
            "abs_cnt": r["abs_cnt"], "abs_f": r["abs_f"], "man_f": r["man_f"],
            "total": r["late_f"] + r["lunch_f"] + r["abs_f"] + r["man_f"], "today": st,
            "pay": pay_summary(r["id"], pay_month(period)),
            "bonus_left": bonus_left(r["id"], d1[:7])})   # tanlangan davr oyi uchun (o'tgan oyda ham to'g'ri chiqsin)
    branches = [{"key": str(i + 1), "label": o["name"], "name": o["name"]}
            for i, o in enumerate(OFFICES)]
    branches.append({"key": "none", "label": "Filial yo'q", "name": "Filial belgilanmagan"})
    return {"workers": workers, "branches": branches, "period_label": label,
            "updated": t.strftime("%H:%M"), "today": t.strftime("%Y-%m-%d"),
            "late_fine": get_late_fine(), "absent_fine": get_absent_fine(), "bonus_min": get_bonus_min(), "lunch_min": get_lunch_min(), "lunch_fine": get_lunch_fine(),
            "holidays": sorted(d for d in EXTRA_HOLIDAYS if d >= t.strftime("%Y-%m-%d")),
            "guard": {"days": [(t.date() + timedelta(days=k)).strftime("%Y-%m-%d") for k in range(GUARD_DAYS)],
                      "items": [{"date": k, "office": o, "id": e["u"]}
                                for k, day in sorted(load_guard().items()) if k >= t.strftime("%Y-%m-%d")
                                for o, e in day.items()]},
            "anns": [{"ts": f"{r['ts'][8:10]}.{r['ts'][5:7]} {r['ts'][11:16]}", "branches": r["branches"] or "",
                      "text": (r["text"] or "")[:200], "sent": r["sent"], "total": r["total"]}
                     for r in db.execute("SELECT * FROM announcements ORDER BY id DESC LIMIT 10")]}


def log_announcement(admin_id, names, text, total, sent=None):
    """E'lonni tarixga yozadi (sent=None — hali yuborilmoqda). Qaytaradi: yozuv raqami."""
    a = db.execute("SELECT name FROM users WHERE id=?", (admin_id,)).fetchone()
    cur = db.execute("INSERT INTO announcements(ts,admin_id,admin_name,branches,text,total,sent) VALUES(?,?,?,?,?,?,?)",
                     (now().strftime("%Y-%m-%d %H:%M:%S"), admin_id, a["name"] if a else NAME_CACHE.get(admin_id, ""),
                      names, text[:1000], total, sent))
    db.commit()
    return cur.lastrowid


_BG_TASKS = set()


async def run_announcement(admin_id, ann_id, rec, item, names):
    ok, bad = 0, []
    for r in rec:
        try:
            await ann_send(r["id"], item)
            ok += 1
        except Exception:
            bad.append(r["name"])
        await asyncio.sleep(0.06)
    db.execute("UPDATE announcements SET sent=? WHERE id=?", (ok, ann_id))
    db.commit()
    audit(admin_id, "announce", None, f"{names}: {ok}/{len(rec)} ta")
    text = f"✅ E'lon yuborildi: <b>{ok} ta ishchiga</b> ({esc(names)})."
    if bad:
        text += "\n⚠️ Yetib bormadi: " + esc(", ".join(bad)) + "\n(botni bloklagan yoki /start bosmagan bo'lishi mumkin)"
    try:
        await bot.send_message(admin_id, text, parse_mode="HTML")
    except Exception:
        pass


async def webapp_announce(admin_id, body) -> dict:
    """Open App ichidan e'lon yuborish (matn). Yuborish fonda ketadi, natija botga yoziladi."""
    text = str(body.get("text", "")).strip()
    if len(text) < 2:
        return {"ok": False, "message": "E'lon matnini yozing."}
    if len(text) > 3500:
        return {"ok": False, "message": "E'lon juda uzun (3500 belgigacha)."}
    keys = body.get("branches")
    offs = dict(configured_offices())
    picked = set()
    for k in keys if isinstance(keys, list) else []:
        try:
            i = int(k) - 1
        except (TypeError, ValueError):
            continue
        if i in offs:
            picked.add(i)
    if not picked:
        return {"ok": False, "message": "Kamida bitta filialni tanlang."}
    rec = ann_recipients(admin_id, picked)
    if not rec:
        return {"ok": False, "message": "Tanlangan filiallarda ishchi yo'q."}
    names = ", ".join(offs[i]["name"] for i in sorted(picked))
    ann_id = log_announcement(admin_id, names, text, len(rec))
    item = {"ctype": "text", "html": esc(text), "chat_id": admin_id, "msg_id": 0}
    task = asyncio.create_task(run_announcement(admin_id, ann_id, rec, item, names))
    _BG_TASKS.add(task)
    task.add_done_callback(_BG_TASKS.discard)
    return {"ok": True, "message": f"📢 E'lon yuborilmoqda ({len(rec)} ta ishchi). Natija botga yoziladi."}


async def webapp_action(admin_id, scope, body) -> dict:
    """Open App ichidan: ishchini o'chirish, jarima yozish, filialni o'zgartirish."""
    action = body.get("action")
    if action == "announce":
        return await webapp_announce(admin_id, body)
    if action == "report_xlsx":
        month = now().strftime("%Y-%m")
        try:
            data = await asyncio.to_thread(build_report, scope, month)
            await bot.send_document(admin_id, BufferedInputFile(data, filename=f"davomat_{month}.xlsx"),
                                    caption=f"📊 {month} oyi hisoboti")
        except Exception:
            logging.exception("Open App: Excel hisobot yuborilmadi")
            return {"ok": False, "message": "Hisobotni yuborib bo'lmadi. Qayta urinib ko'ring."}
        return {"ok": True, "message": "✅ Excel hisobot bot chatiga yuborildi"}
    if action == "fines_setting":
        try:
            late_v = int(body.get("late_fine"))
            abs_v = int(body.get("absent_fine"))
        except (TypeError, ValueError):
            return {"ok": False, "message": "Summa noto'g'ri."}
        if not (0 <= late_v <= MAX_MANUAL_FINE and 0 <= abs_v <= MAX_MANUAL_FINE):
            return {"ok": False, "message": f"Summa 0 dan {money(MAX_MANUAL_FINE)} gacha bo'lsin."}
        if abs_v > 0 and get_absent_fine() <= 0:
            meta_set("absent_fine_since", now().strftime("%Y-%m-%d"))   # orqaga qarab jarima yozilmasin
        meta_set("late_fine_min", str(late_v))
        meta_set("absent_fine", str(abs_v))
        audit(admin_id, "fines_setting", None, f"kech qolish={late_v}, kelmagan={abs_v}")
        return {"ok": True, "message": f"✅ Kechikish: har daqiqaga {money(late_v)}, kelmagan: {money(abs_v)}"}
    if action == "lunch_setting":
        try:
            lunch_v = int(body.get("lunch_min"))
        except (TypeError, ValueError):
            return {"ok": False, "message": "Qiymat noto'g'ri."}
        if not (1 <= lunch_v <= 480):
            return {"ok": False, "message": "Abet vaqti 1 daqiqadan 8 soatgacha bo'lsin."}
        lunch_f = get_lunch_fine()
        if body.get("lunch_fine") is not None:
            try:
                lunch_f = int(body.get("lunch_fine"))
            except (TypeError, ValueError):
                return {"ok": False, "message": "Jarima summasi noto'g'ri."}
            if not (0 <= lunch_f <= MAX_MANUAL_FINE):
                return {"ok": False, "message": f"Summa 0 dan {money(MAX_MANUAL_FINE)} gacha bo'lsin."}
        meta_set("lunch_min", str(lunch_v))
        meta_set("lunch_fine_min", str(lunch_f))
        audit(admin_id, "lunch_setting", None, f"abet vaqti {fmt_min(lunch_v)}, kechiksa har daqiqaga {lunch_f}")
        return {"ok": True, "message": f"✅ Abet vaqti: {fmt_min(lunch_v)} · kechiksa har daqiqaga {money(lunch_f)}"}
    if action == "bonus_setting":
        try:
            bonus_v = int(body.get("bonus_min"))
        except (TypeError, ValueError):
            return {"ok": False, "message": "Qiymat noto'g'ri."}
        if not (0 <= bonus_v <= 6000):
            return {"ok": False, "message": "Bonus vaqt 0 dan 100 soatgacha bo'lsin."}
        meta_set("bonus_min", str(bonus_v))
        audit(admin_id, "bonus_setting", None, f"oyiga {fmt_min(bonus_v)}" if bonus_v else "o'chirildi")
        return {"ok": True, "message": (f"✅ Bonus vaqt: oyiga {fmt_min(bonus_v)}" if bonus_v else "✅ Bonus vaqt o'chirildi")}
    if action == "guard_set":
        offs = {o["name"]: o for _, o in configured_offices()}
        oname = str(body.get("office", ""))
        if oname not in offs:
            return {"ok": False, "message": "Filial topilmadi."}
        try:
            ds = datetime.strptime(str(body.get("date", "")), "%Y-%m-%d").date()
        except ValueError:
            return {"ok": False, "message": "Sana noto'g'ri."}
        if not (0 <= (ds - now().date()).days < GUARD_DAYS):
            return {"ok": False, "message": f"Navbatchi faqat bugundan boshlab {GUARD_DAYS} kunga belgilanadi."}
        try:
            gid = int(body.get("worker") or 0)
        except (TypeError, ValueError):
            return {"ok": False, "message": "Ishchi noto'g'ri."}
        key, pretty = ds.strftime("%Y-%m-%d"), f"{ds:%d.%m.%Y}"
        g = load_guard()
        day = g.setdefault(key, {})
        old = day.get(oname)
        gu = None
        if gid:
            gu = get_user(gid)
            if (not gu or not can_manage(scope, gu)
                    or (gu["office"] or "").strip().casefold() != oname.strip().casefold()):
                return {"ok": False, "message": "Ishchi topilmadi yoki bu filialga tegishli emas."}
            if old and old["u"] == gid:
                return {"ok": True, "message": f"{gu['name']} allaqachon belgilangan."}
            day[oname] = {"u": gid, "s": 0}
        elif old:
            del day[oname]
        else:
            return {"ok": True, "message": "O'zgarish yo'q."}
        save_guard(g)
        audit(admin_id, "guard_set" if gid else "guard_del", gid or old["u"], f"{oname} {pretty}")
        if old and old.get("s") == 1 and old["u"] != gid:    # eski navbatchiga xabar allaqachon borgan bo'lsa
            try:
                await bot.send_message(old["u"], GUARD_CANCEL_TEXT.format(date=pretty, office=oname))
            except Exception:
                pass
        if not gid:
            return {"ok": True, "message": f"🗑 {oname} — {pretty} navbatchisi olib tashlandi"}
        note = ""
        if ds - now().date() == timedelta(days=1) and now().time() >= GUARD_REMIND_TIME:
            note = " Xabar vaqti o'tgan, hoziroq yuboriladi."
        else:
            note = f" Unga bir kun oldin soat {GUARD_REMIND_TIME:%H:%M} da xabar boradi."
        return {"ok": True, "message": f"✅ {gu['name']} — {pretty} kuni navbatchi.{note}"}
    if action in ("holiday_add", "holiday_del"):
        try:
            ds = datetime.strptime(str(body.get("date", "")), "%Y-%m-%d").strftime("%Y-%m-%d")
        except ValueError:
            return {"ok": False, "message": "Sana noto'g'ri."}
        days = set(EXTRA_HOLIDAYS)
        if action == "holiday_add":
            if len(days) >= 400:
                return {"ok": False, "message": "Bayram kunlari juda ko'p."}
            days.add(ds)
        else:
            days.discard(ds)
        save_holidays(days)
        removed = 0
        if action == "holiday_add":
            removed = db.execute("DELETE FROM fines WHERE date=? AND kind='absent' AND amount>0", (ds,)).rowcount
            db.commit()
        audit(admin_id, action, None, ds + (f" (o'chirilgan kelmaganlik jarimalari: {removed})" if removed else ""))
        return {"ok": True, "message": ("✅ Bayram kuni qo'shildi: " if action == "holiday_add" else "🗑 Olib tashlandi: ") + ds
                                       + (f" ({removed} ta kelmaganlik jarimasi o'chirildi)" if removed else "")}
    try:
        wid = int(body.get("user_id"))
    except (TypeError, ValueError):
        return {"ok": False, "message": "Ishchi topilmadi."}
    u = get_user(wid)
    if not u or not can_manage(scope, u):
        return {"ok": False, "message": "Ishchi topilmadi yoki allaqachon o'chirilgan."}
    if action in ("mfine_del", "mfine_edit"):
        try:
            g = db.execute("SELECT * FROM manual_fines WHERE id=? AND user_id=? AND cancelled=0",
                           (int(body.get("fine_id")), wid)).fetchone()
        except (TypeError, ValueError):
            g = None
        if not g:
            return {"ok": False, "message": "Jarima topilmadi."}
        if action == "mfine_del":
            db.execute("UPDATE manual_fines SET cancelled=1 WHERE id=?", (g["id"],))
            db.commit()
            audit(admin_id, "mfine_del", wid, f"{g['date']}: {money(g['amount'])}")
            return {"ok": True, "message": f"✅ Jarima o'chirildi: {money(g['amount'])}"}
        try:
            amount = int(body.get("amount"))
        except (TypeError, ValueError):
            amount = 0
        if not 1 <= amount <= MAX_MANUAL_FINE:
            return {"ok": False, "message": f"Summa 1 so'mdan {money(MAX_MANUAL_FINE)} gacha bo'lishi kerak."}
        db.execute("UPDATE manual_fines SET amount=? WHERE id=?", (amount, g["id"]))
        db.commit()
        audit(admin_id, "mfine_edit", wid, f"{g['date']}: {money(g['amount'])} → {money(amount)}")
        return {"ok": True, "message": f"✅ Jarima o'zgartirildi: {money(g['amount'])} → {money(amount)}"}
    if action in ("salary", "bonus", "advance", "pay_del"):
        ym = pay_month(body.get("period"))
        mm = f"{ym[5:]}.{ym[:4]}"
        if action == "pay_del":
            try:
                op = db.execute("SELECT * FROM pay_ops WHERE id=? AND user_id=? AND cancelled=0",
                                (int(body.get("op_id")), wid)).fetchone()
            except (TypeError, ValueError):
                op = None
            if not op:
                return {"ok": False, "message": "Yozuv topilmadi."}
            db.execute("UPDATE pay_ops SET cancelled=1 WHERE id=?", (op["id"],))
            db.commit()
            label = PAY_KINDS[op["kind"]]
            audit(admin_id, "pay_del", wid, f"{label} {money(op['amount'])}")
            return {"ok": True, "message": f"✅ {label} bekor qilindi: {money(op['amount'])}"}
        try:
            amount = int(body.get("amount"))
        except (TypeError, ValueError):
            amount = -1
        if not (0 if action == "salary" else 1) <= amount <= MAX_SALARY:
            return {"ok": False, "message": "Summa noto'g'ri."}
        if action == "salary":
            db.execute("INSERT OR REPLACE INTO salaries(user_id,month,amount) VALUES(?,?,?)", (wid, ym, amount))
            db.commit()
            audit(admin_id, "salary", wid, f"{mm}: {money(amount)}")
            return {"ok": True, "message": f"✅ {u['name']}: oylik {money(amount)} ({mm} dan)"}
        note = str(body.get("note", "")).strip()[:150]
        t = now()
        # o'tgan oy tanlangan bo'lsa, yozuv o'sha oyning oxirgi kuniga tushadi
        day = t.date() if ym == f"{t:%Y-%m}" else t.date().replace(day=1) - timedelta(days=1)
        db.execute("INSERT INTO pay_ops(user_id,date,kind,amount,note,by_admin,created) VALUES(?,?,?,?,?,?,?)",
                   (wid, day.strftime("%Y-%m-%d"), action, amount, note, admin_id, t.strftime("%Y-%m-%d %H:%M:%S")))
        db.commit()
        label = PAY_KINDS[action]
        audit(admin_id, action, wid, f"{mm}: {money(amount)} {note}".strip())
        msg = f"✅ {label} yozildi: {u['name']} — {money(amount)}"
        return {"ok": True, "message": msg}
    if action == "pay_file":
        rng = pay_range(body)
        if not rng:
            return {"ok": False, "message": "Sana noto'g'ri (boshlanish sanasi oxirgisidan keyin bo'lmasin, 1 yildan oshmasin)."}
        d1, d2 = rng
        to_worker = body.get("target") == "worker"
        safe = re.sub(r"[^\w\-]+", "_", u["name"] or str(wid))
        title = f"{d1[8:10]}.{d1[5:7]}.{d1[:4]} — {d2[8:10]}.{d2[5:7]}.{d2[:4]}"
        try:
            data = build_pay_file(wid, d1, d2)
            await bot.send_document(wid if to_worker else admin_id, BufferedInputFile(data, filename=f"{safe}_{d1}_{d2}.xlsx"),
                                    caption=f"📑 {u['name']} — {title} hisob-kitobi")
        except Exception:
            logging.exception("Ishchi hisob-kitob fayli yuborilmadi")
            if to_worker:
                return {"ok": False, "message": "Ishchiga yuborib bo'lmadi (u botni bloklagan bo'lishi mumkin). O'zingizga yuborib ko'ring."}
            return {"ok": False, "message": "Faylni yuborib bo'lmadi. Qayta urinib ko'ring."}
        audit(admin_id, "pay_file", wid, f"{title} → {'ishchiga' if to_worker else 'adminga'}")
        return {"ok": True, "message": f"✅ Excel fayl {u['name']}ga yuborildi" if to_worker else "✅ Excel fayl bot chatiga yuborildi"}
    if action == "delete":
        ok, msg = await purge_worker(wid, admin_id)
        return {"ok": ok, "message": msg + (" Excel fayl botga yuborildi." if ok else "")}
    if action == "cancel_fine":
        try:
            dt = datetime.strptime(str(body.get("date") or now().strftime("%Y-%m-%d")), "%Y-%m-%d").date()
        except ValueError:
            return {"ok": False, "message": "Sana noto'g'ri."}
        if abs((dt - now().date()).days) > 366:
            return {"ok": False, "message": "Sana juda uzoq (1 yildan oshmasin)."}
        ds, dd = dt.strftime("%Y-%m-%d"), dt.strftime("%d.%m.%Y")
        old = db.execute("SELECT COALESCE(SUM(amount),0) s FROM fines WHERE user_id=? AND date=?",
                         (wid, ds)).fetchone()["s"]
        restored = excuse_day(wid, ds)
        audit(admin_id, "fine_cancel", wid, f"{ds} ({money(old)})" + (f", bonus qaytdi {fmt_min(restored)}" if restored else ""))
        return {"ok": True, "message": f"✅ {u['name']}: {dd} kuni jarimasi o'chirildi" + (f" ({money(old)})" if old else " (o'sha kunda jarima yo'q edi)")
                + (f" · 🎁 bonus vaqt qaytarildi: {fmt_min(restored)}" if restored else "")}
    if action == "fine":
        amount = parse_amount(str(body.get("amount", "")))
        reason = str(body.get("reason", "")).strip()[:150]
        if not amount:
            return {"ok": False, "message": f"Summa noto'g'ri (1 dan {money(MAX_MANUAL_FINE)} gacha bo'lsin)."}
        if not reason:
            return {"ok": False, "message": "Sababini yozing."}
        t = now()
        cur = db.execute("INSERT INTO manual_fines(user_id,date,amount,reason,by_admin,created) VALUES(?,?,?,?,?,?)",
                         (wid, t.strftime("%Y-%m-%d"), amount, reason, admin_id, t.strftime("%Y-%m-%d %H:%M:%S")))
        db.commit()
        audit(admin_id, "fine_add", wid, f"{money(amount)} — {reason}")
        return {"ok": True, "message": f"✅ Jarima yozildi: {u['name']} — {money(amount)}"}
    if action == "schedule":
        if body.get("general"):
            db.execute("UPDATE users SET work_start=NULL, work_end=NULL WHERE id=?", (wid,))
            note = f"🕒 Ish vaqtingiz umumiy vaqtga qaytarildi: {WORK_START:%H:%M}–{WORK_END:%H:%M}."
            msg = f"✅ {u['name']}: umumiy ish vaqti ({WORK_START:%H:%M}–{WORK_END:%H:%M})"
        else:
            sch = parse_schedule(f"{body.get('start', '')}-{body.get('end', '')}")
            if not sch:
                return {"ok": False, "message": "Vaqt noto'g'ri: boshlanish tugashdan oldin bo'lsin."}
            st_, en_ = sch
            db.execute("UPDATE users SET work_start=?, work_end=? WHERE id=?",
                       (st_.strftime("%H:%M"), en_.strftime("%H:%M"), wid))
            note = f"🕒 Sizning ish vaqtingiz o'zgartirildi: {st_:%H:%M}–{en_:%H:%M}."
            msg = f"✅ {u['name']}: ish vaqti {st_:%H:%M}–{en_:%H:%M} qilib belgilandi"
        db.commit()
        audit(admin_id, "schedule", wid, msg)
        try:
            await bot.send_message(wid, note)
        except Exception:
            msg += " (ishchiga xabar yetmadi)"
        return {"ok": True, "message": msg}
    if action == "office":
        try:
            idx = int(body.get("office")) - 1
            off = OFFICES[idx] if idx >= 0 else None
        except (TypeError, ValueError, IndexError):
            off = None
        if not off:
            return {"ok": False, "message": "Filial topilmadi."}
        if off.get("lat") is None or off.get("lon") is None:
            return {"ok": False, "message": "Bu filialning koordinatasi hali yozilmagan (OFFICES)."}
        db.execute("UPDATE users SET office=? WHERE id=?", (off["name"], wid))
        db.commit()
        audit(admin_id, "office", wid, off["name"])
        return {"ok": True, "message": f"✅ {u['name']} — {off['name']} ga o'tkazildi"}
    return {"ok": False, "message": "Noma'lum amal."}


async def web_action(request):
    try:
        body = await request.json()
    except Exception:
        return web.json_response({"ok": False, "message": "bad request"}, status=400)
    if not isinstance(body, dict):
        return web.json_response({"ok": False, "error": "bad request", "message": "bad request"}, status=400)
    uid = _tg_user_id(str(body.get("initData", "")))
    scope = admin_scope(uid) if uid else None
    if scope is None:
        return web.json_response({"ok": False, "message": "Faqat adminlar uchun."}, status=403)
    return web.json_response(await webapp_action(uid, scope, body), headers={"Cache-Control": "no-store"})


def webapp_profile(scope, body):
    """Ishchi profili: oxirgi 7 kunlik davomat/jarima va ish vaqti."""
    try:
        u = get_user(int(body.get("user_id")))
    except (TypeError, ValueError):
        u = None
    if not u or not can_manage(scope, u):
        return None
    finalize_absences()
    t = now()
    today = t.date()
    d1 = (today - timedelta(days=6)).strftime("%Y-%m-%d")
    d2 = today.strftime("%Y-%m-%d")
    uid = u["id"]
    s_, e_ = user_schedule(u)
    names = ["Du", "Se", "Ch", "Pa", "Ju", "Sh", "Ya"]
    att = {r["date"]: r for r in db.execute(
        "SELECT date, in_time, late_min, lunch_out, lunch_in, lunch_late FROM attendance WHERE user_id=? AND date BETWEEN ? AND ?", (uid, d1, d2))}
    fine_by_day = {}
    for r in db.execute("SELECT date, amount FROM fines WHERE user_id=? AND date BETWEEN ? AND ?", (uid, d1, d2)):
        fine_by_day[r["date"]] = fine_by_day.get(r["date"], 0) + r["amount"]
    for r in db.execute("SELECT date, amount FROM manual_fines WHERE user_id=? AND cancelled=0 AND date BETWEEN ? AND ?",
                        (uid, d1, d2)):
        fine_by_day[r["date"]] = fine_by_day.get(r["date"], 0) + r["amount"]
    leave_days = {r["date"] for r in db.execute(
        "SELECT date FROM leave_requests WHERE user_id=? AND status='approved' AND date BETWEEN ? AND ?", (uid, d1, d2))}
    days = []
    for back in range(0, 7):
        d = today - timedelta(days=back)
        ds = d.strftime("%Y-%m-%d")
        a = att.get(ds)
        if a:
            st = "late" if a["late_min"] > 0 else "ok"
        elif not is_workday(d):
            st = "off"
        elif ds in leave_days:
            st = "leave"
        elif ds <= (u["created"] or "0000-00-00") and d != today:
            st = "none"
        elif d == today:
            st = "wait"
        else:
            st = "abs"
        days.append({"label": f"{names[d.weekday()]} {d:%d.%m}", "state": st,
                     "in": (a["in_time"] or "")[:5] if a else "", "late": a["late_min"] if a else 0, "lunch": lunch_text(a) if a else "",
                     "fine": fine_by_day.get(ds, 0)})
    one = lambda q: db.execute(q, (uid, d1, d2)).fetchone()[0] or 0
    late_f = one("SELECT SUM(amount) FROM fines WHERE user_id=? AND kind='late' AND date BETWEEN ? AND ?")
    lunch_f = one("SELECT SUM(amount) FROM fines WHERE user_id=? AND kind='lunch' AND date BETWEEN ? AND ?")
    abs_f = one("SELECT SUM(amount) FROM fines WHERE user_id=? AND kind='absent' AND date BETWEEN ? AND ?")
    man_f = one("SELECT SUM(amount) FROM manual_fines WHERE user_id=? AND cancelled=0 AND date BETWEEN ? AND ?")
    week = {"late_cnt": one("SELECT COUNT(*) FROM attendance WHERE user_id=? AND late_min>0 AND date BETWEEN ? AND ?"),
            "late_min": one("SELECT SUM(late_min) FROM attendance WHERE user_id=? AND late_min>0 AND date BETWEEN ? AND ?"),
            "abs_cnt": one("SELECT COUNT(*) FROM fines WHERE user_id=? AND kind='absent' AND amount>0 AND date BETWEEN ? AND ?"),
            "late_f": late_f, "lunch_f": lunch_f, "abs_f": abs_f, "man_f": man_f,
            "total": late_f + lunch_f + abs_f + man_f}
    ym = pay_month(body.get("period"))
    ops = [{"id": r["id"], "kind": r["kind"], "amount": r["amount"], "note": r["note"] or "",
            "date": f"{r['date'][8:10]}.{r['date'][5:7]} {(r['created'] or '')[11:16]}"}
           for r in db.execute("SELECT * FROM pay_ops WHERE user_id=? AND date LIKE ? AND cancelled=0 "
                               "ORDER BY date, id", (uid, ym + "-%"))]
    mfines = [{"id": r["id"], "amount": r["amount"], "reason": r["reason"] or "",
               "date": f"{r['date'][8:10]}.{r['date'][5:7]} {(r['created'] or '')[11:16]}"}
              for r in db.execute("SELECT * FROM manual_fines WHERE user_id=? AND date LIKE ? AND cancelled=0 "
                                  "ORDER BY date, id", (uid, ym + "-%"))]
    # Shu oydagi BARCHA pul yozuvlari sana bo'yicha: avans, bonus, qo'lda va avtomatik jarimalar
    att_m = {r["date"]: r for r in db.execute(
        "SELECT date, late_min, lunch_late FROM attendance WHERE user_id=? AND date LIKE ?", (uid, ym + "-%"))}
    ledger = []

    def _lg(ds, tm, kind, amount, note="", rid=0):
        ledger.append({"sort": f"{ds} {tm or '00:00'}", "kind": kind, "amount": amount, "note": note, "id": rid,
                       "date": f"{ds[8:10]}.{ds[5:7]}" + (f" {tm}" if tm else "")})

    for r in db.execute("SELECT * FROM pay_ops WHERE user_id=? AND date LIKE ? AND cancelled=0", (uid, ym + "-%")):
        _lg(r["date"], (r["created"] or "")[11:16], r["kind"], r["amount"], r["note"] or "", r["id"])
    for r in db.execute("SELECT * FROM manual_fines WHERE user_id=? AND date LIKE ? AND cancelled=0", (uid, ym + "-%")):
        _lg(r["date"], (r["created"] or "")[11:16], "mfine", r["amount"], r["reason"] or "", r["id"])
    for r in db.execute("SELECT date, kind, amount FROM fines WHERE user_id=? AND date LIKE ? AND amount>0", (uid, ym + "-%")):
        a_ = att_m.get(r["date"])
        note = ""
        if r["kind"] == "late" and a_ and a_["late_min"]:
            note = f"{a_['late_min']} daqiqa kech kelgan"
        elif r["kind"] == "lunch" and a_ and a_["lunch_late"]:
            note = f"abetdan {a_['lunch_late']} daqiqa kech qaytgan"
        elif r["kind"] == "absent":
            note = "ishga kelmagan"
        _lg(r["date"], "", r["kind"], r["amount"], note)
    ledger.sort(key=lambda g: g["sort"], reverse=True)   # eng yangisi tepada
    for g in ledger:
        g.pop("sort")
    return {"id": uid, "mfines": mfines, "ledger": ledger, "name": u["name"], "dept": dept_name(u["dept_id"]), "branch": _branch_key(u["office"]),
            "week": week, "days": days, "pay": pay_summary(uid, ym), "ops": ops,
            "schedule": {"start": f"{s_:%H:%M}", "end": f"{e_:%H:%M}",
                         "custom": bool(u["work_start"] and u["work_end"]),
                         "gstart": f"{WORK_START:%H:%M}", "gend": f"{WORK_END:%H:%M}"}}


async def web_worker(request):
    try:
        body = await request.json()
    except Exception:
        return web.json_response({"error": "bad request"}, status=400)
    if not isinstance(body, dict):
        return web.json_response({"ok": False, "error": "bad request", "message": "bad request"}, status=400)
    uid = _tg_user_id(str(body.get("initData", "")))
    scope = admin_scope(uid) if uid else None
    if scope is None:
        return web.json_response({"error": "forbidden"}, status=403)
    prof = webapp_profile(scope, body)
    if prof is None:
        return web.json_response({"error": "not found"}, status=404)
    return web.json_response(prof, headers={"Cache-Control": "no-store"})


async def web_health(request):
    return web.Response(text="ok", headers={"Cache-Control": "no-store"})


_PAGE_RAW = WEBAPP_HTML.encode("utf-8")
_PAGE_GZ = gzip.compress(_PAGE_RAW, 9)
_PAGE_ETAG = '"%s"' % hashlib.sha256(_PAGE_RAW).hexdigest()[:16]


async def web_index(request):
    # Sahifa siqib beriladi va telefonda saqlanadi: qayta ochilganda faqat "o'zgarmadimi?" deb so'raladi
    headers = {"Cache-Control": "no-cache", "ETag": _PAGE_ETAG, "Vary": "Accept-Encoding"}
    if request.headers.get("If-None-Match", "").removeprefix("W/") == _PAGE_ETAG:
        return web.Response(status=304, headers=headers)
    body = _PAGE_RAW
    if "gzip" in request.headers.get("Accept-Encoding", ""):
        body, headers["Content-Encoding"] = _PAGE_GZ, "gzip"
    return web.Response(body=body, content_type="text/html", charset="utf-8", headers=headers)


async def web_api(request):
    try:
        body = await request.json()
    except Exception:
        return web.json_response({"error": "bad request"}, status=400)
    if not isinstance(body, dict):
        return web.json_response({"ok": False, "error": "bad request", "message": "bad request"}, status=400)
    uid = _tg_user_id(str(body.get("initData", "")))
    scope = admin_scope(uid) if uid else None
    if scope is None:
        return web.json_response({"error": "forbidden"}, status=403)
    period = body.get("period") if body.get("period") in ("today", "month", "prev") else "month"
    resp = web.json_response(webapp_data(scope, period), headers={"Cache-Control": "no-store"})
    resp.enable_compression()
    return resp


def find_cloudflared():
    """cloudflared dasturini topadi; topilmasa o'zi yuklab oladi (Windows/Linux)."""
    exe = shutil.which("cloudflared")
    if exe:
        return exe
    here = os.path.dirname(os.path.abspath(__file__))
    sysname, mach = platform.system(), platform.machine().lower()
    if sysname == "Windows":
        name, asset = "cloudflared.exe", "cloudflared-windows-amd64.exe"
    elif sysname == "Linux":
        arch = "arm64" if mach in ("aarch64", "arm64") else ("arm" if mach.startswith("arm") else "amd64")
        name, asset = "cloudflared", f"cloudflared-linux-{arch}"
    else:
        logging.warning("⚠️ cloudflared ni qo'lda o'rnating (Mac: brew install cloudflared).")
        return None
    path = os.path.join(here, name)
    if not os.path.exists(path):
        url = f"https://github.com/cloudflare/cloudflared/releases/latest/download/{asset}"
        logging.info("cloudflared yuklab olinmoqda (bir marta)…")
        try:
            urllib.request.urlretrieve(url, path + ".part")
            os.replace(path + ".part", path)
            os.chmod(path, os.stat(path).st_mode | stat.S_IEXEC)
        except Exception:
            logging.exception("cloudflared ni yuklab bo'lmadi")
            return None
    return path


_TUNNEL_NEW = [""]   # eng oxirgi ochilgan tunnel manzili (tayyor bo'lguncha adminlarga yuborilmaydi)
_APP_READY = [None]   # asyncio.Event: Open App manzili tayyor bo'lganda belgilanadi (bot shundan keyin /start larga javob bera boshlaydi)


def _mark_app_ready():
    if _APP_READY[0] is not None:
        _APP_READY[0].set()


def _dns_resolves(host: str, server: str = "1.1.1.1", port: int = 53):
    """Nomni to'g'ridan-to'g'ri ochiq DNS (1.1.1.1) dan so'raydi — kompyuterning DNS keshiga tegmaydi.
    True = nom bor, False = nom hali yo'q, None = bilib bo'lmadi (UDP 53 yopiq)."""
    try:
        qid = random.randint(0, 65535)
        q = struct.pack(">HHHHHH", qid, 0x0100, 1, 0, 0, 0)
        q += b"".join(bytes([len(x)]) + x.encode() for x in host.split(".")) + b"\x00" + struct.pack(">HH", 1, 1)
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sk:
            sk.settimeout(2.5)
            sk.sendto(q, (server, port))
            data, _ = sk.recvfrom(1500)
        if len(data) < 12 or struct.unpack(">H", data[:2])[0] != qid:
            return None
        rcode = data[3] & 0x0F
        ancount = struct.unpack(">H", data[6:8])[0]
        return rcode == 0 and ancount > 0
    except Exception:
        return None


def _url_ready(url: str) -> bool:
    # Avval ochiq DNS dan so'raymiz: nom hali yaratilmagan bo'lsa Windows keshiga «topilmadi» deb yozib qo'ymaymiz
    host = urlparse(url).hostname or ""
    if host and _dns_resolves(host) is False:
        return False
    try:
        with urllib.request.urlopen(url + "/health", timeout=8) as r:
            return r.status == 200
    except Exception:
        return False


def _diagnose(url: str) -> str:
    """Tunnel nega tekshiruvdan o'tmaganini aniqlaydi."""
    host = urlparse(url).hostname or ""
    pub = _dns_resolves(host)
    if pub is False:
        return "not_published"
    try:
        socket.getaddrinfo(host, 443)
    except OSError:
        return "system_dns" if pub else "unknown"
    return "tunnel"


def _flush_dns():
    if os.name == "nt":
        try:
            subprocess.run(["ipconfig", "/flushdns"], capture_output=True, timeout=8, creationflags=0x08000000)
        except Exception:
            pass


async def announce_when_ready(url: str, notify: bool = True):
    """Tunnel manzili internetda haqiqatan ochilguncha kutadi, shundan keyingina adminlarga tugmani beradi.
    (Aks holda «ERR_NAME_NOT_RESOLVED» — sahifa topilmadi — xatosi chiqadi.)"""
    global WEBAPP_URL
    ready = False
    for _ in range(60):   # ~1 daqiqagacha kutamiz (har soniyada tekshiramiz)
        if url != _TUNNEL_NEW[0]:
            return   # yangiroq tunnel ochildi
        if await asyncio.to_thread(_url_ready, url):
            ready = True
            break
        await asyncio.sleep(1)
    if url != _TUNNEL_NEW[0]:
        return
    why = ""
    if not ready:
        why = await asyncio.to_thread(_diagnose, url)
        logging.warning("⚠️ Tunnel manzili 1 daqiqada tekshiruvdan o'tmadi: %s (sabab: %s). ", url, why)
        if why == "system_dns":
            for uid in admin_recipients():
                try:
                    await bot.send_message(uid, "⚠️ Bot ishlayotgan kompyuterning DNS sozlamasi Open App manzilini topa olmayapti.\n\n"
                                                "Yechim: Windows → Sozlamalar → Tarmoq → Wi‑Fi/Ethernet → DNS server ni "
                                                "qo'lda 1.1.1.1 va 8.8.8.8 ga o'zgartiring. Keyin botni qayta ishga tushiring.")
                except Exception:
                    pass
        if why == "not_published":
            return   # manzil internetda hali yo'q — tugma berilmaydi
        # Manzil ochiq DNS da bor yoki bilib bo'lmadi: faqat shu kompyuter tekshira olmayapti.
        # Telefondan ochilishi mumkin, shuning uchun tugma baribir beriladi.
    await asyncio.to_thread(_flush_dns)
    WEBAPP_URL = url
    logging.info("📊 Open App manzili tayyor: %s", WEBAPP_URL)
    for uid in admin_recipients():
        await set_app_button(uid)
        kb = app_inline_button()
        if kb and notify:
            try:
                await bot.send_message(uid, "🔄 Open App manzili yangilandi. Quyidagi tugma bilan oching 👇",
                                       reply_markup=kb)
            except Exception:
                pass
    _mark_app_ready()


_HERE = os.path.dirname(os.path.abspath(__file__))
TUNNEL_FILE = os.path.join(_HERE, "tunnel_url.txt")   # (avtomatik) ishlayotgan tunnel manzili va jarayon raqami
TUNNEL_LOG = os.path.join(_HERE, "tunnel.log")


def _read_saved_tunnel():
    try:
        with open(TUNNEL_FILE, encoding="utf-8") as f:
            lines = f.read().split()
        return lines[0], (int(lines[1]) if len(lines) > 1 else 0)
    except Exception:
        return "", 0


def _kill_pid(pid: int):
    if pid > 0:
        try:
            os.kill(pid, signal.SIGTERM)
        except Exception:
            pass


def _tunnel_log_text() -> str:
    try:
        with open(TUNNEL_LOG, encoding="utf-8", errors="ignore") as f:
            return f.read()
    except OSError:
        return ""


def _spawn_quick_tunnel(exe: str, protocol: str = "http2"):
    """cloudflared ni BOTDAN MUSTAQIL (alohida jarayon) qilib ishga tushiradi — bot qayta yonsa ham tunnel va manzil o'zgarmaydi.
    Manzil chiqqach, tunnel Cloudflare'ga HAQIQATAN ulanganini ham tekshiradi. Qaytaradi: (manzil, pid, xato_sababi)."""
    log = open(TUNNEL_LOG, "wb")
    kw = {}
    if os.name == "nt":
        kw["creationflags"] = 0x00000008 | 0x00000200   # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    else:
        kw["start_new_session"] = True
    proc = subprocess.Popen([exe, "tunnel", "--url", f"http://127.0.0.1:{WEBAPP_PORT}", "--no-autoupdate",
                             "--protocol", protocol], stdout=log, stderr=log, stdin=subprocess.DEVNULL, **kw)
    url = ""
    deadline = _time.time() + 60
    while _time.time() < deadline:
        _time.sleep(0.5)
        txt = _tunnel_log_text()
        if not url:
            for mm in re.finditer(r"https://[a-z0-9-]+\.trycloudflare\.com", txt):
                if mm.group(0) != "https://api.trycloudflare.com":
                    url = mm.group(0)
                    deadline = _time.time() + 30   # endi Cloudflare'ga ulanishini 30 soniya kutamiz
                    break
        if url and "Registered tunnel connection" in txt:
            with open(TUNNEL_FILE, "w", encoding="utf-8") as f:
                f.write(f"{url}\n{proc.pid}\n")
            _TUNNEL_PROC[0] = proc
            return url, proc.pid, ""
        if proc.poll() is not None:
            break
    errs = [ln.strip() for ln in _tunnel_log_text().splitlines() if " ERR " in ln or "error" in ln.lower()]
    reason = (errs[-1] if errs else ("manzil chiqmadi" if not url else "Cloudflare'ga ulanmadi"))[-300:]
    _kill_pid(proc.pid)
    return "", 0, reason


_TUNNEL_WARNED = [False]
_TUNNEL_PROC = [None]   # shu ishga tushirishda ochilgan cloudflared jarayoni


async def quick_tunnel_loop(exe: str):
    """Avval oldingi tunnel hali ishlayaptimi tekshiradi (ishlasa — darrov o'sha manzil), bo'lmasa yangisini ochadi."""
    while True:
        url, pid = _read_saved_tunnel()
        reused = bool(url) and await asyncio.to_thread(_url_ready, url)
        if not reused:
            _kill_pid(pid)
            reason = ""
            for proto in ("http2", "quic"):
                url, pid, reason = await asyncio.to_thread(_spawn_quick_tunnel, exe, proto)
                if url:
                    break
                logging.warning("⚠️ Tunnel (%s) ulanmadi: %s", proto, reason)
            if not url:
                if not _TUNNEL_WARNED[0]:
                    _TUNNEL_WARNED[0] = True
                    for uid in admin_recipients():
                        try:
                            await bot.send_message(uid, "⚠️ Open App ishlamayapti: bot Cloudflare serveriga ulana olmayapti.\n\n"
                                                        f"Texnik sabab: {reason}\n\n"
                                                        "Odatda internet provayderi yoki antivirus/brandmauer Cloudflare ulanishini to'sganda shunday bo'ladi. "
                                                        "Kompyuterni telefon hotspot (boshqa internet) ga ulab sinab ko'ring.")
                        except Exception:
                            pass
                await asyncio.sleep(15)
                continue
            logging.info("Tunnel ochildi va Cloudflare'ga ulandi: %s", url)
        else:
            logging.info("♻️ Oldingi tunnel ishlayapti — o'sha manzil qayta ishlatiladi: %s", url)
        _TUNNEL_NEW[0] = url
        await announce_when_ready(url, notify=not reused)
        fails, seen_ok = 0, False
        host = urlparse(url).hostname or ""
        while fails < 3:
            await asyncio.sleep(20)
            if _TUNNEL_PROC[0] is not None and _TUNNEL_PROC[0].poll() is not None:
                break   # cloudflared to'xtab qolgan
            if await asyncio.to_thread(_url_ready, url):
                fails, seen_ok = 0, True
            elif seen_ok or await asyncio.to_thread(_dns_resolves, host) is False:
                fails += 1   # bu kompyuter umuman tekshira olmasa, ishlayotgan tunnelni o'ldirmaymiz
        _TUNNEL_PROC[0] = None
        logging.warning("⚠️ Tunnel javob bermayapti — yangisi ochiladi.")
        _kill_pid(pid)
        try:
            os.remove(TUNNEL_FILE)
        except OSError:
            pass


async def publish_app_url():
    for uid in admin_recipients():
        await set_app_button(uid)
        kb = app_inline_button()
        if kb:
            try:
                await bot.send_message(uid, "🔄 Open App manzili yangilandi. Quyidagi tugma bilan oching 👇",
                                       reply_markup=kb)
            except Exception:
                logging.warning("Adminga xabar yuborilmadi: %s", uid)
    _mark_app_ready()


async def tunnel_loop():
    """Cloudflare tunnelni ishga tushiradi; bepul tunnelda manzil tekshirilmaguncha tugma tarqatilmaydi."""
    global WEBAPP_URL
    exe = await asyncio.to_thread(find_cloudflared)
    if not exe:
        logging.error("❌ cloudflared topilmadi. Open App tunnelini ishga tushirib bo'lmadi.")
        for uid in admin_recipients():
            try:
                await bot.send_message(uid, "❌ Open App ishga tushmadi: cloudflared dasturi topilmadi yoki yuklab olinmadi. Internetni tekshirib, botni qayta ishga tushiring.")
            except Exception:
                pass
        return
    if not TUNNEL_TOKEN:
        # Bepul trycloudflare tunnel: URL DNS va /health orqali tekshirilgandan keyingina e'lon qilinadi.
        await quick_tunnel_loop(exe)
        return
    async def _watch():
        await asyncio.sleep(90)
        if not TUNNEL_TOKEN and not _TUNNEL_NEW[0]:
            logging.warning("⚠️ 90 soniyada tunnel manzili chiqmadi. cloudflared internetga ulana olmayapti "
                            "(antivirus/brandmauer yoki internetni tekshiring).")
    asyncio.create_task(_watch())
    while True:
        proc = None
        try:
            if TUNNEL_TOKEN:    # doimiy tunnel: manzil o'zgarmaydi (WEBAPP_URL da yoziladi)
                cmd = [exe, "tunnel", "--protocol", "http2", "--no-autoupdate", "run", "--token", TUNNEL_TOKEN]
            else:
                cmd = [exe, "tunnel", "--url", f"http://127.0.0.1:{WEBAPP_PORT}", "--no-autoupdate",
                       "--protocol", "http2"]   # http2: QUIC (UDP) yopiq tarmoqlarda ham tez va barqaror ishlaydi
            proc = await asyncio.create_subprocess_exec(
                *cmd, stdout=asyncio.subprocess.DEVNULL, stderr=asyncio.subprocess.PIPE,
                creationflags=0x08000000 if os.name == "nt" else 0)   # CREATE_NO_WINDOW
            async for line in proc.stderr:
                if TUNNEL_TOKEN:
                    continue
                mm = re.search(r"https://[a-z0-9-]+\.trycloudflare\.com", line.decode(errors="ignore"))
                if mm and mm.group(0) != "https://api.trycloudflare.com" and mm.group(0) != _TUNNEL_NEW[0]:
                    _TUNNEL_NEW[0] = mm.group(0)
                    logging.info("Tunnel ochildi, tayyor bo'lishi kutilmoqda: %s", mm.group(0))
                    WEBAPP_URL = mm.group(0)   # manzil chiqishi bilan tugmaga qo'yiladi
                    logging.info("📊 Open App manzili: %s", WEBAPP_URL)
                    asyncio.create_task(publish_app_url())
            await proc.wait()
        except Exception:
            logging.exception("Tunnelda xato")
        finally:
            if proc is not None and proc.returncode is None:
                try:
                    proc.terminate()   # bot to'xtasa, cloudflared ham yopilsin (eski jarayonlar to'planib qolmasin)
                except Exception:
                    pass
        await asyncio.sleep(5)


PAGE_ORIGIN = "{u.scheme}://{u.netloc}".format(u=urlparse(WEBAPP_PAGE)) if WEBAPP_PAGE else ""


@web.middleware
async def err_mw(request, handler):
    try:
        return await handler(request)
    except web.HTTPException:
        raise
    except (ValueError, TypeError, KeyError, AttributeError):
        logging.warning("Veb-API: noto'g'ri so'rov", exc_info=True)
        return web.json_response({"ok": False, "error": "bad request", "message": "So'rov formati noto'g'ri."}, status=400)
    except Exception:
        logging.exception("Veb-serverda xato")
        return web.json_response({"ok": False, "error": "server", "message": "Server xatosi"}, status=500)


def _add_cors(request, resp):
    if PAGE_ORIGIN and request.headers.get("Origin") == PAGE_ORIGIN:
        resp.headers["Access-Control-Allow-Origin"] = PAGE_ORIGIN
        resp.headers["Access-Control-Allow-Methods"] = "POST, OPTIONS"
        resp.headers["Access-Control-Allow-Headers"] = "Content-Type"
        resp.headers["Access-Control-Max-Age"] = "600"
    return resp


@web.middleware
async def cors_mw(request, handler):
    try:
        resp = await handler(request)
    except web.HTTPException as e:       # 403/404 kabi xatolarda ham brauzer xabarni o'qiy olsin
        _add_cors(request, e)
        raise
    return _add_cors(request, resp)


async def web_options(request):
    return web.Response(status=204)


def make_web_app():
    app = web.Application(middlewares=[cors_mw, err_mw])   # cors tashqarida: xato javoblarga ham sarlavha qo'shiladi
    app.router.add_get("/", web_index)
    app.router.add_get("/health", web_health)
    app.router.add_post("/api/data", web_api)
    app.router.add_route("OPTIONS", "/api/data", web_options)
    app.router.add_post("/api/action", web_action)
    app.router.add_post("/api/worker", web_worker)
    app.router.add_route("OPTIONS", "/api/worker", web_options)
    app.router.add_route("OPTIONS", "/api/action", web_options)
    return app


def page_exists() -> bool:
    """WEBAPP_PAGE (GitHub Pages) dagi sahifa haqiqatan mavjudmi."""
    if not WEBAPP_PAGE:
        return False
    try:
        with urllib.request.urlopen(WEBAPP_PAGE, timeout=10) as r:
            return r.status == 200 and b"api/data" in r.read(200000)
    except Exception:
        return False


def app_url() -> str:
    """Tugmaga qo'yiladigan manzil: tayyor doimiy sahifa (bo'lsa) + tunnel manzili, aks holda tunnelning o'zi."""
    if WEBAPP_PAGE and PAGE_OK and WEBAPP_URL and not MANUAL_URL:
        return f"{WEBAPP_PAGE}?api={quote(WEBAPP_URL, safe='')}"
    return WEBAPP_URL


async def start_webapp():
    """Mini App serverini ishga tushiradi (kerak bo'lsa tunnel ham) va adminlarga «Open App» tugmasini o'rnatadi."""
    global PAGE_OK, WEBAPP_URL
    _APP_READY[0] = asyncio.Event()
    PAGE_OK = await asyncio.to_thread(page_exists)
    if WEBAPP_PAGE and not PAGE_OK:
        logging.warning("⚠️ %s da sahifa topilmadi — hozircha sahifani bot o'zi beradi. "
                        "GitHub'ga davomat/index.html ni yuklang va botni qayta ishga tushiring.", WEBAPP_PAGE)
    runner = web.AppRunner(make_web_app())
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", WEBAPP_PORT).start()
    logging.info("Mini App serveri: port %s", WEBAPP_PORT)
    if WEBAPP_URL:
        if not WEBAPP_URL.startswith("https://"):
            logging.warning("⚠️ WEBAPP_URL https:// bilan boshlanishi shart.")
            return
        for uid in admin_recipients():
            await set_app_button(uid)
        _mark_app_ready()
        if TUNNEL_TOKEN or (AUTO_TUNNEL and not MANUAL_URL):
            asyncio.create_task(tunnel_loop())   # fonda tekshiradi: manzil o'zgargan bo'lsa tugmalar o'zi yangilanadi
    elif AUTO_TUNNEL:
        asyncio.create_task(tunnel_loop())
    else:
        logging.warning("⚠️ WEBAPP_URL yozilmagan va AUTO_TUNNEL o'chirilgan — «Open App» ishlamaydi.")
        _mark_app_ready()


async def set_app_button(uid):
    if not WEBAPP_URL.startswith("https://"):
        return
    try:
        await bot.set_chat_menu_button(chat_id=uid, menu_button=MenuButtonWebApp(
            text="Open App", web_app=WebAppInfo(url=app_url())))
    except Exception:
        logging.warning("Menyu tugmasini o'rnatib bo'lmadi: %s", uid)


def app_inline_button():
    if not WEBAPP_URL.startswith("https://"):
        return None
    return InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(
        text="📊 Jarimalar va kechikishlar", web_app=WebAppInfo(url=app_url()))]])


@dp.message(F.text == "📱 Open App")
@dp.message(Command("app"))
@need_admin
async def app_cmd(m: Message, scope):
    kb = app_inline_button()
    if kb:
        await m.answer("📱 Open App:", reply_markup=kb)
        await set_app_button(m.from_user.id)   # chap pastdagi «Open App» ham eng yangi manzilga o'tsin
    else:
        await m.answer("⏳ Open App manzili hali tayyor emas (bot yangi ishga tushgan). "
                       "Bir daqiqadan keyin «📱 Open App» tugmasini qayta bosing.")


# ------------------------------ E'LONLAR (admin -> ishchilar) ------------------------------
class Ann(StatesGroup):
    pick = State()      # filiallarni tanlash
    content = State()   # e'lon matnini kutish
    confirm = State()   # yuborishni tasdiqlash


def ann_recipients(admin_id, picked):
    """Tanlangan filiallar (indekslar) ishchilari. Hamma filial tanlansa — filiali yozilmagan eski ishchilar ham kiradi."""
    offs = dict(configured_offices())
    names = {offs[i]["name"] for i in picked if i in offs}
    rows = db.execute("SELECT id, name, office FROM users WHERE active=1 AND COALESCE(pending,0)=0").fetchall()
    if names >= {o["name"] for o in offs.values()}:
        chosen = rows
    else:
        chosen = [r for r in rows if r["office"] in names]
    return [r for r in chosen if r["id"] != admin_id]


def ann_keyboard(picked):
    offs = configured_offices()
    cnt = {}
    for r in db.execute("SELECT office FROM users WHERE active=1 AND COALESCE(pending,0)=0"):
        cnt[r["office"]] = cnt.get(r["office"], 0) + 1
    kb = [[InlineKeyboardButton(text=("✅ " if i in picked else "⬜ ") + f"{o['name']} ({cnt.get(o['name'], 0)})",
                                callback_data=f"an:t:{i}")] for i, o in offs]
    kb.append([InlineKeyboardButton(text="👥 Hamma filiallar", callback_data="an:all")])
    kb.append([InlineKeyboardButton(text="➡️ Davom etish", callback_data="an:go"),
               InlineKeyboardButton(text="❌ Bekor", callback_data="an:no")])
    return InlineKeyboardMarkup(inline_keyboard=kb)


def ann_pick_text(admin_id, picked):
    n = len(ann_recipients(admin_id, picked))
    return ("📢 <b>E'lon yuborish</b>\n\nQaysi filial ishchilariga yuboramiz? "
            "Kerakli filiallarni belgilang (bir nechtasini tanlash mumkin).\n\n"
            f"Tanlangan: <b>{n} ta ishchi</b>")


async def ann_send(uid, d):
    """Bitta ishchiga e'lonni yuboradi (matn, rasm, video, fayl — hammasi)."""
    head = "📢 <b>E'lon</b>"
    if d["ctype"] == "text":
        await bot.send_message(uid, head + "\n\n" + d["html"], parse_mode="HTML")
        return
    cap = None
    if d["ctype"] in ("photo", "video", "document", "animation", "audio", "voice"):
        cap = head + (("\n\n" + d["html"]) if d["html"] else "")
        if len(cap) > 1000:
            cap = None
    if cap:
        await bot.copy_message(uid, d["chat_id"], d["msg_id"], caption=cap, parse_mode="HTML")
    else:
        await bot.send_message(uid, head, parse_mode="HTML")
        await bot.copy_message(uid, d["chat_id"], d["msg_id"])


@dp.message(F.text == "📢 E'lonlar")
async def ann_start(m: Message, state: FSMContext):
    if admin_scope(m.from_user.id) is None:
        await m.answer("⛔ Bu bo'lim faqat adminlar uchun.")
        return
    offs = configured_offices()
    if not offs:
        await m.answer("Filiallar sozlanmagan.")
        return
    picked = [i for i, _ in offs]          # boshida hamma filial tanlangan
    await state.clear()
    await state.set_state(Ann.pick)
    await state.update_data(picked=picked)
    await m.answer(ann_pick_text(m.from_user.id, set(picked)), parse_mode="HTML",
                   reply_markup=ann_keyboard(set(picked)))


@dp.callback_query(Ann.pick, F.data.regexp(r"^an:(t:\d+|all|go|no)$"))
async def ann_pick(c: CallbackQuery, state: FSMContext):
    if admin_scope(c.from_user.id) is None:
        await c.answer("Ruxsat yo'q", show_alert=True)
        return
    data = await state.get_data()
    picked = set(data.get("picked", []))
    act = c.data.split(":", 1)[1]
    if act == "no":
        await state.clear()
        await c.answer()
        await edit_or_send(c, "❌ E'lon bekor qilindi.")
        return
    if act == "go":
        if not ann_recipients(c.from_user.id, picked):
            await c.answer("Tanlangan filiallarda ishchi yo'q", show_alert=True)
            return
        await state.set_state(Ann.content)
        await c.answer()
        await edit_or_send(c, f"✍️ E'lonni yozing — ishchilarga ketadi ({len(ann_recipients(c.from_user.id, picked))} ta).\n"
                              "Matn, rasm yoki video yuborsangiz ham bo'ladi.\n\nBekor qilish: /bekor")
        return
    if act == "all":
        picked = {i for i, _ in configured_offices()}
    else:
        i = int(act.split(":")[1])
        picked ^= {i}
    await state.update_data(picked=sorted(picked))
    await c.answer()
    try:
        await c.message.edit_text(ann_pick_text(c.from_user.id, picked), parse_mode="HTML",
                                  reply_markup=ann_keyboard(picked))
    except Exception:
        pass


@dp.message(Ann.content)
async def ann_content(m: Message, state: FSMContext):
    if admin_scope(m.from_user.id) is None:
        await state.clear()
        return
    if m.text and m.text.startswith("/"):
        await m.answer("E'lon matnini yozing yoki /bekor bosing.")
        return
    d = await state.get_data()
    picked = set(d.get("picked", []))
    rec = ann_recipients(m.from_user.id, picked)
    if not rec:
        await state.clear()
        await m.answer("Ishchi topilmadi. Qaytadan urinib ko'ring.", reply_markup=main_menu(m.from_user.id))
        return
    item = {"ctype": m.content_type if isinstance(m.content_type, str) else str(m.content_type),
            "html": (m.html_text or "") if (m.text or m.caption) else "",
            "chat_id": m.chat.id, "msg_id": m.message_id}
    if m.text:
        item["ctype"] = "text"
    await state.update_data(item=item)
    await state.set_state(Ann.confirm)
    await m.answer("👀 <b>Ishchilar shunday ko'radi:</b>", parse_mode="HTML")
    try:
        await ann_send(m.from_user.id, item)
    except Exception:
        await m.answer("❌ Bu turdagi xabarni yuborib bo'lmaydi. Matn yoki rasm yuboring.")
        await state.set_state(Ann.content)
        return
    offs = dict(configured_offices())
    names = ", ".join(offs[i]["name"] for i in sorted(picked) if i in offs)
    await m.answer(f"Yuboramizmi?\n\n🏢 {names}\n👥 <b>{len(rec)} ta ishchi</b>", parse_mode="HTML",
                   reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                       InlineKeyboardButton(text="✅ Yuborish", callback_data="an:send"),
                       InlineKeyboardButton(text="❌ Bekor", callback_data="an:cancel")]]))


@dp.callback_query(Ann.confirm, F.data.in_({"an:send", "an:cancel"}))
async def ann_confirm(c: CallbackQuery, state: FSMContext):
    d = await state.get_data()
    await state.clear()
    await c.answer()
    if c.data == "an:cancel" or admin_scope(c.from_user.id) is None:
        await edit_or_send(c, "❌ E'lon yuborilmadi (bekor qilindi).")
        return
    picked = set(d.get("picked", []))
    rec = ann_recipients(c.from_user.id, picked)
    await edit_or_send(c, f"⏳ Yuborilmoqda… ({len(rec)} ta ishchi)")
    ok, bad = 0, []
    for r in rec:
        try:
            await ann_send(r["id"], d["item"])
            ok += 1
        except Exception:
            bad.append(r["name"])
        await asyncio.sleep(0.06)
    offs = dict(configured_offices())
    names = ", ".join(offs[i]["name"] for i in sorted(picked) if i in offs)
    audit(c.from_user.id, "announce", None, f"{names}: {ok}/{len(rec)} ta")
    plain = html.unescape(re.sub(r"<[^>]+>", "", d["item"].get("html", ""))).strip() or "[rasm / video / fayl]"
    log_announcement(c.from_user.id, names, plain, len(rec), ok)
    text = f"✅ E'lon yuborildi: <b>{ok} ta ishchiga</b> ({esc(names)})."
    if bad:
        text += "\n⚠️ Yetib bormadi: " + esc(", ".join(bad)) + "\n(botni bloklagan yoki /start bosmagan bo'lishi mumkin)"
    await bot.send_message(c.from_user.id, text, parse_mode="HTML", reply_markup=main_menu(c.from_user.id))



JOURNAL_LABELS = {
    "mfine_del": "🗑 qo'lda jarima o'chirildi", "mfine_edit": "✏️ qo'lda jarima o'zgartirildi",
    "salary": "💰 oylik belgilandi", "bonus": "🎁 mukofot", "advance": "💵 avans", "pay_del": "↩️ mukofot/avans bekor",
    "worker_delete": "🗑 ishchi o'chirildi", "fine_cancel": "🧾 jarima bekor", "fine_manual_cancel": "🧾 qo'lda jarima bekor",
    "fine_add": "💸 jarima yozildi", "fines_setting": "⚙️ jarima summasi", "schedule": "🕒 ish vaqti",
    "office": "🏢 filial", "admin_add": "👮 admin qo'shildi", "admin_del": "👮 admin olindi",
    "dept_add": "🏷 bo'lim qo'shildi", "dept_del": "🏷 bo'lim o'chirildi", "worker_dept": "🏷 ishchi bo'limi",
    "face_reset": "📸 yuz tozalandi", "leave_ok": "✅ ruxsat berildi", "leave_no": "❌ ruxsat rad etildi",
    "holiday_add": "📅 bayram qo'shildi", "bonus_setting": "⏳ bonus vaqt", "early_ok": "🚪 erta ketishga ruxsat", "lunch_setting": "🍽 abet vaqti", "holiday_del": "📅 bayram olindi",
    "announce": "📢 e'lon yuborildi", "guard_set": "🛡 navbatchi belgilandi", "guard_del": "🛡 navbatchilik olib tashlandi",
}


@dp.message(Command("jurnal"))
async def audit_cmd(m: Message):
    if m.from_user.id not in SUPER_ADMINS:
        await m.answer("⛔ Bu buyruq faqat bosh admin uchun.")
        return
    p = (m.text or "").split()
    n = min(max(int(p[1]), 1), 100) if len(p) > 1 and p[1].isdigit() else 30
    rows = db.execute("SELECT * FROM audit ORDER BY id DESC LIMIT ?", (n,)).fetchall()
    if not rows:
        await m.answer("Jurnal hozircha bo'sh.")
        return
    lines = []
    for r in rows:
        who = esc(r["admin_name"]) if r["admin_name"] else str(r["admin_id"])
        tgt = f" → {esc(r['target_name'] or r['target'])}" if r["target"] else ""
        det = f" ({esc(r['details'])})" if r["details"] else ""
        lines.append(f"{r['ts'][8:10]}.{r['ts'][5:7]} {r['ts'][11:16]} · {who} · "
                     f"{JOURNAL_LABELS.get(r['action'], r['action'])}{tgt}{det}")
    await send_long(m.from_user.id, f"📜 <b>Oxirgi {len(rows)} amal</b>\n\n" + "\n".join(lines))


@dp.message(Command("zaxira"))
async def backup_cmd(m: Message):
    if m.from_user.id not in SUPER_ADMINS:
        await m.answer("⛔ Bu buyruq faqat bosh admin uchun.")
        return
    try:
        make_backup()   # to'liq nusxa kompyuterdagi BACKUP_DIR ga
        name, data = make_safe_backup()
        await m.answer_document(BufferedInputFile(data, filename=name),
                                caption="💾 Baza nusxasi (yuz kodlarisiz). To'liq nusxa kompyuterdagi backups papkasida.")
    except Exception:
        logging.exception("Zaxira nusxa olinmadi")
        await m.answer("⚠️ Zaxira nusxa olinmadi (logga qarang).")


def make_safe_backup():
    """Telegramga yuboriladigan nusxa: YUZ KODLARISIZ (biometrik ma'lumot serverga chiqmasin).
    Qaytaradi: (fayl_nomi, bayt)."""
    name = f"davomat_{now():%Y-%m-%d}_yuzsiz.db"
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, name)
        dst = sqlite3.connect(path)
        try:
            db.backup(dst)
            dst.execute("UPDATE users SET face=NULL")
            dst.commit()
            dst.execute("VACUUM")
        finally:
            dst.close()
        with open(path, "rb") as f:
            return name, f.read()


async def send_db_to_admins(caption: str):
    """Bazaning (yuz kodlarisiz) .db nusxasini bosh adminlarga yuboradi — /tiklash uchun aynan shu fayl kerak."""
    try:
        name, data = make_safe_backup()
    except Exception:
        logging.exception("Baza nusxasi tayyorlanmadi")
        return
    for uid in SUPER_ADMINS:
        try:
            await asyncio.wait_for(bot.send_document(uid, BufferedInputFile(data, filename=name), caption=caption), 20)
        except Exception:
            logging.warning("Baza nusxasini yuborib bo'lmadi: %s", uid)


async def send_backup_to_admins():
    if not SEND_BACKUP_TO_ADMIN:
        return
    await send_db_to_admins("💾 Baza nusxasi (yuz kodlarisiz). Bot qayta yonib baza o'chib ketsa: shu faylni "
                            "«/tiklash» izohi bilan botga yuboring.")
    try:
        month = now().strftime("%Y-%m")
        data = build_report("ALL", month)   # /hisobot bilan bir xil Excel
        name = f"davomat_{now():%Y-%m-%d}.xlsx"
    except Exception:
        logging.exception("Kunlik Excel hisobot tayyorlanmadi")
        return
    for uid in SUPER_ADMINS:
        try:
            await bot.send_document(uid, BufferedInputFile(data, filename=name),
                                    caption=f"📊 Kunlik hisobot ({month} oyi, {now():%d.%m.%Y} holatiga).")
        except Exception:
            logging.warning("Kunlik hisobotni yuborib bo'lmadi: %s", uid)


async def backup_loop():
    """Kuniga bir marta bazaning zaxira nusxasini oladi."""
    while True:
        try:
            t = now()
            today = t.strftime("%Y-%m-%d")
            last = meta_get("last_backup")
            if last != today and (t.hour >= BACKUP_HOUR or not last):
                path = make_backup()
                prune_audit()
                prune_old_data()   # zaxira olingandan keyin 3 oydan eski ma'lumotlar o'chadi
                meta_set("last_backup", today)
                await send_backup_to_admins()
                logging.info("💾 Zaxira nusxa olindi")
        except Exception:
            logging.exception("Kunlik zaxira nusxada xato")
        await asyncio.sleep(60)


# ------------------------------------ ESLATMALAR ------------------------------------
async def reminder_loop():
    sent, sent_day = set(), None
    while True:
        t = now()
        today = t.strftime("%Y-%m-%d")
        if sent_day != today:
            sent.clear()
            sent_day = today
        # OY ALMASHGANDA: o'tgan oyning yakuniy hisoboti (oyning 1-kuni REPORT_TIME dan keyin; bayram bo'lsa ham).
        # Bot o'sha kuni o'chiq turgan bo'lsa, yoqilgach yuboriladi.
        try:
            prev_ym = (t.date().replace(day=1) - timedelta(days=1)).strftime("%Y-%m")
            last_m = meta_get("last_month_report")
            if last_m is None:
                meta_set("last_month_report", prev_ym)      # birinchi ishga tushish: eski oy uchun yuborilmaydi
            elif last_m != prev_ym and t.time() >= REPORT_TIME:
                meta_set("last_month_report", prev_ym)
                await send_month_report(prev_ym)
        except Exception:
            logging.exception("Oylik hisobotda xato")
        try:   # NAVBATCHILIK: 1 kun oldin (GUARD_REMIND_TIME da) ertangi navbatchiga xabar
            await guard_remind_tick(t)
        except Exception:
            logging.exception("Navbatchilik eslatmasida xato")
        if is_workday(t.date()):
            hm = t.strftime("%H:%M")
            if t.time() >= REPORT_TIME and meta_get("last_report") != today:
                meta_set("last_report", today)
                try:
                    await send_morning_report()
                except Exception:
                    logging.exception("Ertalabki hisobotda xato")
            marks = {r["user_id"]: r["out_time"] for r in
                     db.execute("SELECT user_id, out_time FROM attendance WHERE date=?", (today,))}
            on_leave = {r["user_id"] for r in db.execute(
                "SELECT user_id FROM leave_requests WHERE date=? AND status='approved'", (today,))}
            for u in db.execute("SELECT * FROM users WHERE active=1").fetchall():
                s, e = user_schedule(u)
                uid = u["id"]
                if uid in on_leave:
                    continue
                for mins in REMINDER_IN_MIN:
                    when = (datetime.combine(t.date(), s) - timedelta(minutes=mins)).strftime("%H:%M")
                    if hm == when and (uid, "in", mins) not in sent:
                        sent.add((uid, "in", mins))
                        if uid not in marks:
                            try:
                                await bot.send_message(
                                    uid, f"⏰ Ish boshlanishiga {mins} daqiqa qoldi ({s:%H:%M}).\n"
                                         "Ro'yxatdan o'ting: «✅ Keldim» tugmasini bosib davomatni belgilang.")
                            except Exception:
                                pass
                for mins in REMINDER_OUT_MIN:
                    when = (datetime.combine(t.date(), e) - timedelta(minutes=mins)).strftime("%H:%M")
                    if hm == when and (uid, "out", mins) not in sent:
                        sent.add((uid, "out", mins))
                        if uid in marks and marks[uid] is None:
                            try:
                                await bot.send_message(
                                    uid, f"⏰ Ish tugashiga {mins} daqiqa qoldi ({e:%H:%M}).\n"
                                         "Ketayotganda «🚪 Ketdim» tugmasini bosib davomatni belgilang.")
                            except Exception:
                                pass
            # abet eslatmasi: tugashiga 5 daqiqa qolganda va vaqt tugaganda
            for r in db.execute("SELECT user_id, lunch_out FROM attendance WHERE date=? AND lunch_out IS NOT NULL "
                                "AND lunch_in IS NULL AND out_time IS NULL", (today,)).fetchall():
                try:
                    lo = datetime.strptime(f"{today} {r['lunch_out']}", "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ)
                except ValueError:
                    continue
                spent = int((t - lo).total_seconds() // 60)
                _lm = get_lunch_min()
                for mark_min, txt in ((_lm - 5, f"⏰ Abet tugashiga 5 daqiqa qoldi. «🍽 Abetdan keldim» ni bosishni unutmang."),
                                      (_lm, f"⚠️ Abet vaqti ({_lm} daqiqa) tugadi! Tezroq qaytib «🍽 Abetdan keldim» ni bosing — "
                                                  f"har kechikkan daqiqa uchun {money(get_lunch_fine())} jarima.")):
                    if mark_min > 0 and spent == mark_min and (r["user_id"], "lunch", mark_min) not in sent:
                        sent.add((r["user_id"], "lunch", mark_min))
                        try:
                            await bot.send_message(r["user_id"], txt)
                        except Exception:
                            pass
            # abetga chiqib qaytmagan va «Ketdim» ham bosmaganlar: ish tugagach jarima ish tugash vaqtigacha hisoblanadi
            # (keyin «Abetdan keldim»/«Ketdim» bosilsa, summa aniq vaqtga qarab yangilanadi)
            for r in db.execute("SELECT user_id, lunch_out FROM attendance WHERE date=? AND lunch_out IS NOT NULL "
                                "AND lunch_in IS NULL AND out_time IS NULL AND COALESCE(lunch_late,0)=0",
                                (today,)).fetchall():
                u_ = get_user(r["user_id"])
                if not u_ or (r["user_id"], "lunch_auto") in sent:
                    continue
                end_dt = datetime.combine(t.date(), user_schedule(u_)[1], tzinfo=TZ)
                if t < end_dt:
                    continue
                sent.add((r["user_id"], "lunch_auto"))
                over = lunch_over_min(today, r["lunch_out"], end_dt)
                if over <= 0:
                    continue
                fine, covered = apply_lunch_fine(u_, today, over)
                try:
                    await bot.send_message(r["user_id"],
                                           f"⚠️ Siz abetdan qaytganingizni belgilamadingiz. Abet {over} daqiqaga cho'zilgan deb "
                                           f"hisoblandi: " + (f"bonus vaqtdan {covered} daq yechildi, " if covered else "") + f"jarima {money(fine)}. Hozir «🍽 Abetdan keldim» yoki «🚪 Ketdim» ni bosing — "
                                           f"summa aniq vaqtga qarab yangilanadi.")
                except Exception:
                    pass
                if fine or covered:
                    await notify_admins_for(u_["dept_id"], f"🍽 Abetdan qaytmadi: {u_['name']} — {over} daqiqa "
                                                           f"(ish tugashigacha)" + (f" | bonusdan {covered} daq yechildi" if covered else "")
                                                           + f" | Jarima: {money(fine)}")
            # «Ketdim» bosilmagan: ish tugagach NO_OUT_WAIT_MIN daqiqa o'tsa — ishchiga va adminlarga xabar (kuniga bir marta)
            for r in db.execute("SELECT user_id, in_time FROM attendance WHERE date=? AND in_time IS NOT NULL "
                                "AND out_time IS NULL", (today,)).fetchall():
                uid_ = r["user_id"]
                u_ = get_user(uid_)
                key_ = f"noout:{uid_}:{today}"
                if not u_ or uid_ in on_leave or (uid_, "noout") in sent or meta_get(key_):
                    continue
                s_, e_ = user_schedule(u_)
                if e_ <= s_:
                    continue                      # tungi smena — bu yerda baholanmaydi
                end_dt = datetime.combine(t.date(), e_, tzinfo=TZ)
                if t < end_dt + timedelta(minutes=NO_OUT_WAIT_MIN):
                    continue
                sent.add((uid_, "noout"))
                meta_set(key_, "1")
                fine_txt = ""
                if NO_OUT_FINE > 0:
                    db.execute("INSERT INTO manual_fines(user_id,date,amount,reason,by_admin,created) VALUES(?,?,?,?,?,?)",
                               (uid_, today, NO_OUT_FINE, "«Ketdim» bosilmagan (ketganini belgilamagan)", 0,
                                t.strftime("%Y-%m-%d %H:%M:%S")))
                    db.commit()
                    fine_txt = f" Jarima: {money(NO_OUT_FINE)}."
                try:
                    await bot.send_message(uid_, f"⚠️ Ish vaqti {e_:%H:%M} da tugagan, lekin «🚪 Ketdim» belgilanmagan.{fine_txt}\n"
                                                 f"Ketgan bo'lsangiz, hozir «🚪 Ketdim» ni bosing.")
                except Exception:
                    pass
                await notify_admins_for(u_["dept_id"], f"🚪 «Ketdim» belgilanmadi: {u_['name']} — keldi {r['in_time'][:5]}, "
                                                       f"ish {e_:%H:%M} da tugagan.{fine_txt}")
        await asyncio.sleep(20)


async def heartbeat_loop():
    """Har daqiqada 'tirikman' belgisi. Bot qayta yoqilganda qancha o'chiq turgani shundan bilinadi."""
    while True:
        try:
            meta_set("heartbeat", now().strftime("%Y-%m-%d %H:%M:%S"))
        except Exception:
            logging.exception("Heartbeat yozilmadi")
        await asyncio.sleep(60)


KEEPALIVE_SEC = 300   # Render bepul tarifida bot uxlab qolmasligi uchun har 5 daqiqada o'ziga so'rov yuboradi


def _ping(url: str) -> bool:
    try:
        with urllib.request.urlopen(url, timeout=20) as r:
            return r.status == 200
    except Exception:
        return False


async def keepalive_loop():
    """Render bepul veb-servisi 15 daqiqa tashqaridan so'rov bo'lmasa uxlaydi. Shu uchun o'z ommaviy manzilimizga
    (Render proksisi orqali) muntazam so'rov yuboramiz."""
    base = (os.environ.get("RENDER_EXTERNAL_URL") or "").rstrip("/")
    if not base:
        return
    url = base + "/health"
    await asyncio.sleep(30)
    while True:
        ok = await asyncio.to_thread(_ping, url)
        if not ok:
            logging.warning("Keep-alive so'rovi javob olmadi: %s", url)
        await asyncio.sleep(KEEPALIVE_SEC)


def _users_count() -> int:
    try:
        return db.execute("SELECT COUNT(*) FROM users").fetchone()[0]
    except Exception:
        return 0


async def backup_on_shutdown():
    """Render botni to'xtatayotganda (deploy/qayta yoqish) oxirgi baza nusxasini adminlarga yuboradi."""
    if not os.environ.get("RENDER") or _users_count() == 0:   # bo'sh bazani yubormaymiz: yaxshi nusxani bosib ketmasin
        return
    await send_db_to_admins("💾 Bot to'xtatilmoqda — oxirgi baza nusxasi. Qayta yonganda baza bo'sh bo'lsa, "
                            "shu faylni «/tiklash» izohi bilan yuboring.")


async def announce_empty_db():
    """Render'da baza bo'sh boshlansa (qayta yoqilgandan keyin), bosh adminlarga nima qilish kerakligini aytadi."""
    if not os.environ.get("RENDER") or _users_count() > 0:
        return
    for uid in SUPER_ADMINS:
        try:
            await bot.send_message(uid, "⚠️ Bot BO'SH baza bilan ishga tushdi (qayta yoqilgan bo'lishi mumkin).\n"
                                        "Oxirgi «davomat_…_yuzsiz.db» faylini «/tiklash» izohi bilan shu botga yuboring.")
        except Exception:
            pass


async def announce_restart():
    last = meta_get("heartbeat")
    if not last:
        return
    try:
        gap = (now().replace(tzinfo=None) - datetime.strptime(last, "%Y-%m-%d %H:%M:%S")).total_seconds() / 60
    except ValueError:
        return
    if gap > HEARTBEAT_GAP_MIN:
        for uid in SUPER_ADMINS:
            try:
                await bot.send_message(uid, f"⚠️ Bot qayta yoqildi. Oxirgi faollik: {last[:16]} (~{int(gap)} daqiqa o'chiq turgan).\n"
                                            "Shu vaqt ichida eslatmalar yuborilmagan, ishchilar «Keldim» bosa olmagan bo'lishi mumkin.")
            except Exception:
                pass


async def clear_old_menu():
    """Oldingi versiyalarda o'rnatilgan buyruqlar menyusini tozalaydi."""
    try:
        await bot.delete_my_commands(scope=BotCommandScopeDefault())
    except Exception:
        pass
    for uid in admin_recipients():
        try:
            await bot.delete_my_commands(scope=BotCommandScopeChat(chat_id=uid))
        except Exception:
            pass


MENU_VERSION = "2026-12-17-elon"   # tugmalar o'zgarganda shuni o'zgartiring: adminlarga yangi menyu avtomatik yuboriladi


async def refresh_admin_menus():
    """Telegram eski tugmalarni o'zi yangilamaydi — yangi tugma qo'shilganda adminlarga menyuni qayta yuboramiz."""
    if meta_get("menu_version") == MENU_VERSION:
        return
    meta_set("menu_version", MENU_VERSION)
    for uid in admin_recipients():
        try:
            await bot.send_message(uid, "🔄 Menyu yangilandi: pastda yangi «📢 E'lonlar» tugmasi paydo bo'ldi 👇",
                                   reply_markup=main_menu(uid))
        except Exception:
            pass


async def main():
    _check_face_libs()
    if not FACE_CHECK:
        logging.warning("⚠️ Yuz tekshiruvi O'CHIQ (face_recognition/cv2/numpy topilmadi). "
                        "O'rnating: pip install numpy opencv-python-headless face_recognition")
    migrate_faces()
    split_lunch_fines()
    _check_office_overlap()
    if not configured_offices():
        raise SystemExit("Hech bir filialning koordinatasi yozilmagan (OFFICES).")
    for o in OFFICES:
        if o.get("lat") is None or o.get("lon") is None:
            logging.warning("⚠️ «%s» koordinatasi yozilmagan — ro'yxatdan o'tishda ko'rsatilmaydi.", o["name"])
        else:
            logging.info("🏢 Filial: %s — %s, %s", o["name"], o["lat"], o["lon"])
    logging.info("📄 Ishlayotgan fayl: %s | 🗄 Baza: %s", os.path.abspath(__file__), os.path.abspath(DB_FILE))
    load_holidays()
    prune_audit()
    await start_webapp()   # eng birinchi: tunnel shu paytdan ochila boshlaydi, qolgan ishlar kutmaydi
    await clear_old_menu()
    await announce_restart()
    await announce_empty_db()
    await refresh_admin_menus()
    asyncio.create_task(heartbeat_loop())
    asyncio.create_task(keepalive_loop())
    asyncio.create_task(reminder_loop())
    asyncio.create_task(backup_loop())
    dp.shutdown.register(backup_on_shutdown)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
