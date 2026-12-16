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

OPEN APP (admin oynasi): WEBAPP_URL ni o'rnating (HTTPS manzil, bot kompyuterining WEBAPP_PORT portiga ulangan):
        Windows:    set WEBAPP_URL=https://davomat.sizning-domen.uz
"""
import asyncio
import hashlib
import hmac
import html
import io
import json
import logging
import math
import os
import re
import sqlite3
import tempfile
from datetime import datetime, date, time, timedelta
from urllib.parse import parse_qsl
from zoneinfo import ZoneInfo

from aiohttp import web
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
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
TOKEN = os.environ.get("BOT_TOKEN") or "9190220288:AAEJL-7JOcAX9vQrnxamsopMXpzE-p9KMnY"   # @BotFather bergan token (yoki BOT_TOKEN muhit o'zgaruvchisi)
SUPER_ADMINS = {6069854654}   # Bosh adminlar Telegram ID (hamma narsani ko'radi)

# Filiallar: har biri uchun nom va koordinata (Google Maps'dan: o'ng tugma -> raqamlar)
OFFICES = [
    {"name": "1-filial (Urganch)", "lat": 41.549917, "lon": 60.601361},
    {"name": "2-filial", "lat": None, "lon": None},   # <-- 2-filial koordinatalarini yozing
    {"name": "3-filial", "lat": None, "lon": None},   # <-- 3-filial koordinatalarini yozing
]
# Koordinata yozilmagan (None) filial ro'yxatdan o'tishda ko'rsatilmaydi.
APPROVAL_REQUIRED = True   # True = yangi ishchini admin tasdiqlaydi (adminlar o'zi avtomatik tasdiqlanadi)
STRICT_BRANCH = True    # True = ishchi faqat O'Z filialida belgilaydi; False = istalgan filialda
MAX_DISTANCE_M = 50   # Filialdan necha metr ichida qabul qilinadi

WORK_START = time(9, 0)                  # UMUMIY ish boshlanishi (alohida vaqt belgilanmagan ishchilar uchun)
WORK_END = time(18, 0)                   # UMUMIY ish tugashi  (ishchiga alohida: /ish_vaqti)
LATE_GRACE_MIN = 0                       # 0 = 09:01 dan boshlab kech qolgan hisoblanadi
WORK_DAYS = {0, 1, 2, 3, 4}   # 0=Dushanba ... 6=Yakshanba (hozir Du–Ju; Shanba ishlansa 5 ni, Yakshanba ishlansa 6 ni qo'shing)

REMINDER_BEFORE_MIN = 15                 # «Davomatni belgilang» eslatmasi ish boshlanishidan necha daqiqa oldin yuboriladi
# «Ketdim» eslatmasi har bir ishchining o'z ish tugash vaqtida yuboriladi

# --- JARIMALAR VA ERTALABKI HISOBOT ---
LATE_FINE = 30_000                       # Kech qolgan har bir kun uchun jarima (so'm)
ABSENT_FINE = 30_000   # Umuman kelmagan kun uchun jarima (so'm) — O'ZINGIZ BELGILANG
MAX_MANUAL_FINE = 10_000_000             # Qo'lda yoziladigan bitta jarimaning eng katta summasi (xato yozilib ketmasin uchun)
REPORT_TIME = time(10, 0)                # Adminga ertalabki hisobot yuboriladigan vaqt
HOLIDAYS = set()                         # Dam olish kunlari, masalan {"2026-11-01", "2026-12-31"}
FACE_CHECK = True   # Yuzni tekshirish yoqilgan (False = o'chirish)
FACE_TOLERANCE = 0.5                     # Kichik = qattiqroq (0.45–0.6 oralig'ida sinab ko'ring)
LIVE_VIDEO_ONLY = True   # True = faqat dumaloq video (galereyadan rasm qabul qilinmaydi)
MAX_FACE_ATTEMPTS = 3                    # Yuz mos kelmasa nechta urinish beriladi
FACE_ON_OUT = True                       # «Ketdim» bosilganda ham yuz tekshirilsin
LIVENESS_CHECK = True                    # Tirik tekshiruv: videoda boshni chapga-o'ngga burish talab qilinadi
LIVENESS_MIN_YAW = 0.12                  # Bosh burilishi chegarasi (kichik = yengilroq; 0.08–0.2 oralig'ida sinang)
STRICT_LOCATION = True                   # Faqat tugma orqali yuborilgan joriy GPS (xaritadan tanlangan/jonli emas)
MAX_ACCURACY_M = 100                     # GPS aniqligi shundan yomon bo'lsa rad etiladi (None = o'chirish)
TZ = ZoneInfo("Asia/Tashkent")

# --- OPEN APP (admin uchun jarima/kechikish oynasi) ---
WEBAPP_URL = os.environ.get("WEBAPP_URL") or ""   # bot kompyuteriga olib boruvchi HTTPS manzil, masalan https://davomat.sizning-domen.uz
WEBAPP_PORT = int(os.environ.get("WEBAPP_PORT") or 8080)   # bot ichidagi veb-server porti
DB_FILE = "davomat.db"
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
if TOKEN == "BOT_TOKENINGIZ":
    raise SystemExit("Bot tokeni kiritilmagan.\n"
                     "  1) BOT_TOKEN muhit o'zgaruvchisini o'rnating, yoki\n"
                     "  2) fayl boshidagi TOKEN qatoriga @BotFather bergan tokenni yozing.")
bot = Bot(TOKEN)
dp = Dispatcher(storage=MemoryStorage())

db = sqlite3.connect(DB_FILE)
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
for _col in ("work_start", "work_end"):      # ishchining alohida ish vaqti ("HH:MM"); NULL = umumiy vaqt
    try:
        db.execute(f"ALTER TABLE users ADD COLUMN {_col} TEXT")
    except sqlite3.OperationalError:
        pass
db.execute("""CREATE TABLE IF NOT EXISTS manual_fines(
    id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, date TEXT, amount INTEGER,
    reason TEXT, by_admin INTEGER, created TEXT, cancelled INTEGER DEFAULT 0)""")
db.execute("UPDATE users SET created=? WHERE created IS NULL",
           (datetime.now(TZ).strftime("%Y-%m-%d"),))
for _col in ("in_office", "out_office"):
    try:
        db.execute(f"ALTER TABLE attendance ADD COLUMN {_col} TEXT")
    except sqlite3.OperationalError:
        pass
db.commit()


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
    """None -> admin emas | 'ALL' -> hamma | int -> faqat shu bo'lim."""
    if uid in SUPER_ADMINS:
        return "ALL"
    r = db.execute("SELECT dept_id FROM admins WHERE user_id=?", (uid,)).fetchone()
    if r is None:
        return None
    return "ALL" if r["dept_id"] is None else r["dept_id"]


def scope_param(scope):
    return None if scope == "ALL" else scope


def users_in_scope(scope):
    return db.execute(
        "SELECT * FROM users WHERE active=1 AND (:d IS NULL OR dept_id=:d) ORDER BY name",
        {"d": scope_param(scope)},
    ).fetchall()


def is_workday(d: date) -> bool:
    return d.weekday() in WORK_DAYS and d.strftime("%Y-%m-%d") not in HOLIDAYS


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
    return [o for o in offs if o["name"] == user["office"]] or offs


def needs_office(user) -> bool:
    """Ishchi filialini tanlashi kerakmi (eski ishchilar yoki filial o'zgartirilgan bo'lsa)."""
    offs = configured_offices()
    if len(offs) < 2 or not STRICT_BRANCH:
        return False
    return user["office"] not in {o["name"] for _, o in offs}


def main_menu():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="✅ Keldim"), KeyboardButton(text="🚪 Ketdim")],
                  [KeyboardButton(text="📅 Mening davomatim")]],
        resize_keyboard=True,
    )


def location_menu():
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="📍 Joylashuvni yuborish", request_location=True)],
                  [KeyboardButton(text="❌ Bekor qilish")]],
        resize_keyboard=True, one_time_keyboard=True,
    )


async def notify_admins_for(dept_id, text, reply_markup=None):
    ids = set(SUPER_ADMINS)
    for r in db.execute("SELECT user_id, dept_id FROM admins"):
        if r["dept_id"] is None or r["dept_id"] == dept_id:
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
            f"📍 Filial: {r['office'] or '—'}\n🆔 ID: {r['id']}")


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


def add_fine(user_id, ds: str, kind: str, amount: int):
    db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,?,?)",
               (user_id, ds, kind, amount))
    db.commit()


def finalize_absences():
    """O'tgan ish kunlarida umuman kelmaganlarga jarima yozadi.
    Qayta chaqirilsa ikki marta yozmaydi (bekor qilingan jarima ham qayta yozilmaydi)."""
    today = now().date()
    for back in range(1, 32):
        d = today - timedelta(days=back)
        if not is_workday(d):
            continue
        ds = d.strftime("%Y-%m-%d")
        rows = db.execute("""SELECT u.id FROM users u
            WHERE u.active=1 AND u.created < ?
              AND NOT EXISTS (SELECT 1 FROM attendance a WHERE a.user_id=u.id AND a.date=?)""",
                          (ds, ds)).fetchall()
        for r in rows:
            db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,'absent',?)",
                       (r["id"], ds, ABSENT_FINE))
    db.commit()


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
        ORDER BY u.name""", {"t": ds, "d": scope_param(scope)}).fetchall()


def morning_text(scope) -> str:
    t = now()
    out = [f"📋 <b>Ertalabki hisobot — {t:%d.%m.%Y}</b>"]

    prev = last_workday(t.date())
    if prev:
        ds = prev.strftime("%Y-%m-%d")
        late, absent = late_rows(scope, ds), absent_fine_rows(scope, ds)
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
        late, nobody = late_rows(scope, ts), not_arrived_rows(scope, ts)
        out.append(f"\n<b>Bugun (hozirgacha)</b>")
        if late:
            out.append("⏰ Kech qolganlar:")
            for r in late:
                out.append(f"• {esc(r['name'])} — {r['in_time'][:5]} ({r['late_min']} daq) — {money(r['fine'])}")
        else:
            out.append("⏰ Hozircha kech qolgan yo'q ✅")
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
    for r in db.execute("SELECT user_id, dept_id FROM admins"):
        rec[r["user_id"]] = "ALL" if r["dept_id"] is None else r["dept_id"]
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


# --------------------------------- HOLATLAR ---------------------------------
class Reg(StatesGroup):
    name = State()
    dept = State()
    face = State()          # yangi ishchi yuzini ro'yxatga oladi
    update_face = State()   # eski ishchi (yuzi yo'q) yuzini ro'yxatga oladi
    office = State()        # yangi ishchi filialini tanlaydi
    update_office = State() # eski ishchi (filiali yo'q) filialini tanlaydi


class Mark(StatesGroup):
    waiting_location = State()
    waiting_face = State()


# ------------------------------- YUZNI ANIQLASH -------------------------------
FACE_HELP = ("📸 Yuzingizni yuboring:\n"
             "• yorug' joyda, to'g'ri kameraga qarab\n"
             "• ko'zoynak/niqobsiz, kadrda faqat siz\n"
             "• <b>dumaloq video</b> (xabar yozish maydonidagi mikrofon/video tugmasini bosib, "
             "🎥 rejimida yozing)"
             + ("" if LIVE_VIDEO_ONLY else "\n• yoki <b>selfi rasm</b>"))

LIVE_HELP = ("🎥 <b>3–4 soniyalik dumaloq video</b> yozing (xabar yozish maydonidagi "
             "mikrofon/video tugmasini bosib, 🎥 rejimiga o'ting):\n"
             "• yorug' joyda, kadrda faqat siz\n"
             "• kameraga qarab, <b>boshingizni sekin chapga, keyin o'ngga buring</b>\n"
             "• yuzingiz butun vaqt kadrda bo'lsin")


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


def _analyze_video(data: bytes, liveness: bool):
    """Videodan eng "to'g'ri qaragan" kadrni tanlab yuz kodini oladi.
    liveness=True bo'lsa bosh burilishini ham tekshiradi (rasm/ekran ko'rsatib aldashga qarshi)."""
    import cv2
    import face_recognition
    import numpy as np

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

    if liveness:
        ratios = np.array([g[0] for g in good])
        spread = float(np.percentile(ratios, 95) - np.percentile(ratios, 5))
        logging.info("Tirik tekshiruv: kadrlar=%d, yuzli=%d, burilish=%.3f (chegara %.3f)",
                     len(frames), len(good), spread, LIVENESS_MIN_YAW)
        if len(good) < max(4, len(frames) // 2):
            return None, "Yuzingiz videoning ko'p qismida ko'rinmadi. Yuzingiz butun vaqt kadrda bo'lsin."
        if spread < LIVENESS_MIN_YAW:
            return None, ("Jonli tekshiruvdan o'tmadi: bosh burilishi sezilmadi.\n"
                          "3–4 soniya ichida boshingizni sekin chapga, keyin o'ngga buring va qayta yuboring.")

    best = min(good, key=lambda g: abs(g[0] - 0.5))[1]
    locs = face_recognition.face_locations(best)
    if len(locs) != 1:
        return None, "Yuz aniq topilmadi. Qayta yuboring."
    return face_recognition.face_encodings(best, locs)[0], None


def _encode_face(data: bytes, is_video: bool, liveness: bool = False):
    """(encoding, xato_matni) qaytaradi."""
    import face_recognition
    if is_video:
        return _analyze_video(data, liveness)
    img = face_recognition.load_image_file(io.BytesIO(data))
    locs = face_recognition.face_locations(img)
    if not locs:
        return None, "Yuz topilmadi. Yorug'roq joyda, kameraga to'g'ri qarab qayta yuboring."
    if len(locs) > 1:
        return None, "Kadrda bir nechta yuz bor. Faqat o'zingiz bo'lishingiz kerak."
    return face_recognition.face_encodings(img, locs)[0], None


async def extract_face(m: Message, liveness: bool = False):
    """Xabardan (rasm yoki dumaloq video) yuz kodini oladi -> (enc, xato)."""
    if getattr(m, "forward_origin", None) or getattr(m, "forward_date", None):
        return None, "Forward qilingan xabar qabul qilinmaydi."
    if m.video_note:
        file_id, is_video = m.video_note.file_id, True
    elif m.photo and not LIVE_VIDEO_ONLY and not liveness:
        file_id, is_video = m.photo[-1].file_id, False
    elif LIVE_VIDEO_ONLY or liveness:
        return None, "Faqat dumaloq video qabul qilinadi (🎥 rejimida yozing)."
    else:
        return None, "Selfi rasm yoki dumaloq video yuboring."
    buf = io.BytesIO()
    await bot.download(file_id, destination=buf)
    try:
        return await asyncio.to_thread(_encode_face, buf.getvalue(), is_video, liveness)
    except Exception:
        logging.exception("Yuzni qayta ishlashda xato")
        return None, "Yuzni qayta ishlashda xatolik. Qayta urinib ko'ring."


# ------------------------------ RO'YXATDAN O'TISH ------------------------------
def admin_commands_text(uid) -> str:
    text = ("👮 <b>Siz adminsiz. Buyruqlar:</b>\n\n"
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
    if uid in SUPER_ADMINS:
        text += ("\n\n<b>Bosh admin:</b>\n"
                 "/bolimlar — bo'limlar ro'yxati\n"
                 "/bolim_qosh Nom — yangi bo'lim qo'shish\n"
                 "/bolim_ochir ID — bo'limni o'chirish\n"
                 "/ishchi_bolim ISHCHI_ID BOLIM_ID — ishchini bo'limga o'tkazish\n"
                 "/adminlar — adminlar ro'yxati\n"
                 "/admin_qosh ID — hamma bo'limni ko'radigan admin qo'shish\n"
                 "/admin_qosh ID BOLIM_ID — faqat bitta bo'lim admini qo'shish\n"
                 "/admin_ochir ID — adminni olib tashlash\n"
                 "/filiallar — filiallar ro'yxati\n"
                 "/ishchi_filial ISHCHI_ID FILIAL_NO — ishchi filialini o'zgartirish\n"
                 "/jarima_ochir ID 2026-10-21 — o'sha kundagi jarimani bekor qilish\n"
                 "/yuz_reset ID — ishchi yuzini qayta ro'yxatga oldirish\n"
                 "/ishchi_ochir ID — ishchini o'chirish\n\n"
                 "ℹ️ Telegram ID ni ishchi o'zi @userinfobot orqali bilib oladi; "
                 "ro'yxatdan o'tgan ishchilarning ID si /ishchilar da chiqadi.")
    return text


@dp.message(CommandStart())
async def start(m: Message, state: FSMContext):
    await state.clear()
    if admin_scope(m.from_user.id) is not None:
        await m.answer(admin_commands_text(m.from_user.id), parse_mode="HTML",
                       reply_markup=main_menu() if get_user(m.from_user.id) else ReplyKeyboardRemove())
        if app_inline_button():
            await m.answer("📊 Jarima va kechikishlarni filiallar bo'yicha ko'rish:", reply_markup=app_inline_button())
            await set_app_button(m.from_user.id)
        return
    if get_user(m.from_user.id):
        await m.answer("Xush kelibsiz! Tugmalardan foydalaning 👇", reply_markup=main_menu())
        return
    if get_pending(m.from_user.id):
        await m.answer("⏳ Arizangiz admin tasdiqlashini kutmoqda. Tasdiqlangach sizga xabar keladi.")
        return
    await m.answer("Assalomu alaykum! Ro'yxatdan o'tish uchun <b>ism va familiyangizni</b> yozing:",
                   parse_mode="HTML", reply_markup=ReplyKeyboardRemove())
    await state.set_state(Reg.name)


@dp.message(Command("royxat"))
async def self_register(m: Message, state: FSMContext):
    """Admin ham (yoki istalgan kishi) o'zi ishchi sifatida ro'yxatdan o'tishi uchun."""
    if get_user(m.from_user.id):
        await m.answer("Siz allaqachon ro'yxatdan o'tgansiz.", reply_markup=main_menu())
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
    name = (m.text or "").strip()
    if len(name) < 3:
        await m.answer("Iltimos, to'liq ism-familiyangizni yozing.")
        return
    await state.update_data(name=name)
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
            user.id, FACE_HELP + "\n\n🔒 Rasmingiz saqlanmaydi, faqat davomat uchun raqamli yuz kodi olinadi.",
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
                           reply_markup=main_menu())


@dp.message(Reg.face)
async def reg_face(m: Message, state: FSMContext):
    enc, err = await extract_face(m)
    if err:
        await m.answer("❌ " + err)
        return
    data = await state.get_data()
    await complete_reg(m.from_user, state, data["dept_id"], enc)


async def complete_reg(user, state: FSMContext, dept_id, enc):
    data = await state.get_data()
    office = data.get("office")
    auto = (not APPROVAL_REQUIRED) or admin_scope(user.id) is not None
    db.execute("INSERT OR REPLACE INTO users(id, name, dept_id, active, face, created, office, pending) "
               "VALUES(?,?,?,?,?,?,?,?)",
               (user.id, data["name"], dept_id, 1 if auto else 0,
                enc.tobytes() if enc is not None else None,
                now().strftime("%Y-%m-%d"), office, 0 if auto else 1))
    db.commit()
    await state.clear()
    if auto:
        await bot.send_message(user.id, f"✅ Ro'yxatdan o'tdingiz, {data['name']}!\n"
                                        f"Bo'lim: {dept_name(dept_id)}\n"
                                        f"Filial: {office or '—'}", reply_markup=main_menu())
        await notify_admins_for(dept_id, f"🆕 Yangi ishchi: {data['name']} ({dept_name(dept_id)}, {office or '—'})")
        return
    await bot.send_message(user.id, f"✅ Arizangiz yuborildi, {data['name']}!\n"
                                    "⏳ Admin tasdiqlagach sizga xabar beramiz. Shundan keyin davomatni belgilay olasiz.",
                           reply_markup=ReplyKeyboardRemove())
    await notify_admins_for(dept_id, application_text(get_pending(user.id)),
                            reply_markup=review_keyboard(user.id))


@dp.message(StateFilter(Mark.waiting_location, Mark.waiting_face, Reg.update_face),
            F.text == "❌ Bekor qilish")
async def cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=main_menu())


@dp.message(Reg.update_face)
async def update_face(m: Message, state: FSMContext):
    enc, err = await extract_face(m)
    if err:
        await m.answer("❌ " + err)
        return
    db.execute("UPDATE users SET face=? WHERE id=?", (enc.tobytes(), m.from_user.id))
    db.commit()
    await state.clear()
    await m.answer("✅ Yuzingiz ro'yxatga olindi. Endi «✅ Keldim» ni bosing.", reply_markup=main_menu())


# ------------------------------ KELDIM / KETDIM ------------------------------
@dp.message(F.text.in_({"✅ Keldim", "🚪 Ketdim"}))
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
    if FACE_CHECK and (m.text == "✅ Keldim" or FACE_ON_OUT) and not get_user(m.from_user.id)["face"]:
        await state.set_state(Reg.update_face)
        await m.answer("Avval yuzingizni ro'yxatga olishimiz kerak.\n\n" + FACE_HELP,
                       parse_mode="HTML", reply_markup=face_menu())
        return
    action = "in" if m.text == "✅ Keldim" else "out"
    today = now().strftime("%Y-%m-%d")
    rec = db.execute("SELECT * FROM attendance WHERE user_id=? AND date=?",
                     (m.from_user.id, today)).fetchone()
    if action == "in" and rec:
        await m.answer(f"Siz bugun allaqachon {rec['in_time'][:5]} da kelgansiz.")
        return
    if action == "out":
        if not rec:
            await m.answer("Avval «✅ Keldim» ni bosing.")
            return
        if rec["out_time"]:
            await m.answer(f"Siz bugun allaqachon {rec['out_time'][:5]} da ketgansiz.")
            return
    await state.set_state(Mark.waiting_location)
    await state.update_data(action=action)
    await m.answer("📍 Joylashuvingizni yuboring (pastdagi tugmani bosing).\n"
                   "Faqat ofis hududida qabul qilinadi.", reply_markup=location_menu())


@dp.message(Mark.waiting_location, F.location)
async def got_location(m: Message, state: FSMContext):
    # Boshqadan forward qilingan lokatsiyani rad etamiz
    if getattr(m, "forward_origin", None) or getattr(m, "forward_date", None):
        await m.answer("❌ Forward qilingan joylashuv qabul qilinmaydi. "
                       "Tugma orqali o'zingizning joylashuvingizni yuboring.")
        return

    if STRICT_LOCATION:
        loc = m.location
        if loc.horizontal_accuracy is None or loc.live_period:
            await m.answer("❌ Xaritadan tanlangan yoki jonli joylashuv qabul qilinmaydi.\n"
                           "Pastdagi «📍 Joylashuvni yuborish» tugmasi orqali hozirgi joylashuvingizni yuboring.")
            return
        if MAX_ACCURACY_M and loc.horizontal_accuracy > MAX_ACCURACY_M:
            await m.answer(f"❌ GPS aniqligi past ({int(loc.horizontal_accuracy)} m). "
                           f"Ochiqroq joyga (deraza yonida/ko'chada) chiqib, qayta yuboring.")
            return

    user = get_user(m.from_user.id)
    lat, lon = m.location.latitude, m.location.longitude
    mine = allowed_offices(user)
    office, dist = min(((o, haversine(lat, lon, o["lat"], o["lon"])) for o in mine), key=lambda x: x[1])
    if dist > MAX_DISTANCE_M:
        extra = ""
        if STRICT_BRANCH:
            near = [o for _, o in configured_offices()
                    if o not in mine and haversine(lat, lon, o["lat"], o["lon"]) <= MAX_DISTANCE_M]
            if near:
                extra = (f"\nℹ️ Siz «{near[0]['name']}» hududidasiz, lekin «{office['name']}» ga biriktirilgansiz. "
                         f"Filialingiz noto'g'ri bo'lsa, adminga murojaat qiling.")
        await m.answer(f"❌ Siz filialdan uzoqdasiz.\n"
                       f"{office['name']} — {int(dist)} m.\n"
                       f"Belgilash uchun filialdan {MAX_DISTANCE_M} m ichida bo'lishingiz kerak." + extra,
                       reply_markup=main_menu())
        await state.clear()
        return

    await state.update_data(dist=int(dist), office=office["name"], attempts=0)
    if FACE_CHECK and ((await state.get_data()).get("action") == "in" or FACE_ON_OUT):
        await state.set_state(Mark.waiting_face)
        await m.answer("✅ Joylashuv tasdiqlandi.\n\n" + (LIVE_HELP if LIVENESS_CHECK else FACE_HELP), parse_mode="HTML",
                       reply_markup=face_menu())
        return
    await finalize_mark(m, state, int(dist))


@dp.message(Mark.waiting_face)
async def got_face(m: Message, state: FSMContext):
    import face_recognition
    import numpy as np

    data = await state.get_data()
    user = get_user(m.from_user.id)
    if not user["face"]:
        await state.clear()
        await m.answer("Yuz ma'lumotingiz o'chirilgan. «✅ Keldim» ni bosib yuzingizni qayta ro'yxatga oling.",
                       reply_markup=main_menu())
        return
    enc, err = await extract_face(m, liveness=LIVENESS_CHECK)
    if err:
        await m.answer("❌ " + err)
        return

    known = np.frombuffer(user["face"], dtype=np.float64)
    d = float(face_recognition.face_distance([known], enc)[0])
    if d > FACE_TOLERANCE:
        attempts = data.get("attempts", 0) + 1
        await state.update_data(attempts=attempts)
        if attempts >= MAX_FACE_ATTEMPTS:
            await state.clear()
            await m.answer("❌ Yuz mos kelmadi. Urinishlar tugadi.", reply_markup=main_menu())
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
    t = now()
    today, tstr = t.strftime("%Y-%m-%d"), t.strftime("%H:%M:%S")

    if action == "in":
        start_dt = datetime.combine(t.date(), user_schedule(user)[0], tzinfo=TZ)
        diff = int((t - start_dt).total_seconds() // 60)
        late = diff if diff > LATE_GRACE_MIN else 0
        db.execute("INSERT OR IGNORE INTO attendance(user_id,date,in_time,late_min,in_dist,in_office) "
                   "VALUES(?,?,?,?,?,?)", (m.from_user.id, today, tstr, late, dist, office))
        db.commit()
        if late:
            add_fine(m.from_user.id, today, "late", LATE_FINE)
            await m.answer(f"⚠️ Keldingiz: {tstr[:5]}\nKechikish: <b>{late} daqiqa</b>\n"
                           f"💸 Jarima: <b>{money(LATE_FINE)}</b>",
                           parse_mode="HTML", reply_markup=main_menu())
            await notify_admins_for(
                user["dept_id"], f"⏰ Kech qoldi: {user['name']} — {tstr[:5]} "
                                 f"({late} daqiqa) | Jarima: {money(LATE_FINE)}")
        else:
            await m.answer(f"✅ Keldingiz: {tstr[:5]} ({office}). Ishingizga omad!", reply_markup=main_menu())
    else:
        db.execute("UPDATE attendance SET out_time=?, out_dist=?, out_office=? WHERE user_id=? AND date=?",
                   (tstr, dist, office, m.from_user.id, today))
        db.commit()
        await m.answer(f"🚪 Ketdingiz: {tstr[:5]} ({office}). Xayr, ko'rishguncha!", reply_markup=main_menu())
    await state.clear()


@dp.message(Mark.waiting_location)
async def not_location(m: Message):
    await m.answer("Iltimos, «📍 Joylashuvni yuborish» tugmasini bosing yoki «❌ Bekor qilish».")


# --------------------------- ISHCHI: MENING DAVOMATIM ---------------------------
@dp.message(F.text == "📅 Mening davomatim")
async def my_attendance(m: Message):
    user = get_user(m.from_user.id)
    if not user:
        return
    month = now().strftime("%Y-%m")
    rows = db.execute("SELECT * FROM attendance WHERE user_id=? AND date LIKE ? ORDER BY date",
                      (m.from_user.id, month + "%")).fetchall()
    finalize_absences()
    manual = db.execute("SELECT * FROM manual_fines WHERE user_id=? AND date LIKE ? AND cancelled=0 "
                        "ORDER BY date, id", (m.from_user.id, month + "%")).fetchall()
    head = f"📅 {month}\n🕒 Ish vaqtingiz: {schedule_text(user)}"
    if not rows and not manual:
        await m.answer(head + "\n\nBu oy hali yozuv yo'q.")
        return
    lines, late_total = [], 0
    for r in rows:
        late_total += r["late_min"]
        out = r["out_time"][:5] if r["out_time"] else "—"
        mark = f" ⚠️{r['late_min']}d" if r["late_min"] else ""
        lines.append(f"{r['date'][8:]}: {r['in_time'][:5]} → {out}{mark}")
    auto_fine = db.execute("SELECT COALESCE(SUM(amount),0) AS s FROM fines WHERE user_id=? AND date LIKE ?",
                           (m.from_user.id, month + "%")).fetchone()["s"]
    man_total = sum(g["amount"] for g in manual)
    text = head + ("\n\n" + "\n".join(lines) if lines else "")
    text += f"\n\nJami kechikish: {late_total} daqiqa"
    if manual:
        text += "\n\n📝 Qo'lda yozilgan jarimalar:\n" + "\n".join(
            f"• {g['date'][8:]}.{g['date'][5:7]} — {money(g['amount'])} — {g['reason']}" for g in manual)
    text += f"\n💸 Shu oy jarima: {money(auto_fine + man_total)}"
    await m.answer(text)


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
        if m.from_user.id not in SUPER_ADMINS:
            await m.answer("⛔ Bu buyruq faqat bosh admin uchun.")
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


@dp.message(Command("kelmaganlar"))
@need_admin
async def absent_cmd(m: Message, scope):
    today = now().strftime("%Y-%m-%d")
    rows = db.execute("""
        SELECT u.name, u.dept_id FROM users u
        WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d)
          AND NOT EXISTS (SELECT 1 FROM attendance a WHERE a.user_id=u.id AND a.date=:t)
        ORDER BY u.name""", {"t": today, "d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer("✅ Hamma kelgan!")
        return
    await m.answer(f"❌ Bugun kelmaganlar ({len(rows)}):\n\n" +
                   "\n".join(f"• {r['name']} ({dept_name(r['dept_id'])})" for r in rows))


@dp.message(Command("kechqolganlar"))
@need_admin
async def late_cmd(m: Message, scope):
    today = now().strftime("%Y-%m-%d")
    rows = db.execute("""
        SELECT u.name, u.dept_id, a.in_time, a.late_min FROM users u
        JOIN attendance a ON a.user_id=u.id
        WHERE a.date=:t AND a.late_min>0 AND u.active=1 AND (:d IS NULL OR u.dept_id=:d)
        ORDER BY a.late_min DESC""", {"t": today, "d": scope_param(scope)}).fetchall()
    if not rows:
        await m.answer("Bugun kech qolgan yo'q 👍")
        return
    await m.answer("⏰ Bugun kech qolganlar:\n\n" + "\n".join(
        f"• {r['name']} ({dept_name(r['dept_id'])}): {r['in_time'][:5]} — {r['late_min']} daqiqa"
        for r in rows))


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
    for f in fine_rows:
        fine_day[(f["user_id"], f["date"])] = fine_day.get((f["user_id"], f["date"]), 0) + f["amount"]
    manual_rows = db.execute("SELECT * FROM manual_fines WHERE date LIKE ? ORDER BY date, id",
                             (month + "%",)).fetchall()
    manual_day = {}
    for g in manual_rows:
        if not g["cancelled"]:
            manual_day[(g["user_id"], g["date"])] = manual_day.get((g["user_id"], g["date"]), 0) + g["amount"]
    today_d = now().date()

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
               "Kech qolish jarimasi", "Kelmaganlik jarimasi", "Qo'lda jarimalar", "JAMI JARIMA (so'm)"])
    style_header(ws, 14)
    sum_late_f = sum_abs_f = sum_man_f = 0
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
                     and d.strftime("%Y-%m-%d") > created)
        user_workdays = sum(1 for d in workdays if d.strftime("%Y-%m-%d") >= created)
        late_f = sum(f["amount"] for f in fine_rows if f["user_id"] == u["id"] and f["kind"] == "late")
        abs_f = sum(f["amount"] for f in fine_rows if f["user_id"] == u["id"] and f["kind"] == "absent")
        man_f = sum(g["amount"] for g in manual_rows if g["user_id"] == u["id"] and not g["cancelled"])
        sum_late_f += late_f
        sum_abs_f += abs_f
        sum_man_f += man_f
        ws.append([i, u["name"], dept_name(u["dept_id"]), schedule_text(u), user_workdays, came, absent,
                   late_n, late_sum, round(secs / 3600, 1), late_f, abs_f, man_f, late_f + abs_f + man_f])
    ws.append(["", "JAMI", "", "", "", "", "", "", "", "", sum_late_f, sum_abs_f, sum_man_f,
               sum_late_f + sum_abs_f + sum_man_f])
    for c in range(1, 15):
        ws.cell(row=ws.max_row, column=c).font = Font(bold=True)
    autosize(ws)

    # --- 2-varaq: Kunlik tafsilot ---
    ws2 = wb.create_sheet("Kunlik")
    ws2.append(["Sana", "Ism-familiya", "Bo'lim", "Keldi", "Ketdi", "Kechikish (daq)",
                "Filialdan masofa (m)", "Holat", "Jarima (so'm)", "Filial"])
    style_header(ws2, 10)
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
                            r["in_dist"], status, fine, r["in_office"] or ""])
                if r["late_min"]:
                    for c in range(1, 11):
                        ws2.cell(row=ws2.max_row, column=c).fill = late_fill
            else:
                if d < today_d and ds <= created:
                    # ro'yxatdan o'tgan kuni kelmagan: jarima yozilmaydi, qizil bo'yalmaydi
                    ws2.append([ds, u["name"], dept_name(u["dept_id"]), "", "", "", "", "Ro'yxat kuni", fine, ""])
                    continue
                status = "Hali kelmadi" if d >= today_d else "Kelmadi"
                ws2.append([ds, u["name"], dept_name(u["dept_id"]), "", "", "", "", status, fine, ""])
                for c in range(1, 11):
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
                                  r["late_min"], fine_day.get((u["id"], ds_), 0)))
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

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@dp.message(Command("hisobot"))
@need_admin
async def report_cmd(m: Message, scope):
    parts = (m.text or "").split()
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
    await m.answer(f"✅ Bo'lim qo'shildi: {name}\n/bolimlar — ro'yxat va ID lar")


@dp.message(Command("adminlar"))
@need_super
async def admins_cmd(m: Message):
    lines = [f"{uid} — bosh admin (hamma bo'lim)" for uid in sorted(SUPER_ADMINS)]
    for r in db.execute("SELECT user_id, dept_id FROM admins ORDER BY user_id").fetchall():
        u = db.execute("SELECT name FROM users WHERE id=?", (r["user_id"],)).fetchone()
        who = f" ({u['name']})" if u else ""
        scope = "hamma bo'lim" if r["dept_id"] is None else dept_name(r["dept_id"])
        lines.append(f"{r['user_id']}{who} — {scope}")
    await m.answer("👮 Adminlar:\n\n" + "\n".join(lines))


@dp.message(Command("admin_qosh"))
@need_super
async def admin_add(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format:\n/admin_qosh ID — hamma bo'limni ko'radigan admin\n"
                       "/admin_qosh ID BOLIM_ID — faqat shu bo'limning admini")
        return
    uid, dept_id = int(p[1]), None
    if uid in SUPER_ADMINS:
        await m.answer("Bu foydalanuvchi allaqachon bosh admin.")
        return
    if len(p) > 2:
        if not p[2].isdigit() or not db.execute("SELECT 1 FROM departments WHERE id=?",
                                                (int(p[2]),)).fetchone():
            await m.answer("Bunday bo'lim yo'q. /bolimlar orqali ID larni ko'ring.")
            return
        dept_id = int(p[2])
    db.execute("INSERT OR REPLACE INTO admins(user_id, dept_id) VALUES(?,?)", (uid, dept_id))
    db.commit()
    scope = "hamma bo'lim" if dept_id is None else dept_name(dept_id)
    await m.answer(f"✅ {uid} admin qilindi ({scope}).")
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
        await m.answer("Bosh adminni bot orqali olib tashlab bo'lmaydi (SUPER_ADMINS fayl ichida).")
        return
    cur = db.execute("DELETE FROM admins WHERE user_id=?", (int(p[1]),))
    db.commit()
    if cur.rowcount:
        try:
            await bot.set_chat_menu_button(chat_id=int(p[1]), menu_button=MenuButtonDefault())
        except Exception:
            pass
    await m.answer("🗑 Admin olib tashlandi." if cur.rowcount else "Bunday admin topilmadi.")


@dp.message(Command("filiallar"))
@need_super
async def offices_cmd(m: Message):
    lines = []
    for i, o in enumerate(OFFICES, 1):
        ok = o.get("lat") is not None and o.get("lon") is not None
        cnt = db.execute("SELECT COUNT(*) c FROM users WHERE active=1 AND office=?", (o["name"],)).fetchone()["c"]
        lines.append(f"{i} — {o['name']} | ishchilar: {cnt}" + ("" if ok else " | ⚠️ koordinata yozilmagan"))
    await m.answer("🏢 Filiallar:\n\n" + "\n".join(lines))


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
    await m.answer("✅ Bo'lim o'zgartirildi.")


@dp.message(Command("kunlik"))
@need_admin
async def daily_cmd(m: Message, scope):
    finalize_absences()
    await send_long(m.from_user.id, morning_text(scope))


@dp.message(Command("jarimalar"))
@need_admin
async def fines_cmd(m: Message, scope):
    parts = (m.text or "").split()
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
                    WHERE f.user_id=u.id AND f.date LIKE :m AND f.kind='absent'), 0) AS abs_f,
          COALESCE((SELECT SUM(amount) FROM manual_fines g
                    WHERE g.user_id=u.id AND g.date LIKE :m AND g.cancelled=0), 0)   AS man_f
        FROM users u WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d)""",
                      {"m": month + "%", "d": scope_param(scope)}).fetchall()
    rows = sorted((r for r in rows if r["late_f"] + r["abs_f"] + r["man_f"] > 0),
                  key=lambda r: -(r["late_f"] + r["abs_f"] + r["man_f"]))
    if not rows:
        await m.answer(f"{month} oyida jarima yo'q 👍")
        return
    total = sum(r["late_f"] + r["abs_f"] + r["man_f"] for r in rows)
    lines = [f"• {esc(r['name'])}: kech qolish {money(r['late_f'])}, kelmagan {money(r['abs_f'])}"
             + (f", qo'lda {money(r['man_f'])}" if r["man_f"] else "")
             + f" → <b>{money(r['late_f'] + r['abs_f'] + r['man_f'])}</b>" for r in rows]
    await send_long(m.from_user.id, f"💸 <b>{month} jarimalar</b>\n\n" + "\n".join(lines) +
                    f"\n\n<b>Jami: {money(total)}</b>")


@dp.message(Command("jarima_ochir"))
@need_super
async def fine_cancel(m: Message):
    p = (m.text or "").split()
    try:
        uid = int(p[1])
        datetime.strptime(p[2], "%Y-%m-%d")
    except (IndexError, ValueError):
        await m.answer("Format: /jarima_ochir ISHCHI_ID 2026-10-21\n"
                       "(Kasallik/ruxsat uchun kelajak kunga ham oldindan ishlatsa bo'ladi)")
        return
    db.execute("UPDATE fines SET amount=0 WHERE user_id=? AND date=?", (uid, p[2]))
    # kelmaganlik jarimasi keyinroq yozilib ketmasligi uchun 0 summali belgi qo'yamiz
    db.execute("INSERT OR IGNORE INTO fines(user_id,date,kind,amount) VALUES(?,?,'absent',0)",
               (uid, p[2]))
    db.commit()
    await m.answer(f"✅ {p[2]} kuni uchun jarima bekor qilindi.")


@dp.message(Command("yuz_reset"))
@need_super
async def face_reset(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /yuz_reset ISHCHI_ID\n(Ishchi keyingi «Keldim»da yuzini qayta ro'yxatdan o'tkazadi)")
        return
    db.execute("UPDATE users SET face=NULL WHERE id=?", (int(p[1]),))
    db.commit()
    await m.answer("✅ Yuz ma'lumoti o'chirildi. Ishchi qayta ro'yxatga oladi.")


@dp.message(Command("ishchi_ochir"))
@need_super
async def worker_del(m: Message):
    p = (m.text or "").split()
    if len(p) < 2 or not p[1].isdigit():
        await m.answer("Format: /ishchi_ochir ISHCHI_ID")
        return
    db.execute("UPDATE users SET active=0 WHERE id=?", (int(p[1]),))
    db.commit()
    await m.answer("🗑 Ishchi o'chirildi (eski hisobotlar saqlanadi).")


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
    await m.answer("Bekor qilindi.", reply_markup=main_menu() if get_user(m.from_user.id) else None)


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
                                     f"📝 Sabab: {reason}\n\nTasdiqlasangiz, ishchiga darrov xabar yuboriladi.",
                           reply_markup=kb)


@dp.message(Command("jarima"))
async def fine_cmd(m: Message, state: FSMContext):
    scope = admin_scope(m.from_user.id)
    if scope is None:
        await m.answer("⛔ Bu buyruq faqat adminlar uchun.")
        return
    parts = (m.text or "").split(maxsplit=3)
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
    delivered = True
    try:
        await bot.send_message(u["id"], f"💸 Sizga jarima yozildi\n\nSumma: {money(data['amount'])}\n"
                                        f"Sabab: {data['reason']}\nSana: {t:%d.%m.%Y}\n\n"
                                        "Savollar bo'lsa, adminga murojaat qiling.")
    except Exception:
        delivered = False
    await edit_or_send(c, f"✅ Jarima #{fid} yozildi: {u['name']} — {money(data['amount'])} ({data['reason']}).\n"
                          + ("📨 Ishchiga xabar yuborildi." if delivered else
                             "⚠️ Ishchiga xabar yetib bormadi (u botni bloklagan bo'lishi mumkin)."))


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
    await m.answer(f"✅ Jarima #{g['id']} bekor qilindi: {g['name']} — {money(g['amount'])}.")
    try:
        await bot.send_message(g["user_id"], f"✅ Sizga yozilgan jarima bekor qilindi:\n"
                                             f"{money(g['amount'])} — {g['reason']}")
    except Exception:
        pass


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
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root{--bg:var(--tg-theme-bg-color,#fff);--tx:var(--tg-theme-text-color,#111);--hint:var(--tg-theme-hint-color,#8a8a8e);
--card:var(--tg-theme-secondary-bg-color,#f2f2f7);--btn:var(--tg-theme-button-color,#2481cc);--btx:var(--tg-theme-button-text-color,#fff);
--red:#e5484d;--grn:#2da44e;--org:#f08c00}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;background:var(--bg);color:var(--tx);font:15px/1.35 -apple-system,Roboto,Arial,sans-serif;padding-bottom:30px}
.top{position:sticky;top:0;z-index:5;background:var(--bg);padding:8px 10px 6px;border-bottom:1px solid var(--card)}
.tabs,.periods{display:flex;gap:6px;overflow-x:auto;scrollbar-width:none}
.tabs::-webkit-scrollbar,.periods::-webkit-scrollbar{display:none}
.tab{flex:0 0 auto;padding:8px 13px;border-radius:18px;background:var(--card);font-weight:600;white-space:nowrap;cursor:pointer}
.tab.on{background:var(--btn);color:var(--btx)}
.tab small{opacity:.8;font-weight:500;margin-left:3px}
.periods{margin-top:7px}
.chip{flex:0 0 auto;padding:5px 11px;border-radius:14px;border:1px solid var(--card);color:var(--hint);font-size:13px;cursor:pointer}
.chip.on{border-color:var(--btn);color:var(--btn);font-weight:600}
.search{width:100%;margin-top:7px;padding:8px 11px;border-radius:10px;border:1px solid var(--card);background:var(--card);color:var(--tx);font-size:14px;outline:none}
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
.st{display:inline-block;font-size:11.5px;font-weight:600;padding:2px 8px;border-radius:9px;margin-top:5px}
.st.ok{background:#2da44e22;color:var(--grn)}.st.late{background:#f08c0026;color:var(--org)}
.st.abs{background:#e5484d22;color:var(--red)}.st.wait,.st.off{background:#8884;color:var(--hint)}
.r2{display:flex;flex-wrap:wrap;gap:4px 12px;margin-top:6px;font-size:13px;color:var(--hint)}
.r2 b{color:var(--tx);font-weight:600}
.empty,.err{text-align:center;color:var(--hint);padding:40px 20px}.err{color:var(--red)}
.upd{text-align:center;font-size:11.5px;color:var(--hint);padding:12px}
</style></head><body>
<div class="top">
  <div class="tabs" id="tabs"></div>
  <div class="periods" id="periods"></div>
  <input class="search" id="q" placeholder="🔎 Ishchi ismi bo'yicha qidirish">
</div>
<div id="app"><div class="empty">Yuklanmoqda…</div></div>
<script>
const tg = window.Telegram && Telegram.WebApp;
if (tg) { tg.ready(); tg.expand(); }
const PERIODS = [["today","Bugun"],["month","Shu oy"],["prev","O'tgan oy"]];
let period = "month", branch = "all", data = null, q = "";
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const money = n => Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ") + " so'm";
function dur(m){ m = Math.round(m); if(!m) return "0 daq"; const h = Math.floor(m/60), r = m%60;
  return (h ? h + " soat " : "") + (r ? r + " daq" : ""); }
const STL = {ok:"✅ Vaqtida keldi", late:"⏰ Kech keldi", abs:"❌ Kelmagan", wait:"⏳ Hali kelmagan", off:"💤 Dam olish kuni"};

async function load(){
  try{
    const r = await fetch("/api/data", {method:"POST", headers:{"Content-Type":"application/json"},
      body: JSON.stringify({initData: tg ? tg.initData : "", period})});
    if(!r.ok){ throw new Error(r.status === 403 ? "Bu oyna faqat adminlar uchun." : "Server xatosi ("+r.status+")"); }
    data = await r.json(); render();
  }catch(e){ document.getElementById("app").innerHTML = '<div class="err">⚠️ '+esc(e.message)+'</div>'; }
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
  const st = w.today ? '<span class="st '+w.today.state+'">'+STL[w.today.state]+(w.today.in?" · "+esc(w.today.in):"")+
    (w.today.state==="late" ? " ("+w.today.late+" daq)" : "")+'</span>' : "";
  const parts = [];
  parts.push('⏰ Kech qolgan: <b>'+w.late_cnt+' marta</b>' + (w.late_min ? ' · <b>'+dur(w.late_min)+'</b>' : ''));
  if(w.abs_cnt) parts.push('❌ Kelmagan: <b>'+w.abs_cnt+' kun</b>');
  const br = [];
  if(w.late_f) br.push("kech qolish "+money(w.late_f));
  if(w.abs_f) br.push("kelmagan "+money(w.abs_f));
  if(w.man_f) br.push("qo'lda "+money(w.man_f));
  return '<div class="w"><div class="r1"><div><div class="nm">'+esc(w.name)+'</div><div class="dp">'+esc(w.dept)+'</div></div>'+
    '<div class="tot '+(w.total?'f':'z')+'">'+(w.total?money(w.total):'Jarima yo\'q')+'</div></div>'+st+
    '<div class="r2">'+parts.map(x=>'<span>'+x+'</span>').join("")+'</div>'+
    (br.length?'<div class="r2"><span>💸 '+br.join(" · ")+'</span></div>':'')+'</div>';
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
}
document.addEventListener("click", e => {
  const t = e.target.closest(".tab"), c = e.target.closest(".chip");
  if(t){ branch = t.dataset.b; render(); window.scrollTo(0,0); }
  if(c){ period = c.dataset.p; load(); }
});
document.getElementById("q").addEventListener("input", e => { q = e.target.value.trim().toLowerCase(); if(data) render(); });
drawBars(); load(); setInterval(load, 60000);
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
          (SELECT COUNT(*) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='absent' AND f.amount>0) AS abs_cnt,
          (SELECT COALESCE(SUM(f.amount),0) FROM fines f WHERE f.user_id=u.id AND f.date BETWEEN :a AND :b AND f.kind='absent') AS abs_f,
          (SELECT COALESCE(SUM(g.amount),0) FROM manual_fines g WHERE g.user_id=u.id AND g.date BETWEEN :a AND :b AND g.cancelled=0) AS man_f
        FROM users u WHERE u.active=1 AND (:d IS NULL OR u.dept_id=:d) ORDER BY u.name""",
                      {"a": d1, "b": d2, "d": scope_param(scope)}).fetchall()
    today = t.strftime("%Y-%m-%d")
    att = {r["user_id"]: r for r in db.execute(
        "SELECT user_id, in_time, late_min FROM attendance WHERE date=?", (today,))}
    workers = []
    for r in rows:
        s, _ = user_schedule(r)
        a = att.get(r["id"])
        if a:
            st = {"state": "late" if a["late_min"] > 0 else "ok", "in": (a["in_time"] or "")[:5],
                  "late": a["late_min"]}
        elif not is_workday(t.date()):
            st = {"state": "off"}
        else:
            st = {"state": "wait" if t.time() <= s else "abs"}
        workers.append({
            "id": r["id"], "name": r["name"], "dept": dept_name(r["dept_id"]),
            "branch": _branch_key(r["office"]),
            "late_cnt": r["late_cnt"], "late_min": r["late_min"], "late_f": r["late_f"],
            "abs_cnt": r["abs_cnt"], "abs_f": r["abs_f"], "man_f": r["man_f"],
            "total": r["late_f"] + r["abs_f"] + r["man_f"], "today": st})
    branches = [{"key": str(i + 1), "label": f"{i + 1}-filial", "name": o["name"]}
                for i, o in enumerate(OFFICES)]
    branches.append({"key": "none", "label": "Filial yo'q", "name": "Filial belgilanmagan"})
    return {"workers": workers, "branches": branches, "period_label": label,
            "updated": t.strftime("%H:%M")}


async def web_index(request):
    return web.Response(text=WEBAPP_HTML, content_type="text/html",
                        headers={"Cache-Control": "no-store"})


async def web_api(request):
    try:
        body = await request.json()
    except Exception:
        return web.json_response({"error": "bad request"}, status=400)
    uid = _tg_user_id(str(body.get("initData", "")))
    scope = admin_scope(uid) if uid else None
    if scope is None:
        return web.json_response({"error": "forbidden"}, status=403)
    period = body.get("period") if body.get("period") in ("today", "month", "prev") else "month"
    return web.json_response(webapp_data(scope, period), headers={"Cache-Control": "no-store"})


async def start_webapp():
    """Mini App serverini ishga tushiradi va adminlarga «Open App» tugmasini o'rnatadi."""
    if not WEBAPP_URL:
        logging.warning("⚠️ WEBAPP_URL yozilmagan — «Open App» oynasi o'chirilgan.")
        return
    if not WEBAPP_URL.startswith("https://"):
        logging.warning("⚠️ WEBAPP_URL https:// bilan boshlanishi shart — «Open App» o'chirilgan.")
        return
    app = web.Application()
    app.router.add_get("/", web_index)
    app.router.add_post("/api/data", web_api)
    runner = web.AppRunner(app)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", WEBAPP_PORT).start()
    logging.info("Mini App serveri: port %s", WEBAPP_PORT)
    for uid in admin_recipients():
        await set_app_button(uid)


async def set_app_button(uid):
    if not WEBAPP_URL.startswith("https://"):
        return
    try:
        await bot.set_chat_menu_button(chat_id=uid, menu_button=MenuButtonWebApp(
            text="Open App", web_app=WebAppInfo(url=WEBAPP_URL)))
    except Exception:
        logging.warning("Menyu tugmasini o'rnatib bo'lmadi: %s", uid)


def app_inline_button():
    if not WEBAPP_URL.startswith("https://"):
        return None
    return InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(
        text="📊 Jarimalar va kechikishlar", web_app=WebAppInfo(url=WEBAPP_URL))]])


# ------------------------------------ ESLATMALAR ------------------------------------
async def reminder_loop():
    sent, sent_day = set(), None
    while True:
        t = now()
        today = t.strftime("%Y-%m-%d")
        if sent_day != today:
            sent.clear()
            sent_day = today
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
            for u in db.execute("SELECT * FROM users WHERE active=1").fetchall():
                s, e = user_schedule(u)
                in_hm = (datetime.combine(t.date(), s) - timedelta(minutes=REMINDER_BEFORE_MIN)).strftime("%H:%M")
                out_hm = e.strftime("%H:%M")
                if hm == in_hm and (u["id"], "in") not in sent:
                    sent.add((u["id"], "in"))
                    if u["id"] not in marks:
                        try:
                            await bot.send_message(u["id"], f"🔔 Xayrli tong! Ish boshlanishi: {s:%H:%M}. "
                                                            "Ishga kelganingizda «✅ Keldim» tugmasini bosib "
                                                            "davomatni belgilang.")
                        except Exception:
                            pass
                if hm == out_hm and (u["id"], "out") not in sent:
                    sent.add((u["id"], "out"))
                    if u["id"] in marks and marks[u["id"]] is None:
                        try:
                            await bot.send_message(u["id"], "🔔 Ish vaqti tugadi. Ketayotganda "
                                                            "«🚪 Ketdim» tugmasini bosishni unutmang.")
                        except Exception:
                            pass
        await asyncio.sleep(20)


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


async def main():
    _check_face_libs()
    if not configured_offices():
        raise SystemExit("Hech bir filialning koordinatasi yozilmagan (OFFICES).")
    for o in OFFICES:
        if o.get("lat") is None or o.get("lon") is None:
            logging.warning("⚠️ «%s» koordinatasi yozilmagan — ro'yxatdan o'tishda ko'rsatilmaydi.", o["name"])
    await clear_old_menu()
    asyncio.create_task(reminder_loop())
    await start_webapp()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
