"""
Talabalar xizmati boti (bitta fayl): mijoz boti + admin boti, to'lovni qo'lda tasdiqlash.

Ishga tushirish:
    pip install aiogram python-pptx python-docx google-genai groq
    python bot.py

Sozlamalar muhit o'zgaruvchilaridan (Codespaces Secrets) yoki .env fayldan olinadi.
Muhim joy: confirm_payment(order_id): keyin Payme/Click webhook ham shuni chaqiradi.
"""
import asyncio
import json
import logging
import math
import os
import random
import re
import sqlite3
import tempfile
import io
import time
import threading
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from aiogram import Bot, Dispatcher, F, Router
from aiogram.exceptions import TelegramForbiddenError, TelegramRetryAfter, TelegramUnauthorizedError
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    LinkPreviewOptions,
    Message,
    User,
)
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement as POxml
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches
from pptx.util import Pt as PPt

try:
    from dotenv import load_dotenv

    # Sozlamalar fayli: .env yoki bot.env (telefonda nuqtali nom noqulay bo'lgani uchun)
    for _name in (".env", "bot.env"):
        load_dotenv(Path(__file__).with_name(_name))
except ImportError:
    pass

CLIENT_TOKEN = os.environ["CLIENT_BOT_TOKEN"]
ADMIN_TOKEN = os.environ["ADMIN_BOT_TOKEN"]
# Ikkita admin akkaunt: ADMIN_IDS=111111,222222 (vergul bilan). Eski ADMIN_ID ham ishlaydi.
_raw_ids = os.environ.get("ADMIN_IDS") or os.environ.get("ADMIN_ID", "")
ADMIN_IDS = [int(x) for x in re.split(r"[,\s;]+", _raw_ids) if x.strip().lstrip("-").isdigit()]
if not ADMIN_IDS:
    raise SystemExit("ADMIN_IDS (yoki ADMIN_ID) berilmagan! Masalan: ADMIN_IDS=123456789,987654321")
ADMIN_ID = ADMIN_IDS[0]  # asosiy admin
CARD_NUMBER = os.getenv("CARD_NUMBER", "")
CARD_OWNER = os.getenv("CARD_OWNER", "")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "")
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY", "")  # ixtiyoriy
MISTRAL_API_KEY = os.getenv("MISTRAL_API_KEY", "")  # ixtiyoriy
NVIDIA_API_KEY = os.getenv("NVIDIA_API_KEY", "")  # ixtiyoriy (build.nvidia.com)
SAMBANOVA_API_KEY = os.getenv("SAMBANOVA_API_KEY", "")  # ixtiyoriy
COHERE_API_KEY = os.getenv("COHERE_API_KEY", "")  # ixtiyoriy
CLOUDFLARE_API_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN", "")  # ixtiyoriy (ACCOUNT_ID ham kerak)
CLOUDFLARE_ACCOUNT_ID = os.getenv("CLOUDFLARE_ACCOUNT_ID", "")
# AI_MODE=race: hamma AI'ga bir vaqtda so'rov, birinchi to'g'ri javob yutadi.
# AI_MODE=fallback: PROVIDERS tartibida birma-bir (birinchisi ishlamasa keyingisi).
AI_MODE = os.getenv("AI_MODE", "race").strip().lower()
PROVIDERS = [p.strip() for p in os.getenv("PROVIDERS", "gemini,groq,openrouter,mistral,nvidia,sambanova,cohere,cloudflare").split(",") if p.strip()]
# "Admin" so'zi bosilsa sizning lichkangizga olib boradi
ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "talababot_admin").lstrip("@")
ADMIN_LINK = f'<a href="https://t.me/{ADMIN_USERNAME}">Admin</a>'
NOPREV = LinkPreviewOptions(is_disabled=True)
TECH_DOWN = "Tizimda texnik nosozlik sodir bo'ldi. Bir necha daqiqadan so'ng qayta urining."
TECH_FAIL = (
    TECH_DOWN + " To'lov chekingizni saqlab qo'ying, agar buyurtma amalga oshmasa to'langan mablag' "
    "100% qaytarib beriladi. To'lovni qaytarib olishda to'lov cheki so'raladi, agar to'lov cheki bo'lmasa "
    "to'lov qaytarib berilmaydi."
)
AI_KINDS = ("pptx", "doc", "rewrite", "translate")  # AI ishlatadigan xizmatlar
MIN_ORDER = int(os.getenv("MIN_ORDER", "5000"))
FIRST_DISCOUNT = int(os.getenv("FIRST_ORDER_DISCOUNT", "10"))

WORDS_PER_PAGE = 280  # A4, 14 shrift, 1.5 interval
CHARS_PER_PAGE = 1800
DB_PATH = Path(os.getenv("DB_PATH") or Path(__file__).with_name("bot.db"))  # Render disk: DB_PATH=/data/bot.db

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("bot")

client_bot = Bot(CLIENT_TOKEN)
admin_bot = Bot(ADMIN_TOKEN)

# order_id -> [(chat_id, message_id), ...]: chek xabarlari (bittasi tasdiqlasa, ikkinchisidan tugmalar olib tashlanadi)
CHECK_MSGS: dict[int, list[tuple[int, int]]] = {}


async def to_admins(method: str, *args, **kwargs) -> list:
    """Xabarni BARCHA adminlarga yuboradi. Kamida bittasiga yetsa muvaffaqiyatli hisoblanadi."""
    sent, last_err = [], None
    for aid in ADMIN_IDS:
        try:
            sent.append(await getattr(admin_bot, method)(aid, *args, **kwargs))
        except Exception as e:
            last_err = e
            log.warning("Admin %s ga yuborilmadi (%s): %s", aid, method, str(e)[:100])
    if not sent and last_err:
        raise last_err
    return sent

# ---------------------------------------------------------------- XIZMATLAR VA NARXLAR
# kind: pptx | doc | rewrite | translate | format | manual
# titul=True: talabadan institut, fakultet, yo'nalish, guruh, ism va fan so'raladi
SERVICES = {
    "slide": dict(title="📊 Slayd", kind="pptx", titul=True, unit="slayd", price=500, min=3, max=30,
                  ask="Slayd mavzusini yozing."),
    "referat": dict(title="📄 Referat", kind="doc", titul=True, sectioned=True, unit="bet", price=1000,
                    min=5, max=30, ask="Referat mavzusini yozing."),
    "mustaqil": dict(title="📝 Mustaqil ish", kind="doc", titul=True, sectioned=True, unit="bet",
                     price=1000, min=3, max=20, ask="Mustaqil ish mavzusini yozing."),
    "kurs": dict(title="📚 Kurs ishi", kind="doc", titul=True, sectioned=True, unit="bet", price=2000,
                 min=15, max=50, ask="Kurs ishi mavzusini yozing."),
    "insho": dict(title="✍️ Insho / esse", kind="doc",
                  tiers=[("Qisqa (1-2 bet)", 5000, 1.5), ("Uzun (3-4 bet)", 8000, 3.5)],
                  ask="Insho mavzusini yozing."),
    "tezis": dict(title="🎓 Tezis / maqola", kind="doc", sectioned=True,
                  tiers=[("Tezis (2-3 bet)", 15000, 2.5), ("Ilmiy maqola (6-8 bet)", 25000, 7)],
                  ask="Mavzuni yozing."),
    "annot": dict(title="🗒 Annotatsiya / xulosa", kind="doc",
                  tiers=[("Annotatsiya", 3000, 0.7), ("Xulosa", 5000, 1.2)],
                  ask="Ish nomi yoki mavzusini yozing (annotatsiya/xulosa shu mavzuga yoziladi)."),
    "test": dict(title="❓ Test savollari (25 ta)", kind="doc", price=5000,
                 ask="Qaysi fan va mavzu bo'yicha test kerak?"),
    "rewrite": dict(title="🔁 Matnni qayta yozish", kind="rewrite", unit="bet", price=3000, max=30),
    "tarjima": dict(title="🌐 Tarjima", kind="translate", unit="bet", price=2000, max=30),
    "format": dict(title="📐 Rasmiylashtirish", kind="format", price=5000),
    "cv": dict(title="👤 Rezyume (CV)", kind="doc", price=10000, maxlen=3000,
               ask="Ma'lumotlaringizni yozing: ism, o'qish joyi va mutaxassislik, tajriba, ko'nikmalar, "
                   "tillar, yutuqlar, aloqa ma'lumotlari."),
    "motiv": dict(title="💌 Motivatsion xat", kind="doc", price=10000, maxlen=3000,
                  ask="Qaysi grant/stipendiya/ish uchun? O'zingiz haqingizda qisqacha yozing "
                      "(o'qish, yutuqlar, nega aynan siz mos ekansiz)."),
    "hisob": dict(title="📈 Hisob-grafik ishi", kind="manual", titul=True, price=15000, contact_admin=True,
                  contact_name="hisob-grafik"),
    "lab": dict(title="🧪 Laboratoriya ishi", kind="manual", titul=True, contact_admin=True,
                contact_name="laboratoriya",
                tiers=[("Oddiy", 10000, 0), ("Murakkab", 15000, 0)]),
}

LANGS = {"uz": "o'zbek tili (lotin yozuvi)", "ru": "rus tili", "en": "ingliz tili"}

# Talaba ma'lumotlari: birinchi 5 tasi saqlanadi, fan har buyurtmada qayta so'raladi
PROFILE_FIELDS = [
    ("inst", "Institut yoki universitet nomi", "Institut (universitet) to'liq nomini yozing:"),
    ("fak", "Fakultet", "Fakultet nomini yozing:"),
    ("yon", "Yo'nalish", "Ta'lim yo'nalishini yozing:"),
    ("guruh", "Guruh", "Guruh raqamini yozing (masalan: 21-01):"),
    ("ism", "Ism familiya", "Ism va familiyangizni yozing:"),
]
FAN_ASK = "Fan nomini yozing (ish shu fan bo'yicha bo'ladi):"


def fmt(n: int) -> str:
    return f"{int(n):,}".replace(",", " ")


def price_text(s: dict) -> str:
    if s.get("tiers"):
        return " / ".join(fmt(t[1]) for t in s["tiers"]) + " so'm"
    if s.get("unit"):
        return f"{fmt(s['price'])} so'm / {s['unit']}"
    return f"{fmt(s['price'])} so'm"


def price_list() -> str:
    lines = ["💰 <b>Narxlar</b>"]
    for s in SERVICES.values():
        if s.get("contact_admin"):  # qo'lda bajariladigan xizmatlar: narx ko'rsatilmaydi
            lines.append(f"{s['title']}: narxi topshiriqqa qarab {ADMIN_LINK} bilan kelishiladi")
        else:
            lines.append(f"{s['title']}: {price_text(s)}")
    if MIN_ORDER:
        lines.append(f"\nMinimal buyurtma: {fmt(MIN_ORDER)} so'm")
    if FIRST_DISCOUNT:
        lines.append(f"Birinchi buyurtmaga {FIRST_DISCOUNT}% chegirma 🎁")
    return "\n".join(lines)


# ---------------------------------------------------------------- BAZA
def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with db() as c:
        c.execute(
            """CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                username TEXT,
                service TEXT NOT NULL,
                details TEXT NOT NULL,
                amount INTEGER NOT NULL,
                status TEXT NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )"""
        )
        for col in ("notified INTEGER DEFAULT 0", "error TEXT"):  # xato haqida xabar berish uchun
            try:
                c.execute(f"ALTER TABLE orders ADD COLUMN {col}")
            except sqlite3.OperationalError:
                pass
        c.execute("CREATE TABLE IF NOT EXISTS profiles (user_id INTEGER PRIMARY KEY, data TEXT NOT NULL)")
        try:
            c.execute("ALTER TABLE profiles ADD COLUMN saved_at TEXT")  # eski bazalar uchun
        except sqlite3.OperationalError:
            pass
        c.execute(
            "CREATE TABLE IF NOT EXISTS users (user_id INTEGER PRIMARY KEY, username TEXT, "
            "active INTEGER DEFAULT 1, joined TEXT DEFAULT CURRENT_TIMESTAMP)"
        )
    # Holatlar: awaiting_payment -> waiting_confirm -> paid -> working -> done (rejected, failed ham bor)


def add_user(user: User):
    """Mijoz botidan foydalangan har bir kishi e'lon ro'yxatiga yoziladi."""
    with db() as c:
        c.execute("INSERT OR IGNORE INTO users (user_id, username) VALUES (?,?)", (user.id, user.username))
        c.execute("UPDATE users SET active=1, username=? WHERE user_id=?", (user.username, user.id))


def active_users() -> list:
    with db() as c:
        return [r["user_id"] for r in c.execute("SELECT user_id FROM users WHERE active=1")]


def mark_blocked(user_id: int):
    with db() as c:
        c.execute("UPDATE users SET active=0 WHERE user_id=?", (user_id,))


def get_profile(user_id: int):
    with db() as c:
        r = c.execute("SELECT data FROM profiles WHERE user_id=?", (user_id,)).fetchone()
    return json.loads(r["data"]) if r else None


def save_profile(user_id: int, data: dict):
    with db() as c:
        c.execute("INSERT OR REPLACE INTO profiles (user_id, data, saved_at) "
                  "VALUES (?,?,strftime('%Y-%m-%d %H:%M:%f','now'))",
                  (user_id, json.dumps(data, ensure_ascii=False)))


def delete_profile(user_id: int) -> bool:
    with db() as c:
        return c.execute("DELETE FROM profiles WHERE user_id=?", (user_id,)).rowcount > 0


def profile_text(p: dict) -> str:
    lines = [f"{label}: {p[k]}" for k, label, _ in PROFILE_FIELDS if p.get(k)]
    if p.get("fan"):
        lines.append(f"Fan: {p['fan']}")
    return "\n".join(lines)


DEFAULT_EXAMPLE = "Andijon davlat texnika instituti, Avtomobilsozlik, TVM, K-26-25, Familiya Ism"


def profile_example() -> str:
    """Namuna: eng oxirgi mijozning institut, fakultet, yo'nalish va guruhi.
    Ism-familiya boshqa mijozga ko'rsatilmaydi (shaxsiy ma'lumot), o'rniga «Familiya Ism» turadi."""
    try:
        with db() as c:
            r = c.execute("SELECT data FROM profiles ORDER BY saved_at DESC LIMIT 1").fetchone()
        if r:
            d = json.loads(r["data"])
            return f"{d['inst']}, {d['fak']}, {d['yon']}, {d['guruh']}, Familiya Ism"
    except Exception:
        pass
    return DEFAULT_EXAMPLE


def profile_ask() -> str:
    return (
        "Ishni boshlashdan oldin ma'lumotlaringiz kerak, ular titulga qo'yiladi.\n\n"
        "Bitta xabarda, vergul bilan ajratib yozing:\n"
        "Institut, fakultet, yo'nalish, guruh, ism familiya\n\n"
        f"Masalan:\n{profile_example()}\n\n"
        "(Institut nomida vergul ishlatmang. «fakulteti», «yo'nalishi», «guruh» so'zlarini yozish shart emas.)"
    )


def parse_profile(text: str):
    """Bitta xabardagi 5 qismni (institut, fakultet, yo'nalish, guruh, ism) ajratadi."""
    t = (text or "").strip()
    parts = t.split("\n") if t.count("\n") >= 4 else t.split(",")
    parts = [x.strip() for x in parts if x.strip()]
    if len(parts) != 5 or any(len(x) < 2 or len(x) > 150 for x in parts):
        return None
    return dict(zip([k for k, _, _ in PROFILE_FIELDS], parts))


def _cut(text: str, pattern: str) -> str:
    """Oxiridagi ortiqcha so'zni (masalan «fakulteti») olib tashlaydi, takrorlanib qolmasligi uchun."""
    return re.sub(r"\s+(?:" + pattern + r")\s*$", "", text.strip(), flags=re.I)


WORK_NAMES = {"slide": "taqdimoti", "referat": "referati", "mustaqil": "mustaqil ishi", "kurs": "kurs ishi"}


def title_sentence(prof: dict, key: str = "slide") -> str:
    """«Andijon davlat texnika instituti Avtomobilsozlik fakulteti TVM yo'nalishi K-26-25 guruh talabasi
    Kozimjonov Xabibilloning Materialshunoslik fanidan tayyorlagan mustaqil ishi»"""
    fak = _cut(prof["fak"], r"fakulteti|fakultet")
    yon = _cut(prof["yon"], r"yo.?nalishi|yo.?nalish")
    guruh = _cut(prof["guruh"], r"guruhi|guruh")
    fan = _cut(prof.get("fan", ""), r"fanidan|fani|fan")
    return (f"{prof['inst'].strip()} {fak} fakulteti {yon} yo'nalishi {guruh} guruh talabasi "
            f"{prof['ism'].strip()}ning {fan} fanidan tayyorlagan {WORK_NAMES.get(key, 'ishi')}")


def full_prof(d: dict):
    if not d.get("prof"):
        return None
    return {**d["prof"], "fan": d.get("fan", "")}


def unique_amount(base: int) -> int:
    """Har buyurtmaga noyob summa (masalan 5013), to'lovlar chalkashmasligi uchun."""
    with db() as c:
        rows = c.execute(
            "SELECT amount FROM orders WHERE status IN ('awaiting_payment','waiting_confirm')"
        ).fetchall()
    used = {r["amount"] for r in rows}
    for _ in range(500):
        cand = base + random.randint(1, 99)
        if cand not in used:
            return cand
    return base + random.randint(100, 999)


def calc_price(key: str, d: dict, user_id: int) -> tuple[int, bool]:
    s = SERVICES[key]
    if s.get("tiers"):
        base = s["tiers"][d["tier"]][1]
    elif s.get("unit"):
        base = d["count"] * s["price"]
    else:
        base = s["price"]
    base = max(base, MIN_ORDER)
    discounted = False
    if FIRST_DISCOUNT:
        with db() as c:
            n = c.execute(
                "SELECT COUNT(*) FROM orders WHERE user_id=? AND status IN ('paid','working','done')",
                (user_id,),
            ).fetchone()[0]
        if n == 0:
            base = int(round(base * (100 - FIRST_DISCOUNT) / 100 / 100.0)) * 100
            discounted = True
    return base, discounted


def summary(o, d: dict) -> str:
    s = SERVICES[o["service"]]
    lines = [s["title"]]
    if s.get("tiers"):
        lines.append(f"Tur: {s['tiers'][d['tier']][0]}")
    if d.get("topic"):
        lines.append(f"Mavzu: {d['topic'][:200]}")
    if d.get("count") and s.get("unit"):
        lines.append(f"Hajmi: {d['count']} {s['unit']}")
    if d.get("lang"):
        lines.append(f"Til: {LANGS[d['lang']]}")
    if d.get("prof"):
        lines.append(f"Talaba: {d['prof'].get('ism', '')}, {d['prof'].get('guruh', '')}")
        lines.append(f"Fan: {d.get('fan', '')}")
    return "\n".join(lines)


# ---------------------------------------------------------------- SUN'IY INTELLEKT (bir nechta bepul API, poyga)
class HttpErr(Exception):
    def __init__(self, code: int, body: str):
        super().__init__(f"HTTP {code}: {body}")
        self.code, self.body = code, body


def _http(url: str, payload=None, headers=None, timeout: int = 100):
    data = json.dumps(payload).encode() if payload is not None else None
    h = {"Content-Type": "application/json", "User-Agent": "talaba-bot/1.0"}
    h.update(headers or {})
    req = urllib.request.Request(url, data=data, headers=h, method="POST" if data else "GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raise HttpErr(e.code, e.read().decode("utf-8", "ignore")[:700]) from None


# Model nomlari tez-tez o'zgaradi. Bot har provayderning hozirgi modellar ro'yxatini API'dan oladi:
# eng tavsiya etilgan model birinchi, u band bo'lsa (limit, xato) shu provayderning keyingi modeliga o'tadi.
_NOCHAT = ["embed", "rerank", "guard", "safety", "reward", "retriev", "whisper", "tts", "audio", "moderation", "code"]
AI = {
    "gemini": dict(key=GEMINI_API_KEY, pinned=os.getenv("GEMINI_MODEL", ""), model="gemini-2.5-flash"),
    "groq": dict(key=GROQ_API_KEY, base="https://api.groq.com/openai/v1",
                 pinned=os.getenv("GROQ_MODEL", ""), model="openai/gpt-oss-120b", max_tokens=4500,
                 prefer=["gpt-oss-120b", "qwen3.6", "gpt-oss", "qwen", "llama"],
                 ban=_NOCHAT + ["compound", "orpheus"]),
    "openrouter": dict(key=OPENROUTER_API_KEY, base="https://openrouter.ai/api/v1",
                       pinned=os.getenv("OPENROUTER_MODEL", ""), model="openai/gpt-oss-120b:free",
                       prefer=["gpt-oss-120b", "nemotron-3-super", "gemma-4-31b", "llama-3.3-70b", "qwen", "gemma", "mistral"],
                       free_only=True, ban=_NOCHAT + ["vision"]),
    "mistral": dict(key=MISTRAL_API_KEY, base="https://api.mistral.ai/v1",
                    pinned=os.getenv("MISTRAL_MODEL", ""), model="mistral-small-latest",
                    prefer=["small", "medium", "large"],
                    ban=_NOCHAT + ["ocr", "codestral", "voxtral", "pixtral"]),
    "nvidia": dict(key=NVIDIA_API_KEY, base="https://integrate.api.nvidia.com/v1",
                   pinned=os.getenv("NVIDIA_MODEL", ""), model="meta/llama-3.3-70b-instruct",
                   prefer=["glm", "llama-3.3-70b", "llama-3.1-70b", "nemotron", "qwen", "mistral", "gemma"],
                   ban=_NOCHAT + ["vision", "vl", "clip", "parse", "cosmos", "flux", "stable", "bge", "pii"]),
    "sambanova": dict(key=SAMBANOVA_API_KEY, base="https://api.sambanova.ai/v1",
                      pinned=os.getenv("SAMBANOVA_MODEL", ""), model="Meta-Llama-3.3-70B-Instruct",
                      prefer=["Llama-3.3-70B", "gpt-oss", "DeepSeek", "Qwen", "Llama"], ban=_NOCHAT + ["e5"]),
    "cohere": dict(key=COHERE_API_KEY, base="https://api.cohere.ai/compatibility/v1",
                   pinned=os.getenv("COHERE_MODEL", ""), model="command-a-plus-05-2026",
                   prefer=["command-a", "command-r"], ban=_NOCHAT + ["vision", "translate"]),
    "cloudflare": dict(key=CLOUDFLARE_API_TOKEN if CLOUDFLARE_ACCOUNT_ID else "",
                       base=f"https://api.cloudflare.com/client/v4/accounts/{CLOUDFLARE_ACCOUNT_ID}/ai/v1",
                       pinned=os.getenv("CLOUDFLARE_MODEL", ""), model="@cf/meta/llama-3.3-70b-instruct-fp8-fast",
                       prefer=["llama-3.3-70b", "gpt-oss", "qwen", "llama", "mistral"], ban=_NOCHAT),
}
MAX_MODELS = 4  # bitta provayderda ko'pi bilan nechta modelga urinib ko'riladi
_resolved: dict = {}  # provayder -> oxirgi muvaffaqiyatli model
_banned: dict = {}  # provayder -> butunlay ishlamaydigan modellar (nomi eskirgan va h.k.)
_cool: dict = {}  # (provayder, model) -> shu vaqtgacha band (limit)
_models_cache: dict = {}  # provayder -> (vaqt, modellar ro'yxati)


def available_providers() -> list:
    order = PROVIDERS + [k for k in AI if k not in PROVIDERS]
    return [k for k in order if k in AI and AI[k]["key"]]


def _model(name: str) -> str:
    return _resolved.get(name) or "?"


def _ranker(cfg: dict):
    def rank(i):
        for n, pref in enumerate(cfg.get("prefer", [])):
            if pref.lower() in i.lower():
                return (n, "preview" in i or "lite" in i, i)
        return (99, False, i)
    return rank


def _candidates(name: str) -> list:
    """Provayderning hozirgi modellari, eng tavsiya etilgani birinchi."""
    cfg = AI[name]
    if name == "gemini":
        data = _http("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200",
                     headers={"x-goog-api-key": cfg["key"]})
        ids = [m["name"].split("/", 1)[1] for m in data.get("models", [])
               if "generateContent" in m.get("supportedGenerationMethods", [])]
        ids = [i for i in ids if "flash" in i and not any(x in i for x in ("image", "tts", "live", "audio", "embed"))]

        def gver(i):
            m = re.search(r"gemini-(\d+(?:\.\d+)?)", i)
            return float(m.group(1)) if m else 0.0

        # eng yangi versiya birinchi; lite/preview oxirga
        return sorted(ids, key=lambda i: ("lite" in i or "preview" in i or "exp" in i, -gver(i), i))
    if name == "cloudflare":
        data = _http(f"https://api.cloudflare.com/client/v4/accounts/{CLOUDFLARE_ACCOUNT_ID}/ai/models/search"
                     "?task=Text%20Generation&per_page=100", headers={"Authorization": "Bearer " + cfg["key"]})
        ids = [m["name"] for m in data.get("result", []) if m.get("name")]
    else:
        data = _http(cfg["base"] + "/models", headers={"Authorization": "Bearer " + cfg["key"]})
        ids = [m["id"] for m in data.get("data", [])]
    if cfg.get("free_only"):
        ids = [i for i in ids if i.endswith(":free")]
    ids = [i for i in ids if not any(x in i.lower() for x in cfg.get("ban", []))]
    return sorted(ids, key=_ranker(cfg))


def _model_list(name: str) -> list:
    now = time.time()
    c = _models_cache.get(name)
    if c and now - c[0] < 3600:
        return c[1]
    cfg = AI[name]
    try:
        cands = _candidates(name)
        fresh = True
    except Exception as e:
        log.warning("%s: modellar ro'yxatini olib bo'lmadi: %s", name, str(e)[:150])
        cands, fresh = [], False
    models = ([cfg["pinned"]] if cfg.get("pinned") else []) + [m for m in cands if m != cfg.get("pinned")]
    if not models:
        models = [cfg["model"]]
    _models_cache[name] = (now if fresh else now - 3300, models)  # xato bo'lsa 5 daqiqadan keyin qayta uriniladi
    return models


def _request(name: str, model: str, prompt: str, as_json: bool, temp: float) -> str:
    cfg = AI[name]
    if name == "gemini":
        gen = {"temperature": temp}
        if as_json:
            gen["responseMimeType"] = "application/json"
        data = _http(
            f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
            {"contents": [{"parts": [{"text": prompt}]}], "generationConfig": gen},
            {"x-goog-api-key": cfg["key"]},
        )
        try:
            parts = data["candidates"][0]["content"]["parts"]
        except (KeyError, IndexError):
            raise RuntimeError(f"Gemini bo'sh javob berdi: {str(data)[:200]}")
        return "".join(p.get("text", "") for p in parts if not p.get("thought"))
    body = {"model": model, "messages": [{"role": "user", "content": prompt}],
            "temperature": temp, "max_tokens": cfg.get("max_tokens", 6000)}
    headers = {"Authorization": "Bearer " + cfg["key"]}
    url = cfg["base"] + "/chat/completions"

    def post(b):
        try:
            return _http(url, b, headers)
        except HttpErr as e:
            if e.code == 413:  # "Limit 8000, Requested 8081": max_tokens'ni kamaytirib qayta urinamiz
                m = re.search(r"Limit (\d+), Requested (\d+)", e.body)
                if m:
                    over = int(m.group(2)) - int(m.group(1))
                    return _http(url, {**b, "max_tokens": max(800, b["max_tokens"] - over - 300)}, headers)
            raise

    if as_json:
        try:
            data = post({**body, "response_format": {"type": "json_object"}})
        except HttpErr as e:
            if e.code != 400:
                raise
            data = post(body)  # JSON rejimisiz qayta urinish
    else:
        data = post(body)
    return data["choices"][0]["message"]["content"] or ""


def _call_provider(name: str, prompt: str, as_json: bool, temp: float, validate=None) -> str:
    """Eng tavsiya etilgan modeldan boshlaydi; band/xato/yaroqsiz javobda keyingi modelga o'tadi."""
    banned = _banned.setdefault(name, set())
    now = time.time()
    models = [m for m in _model_list(name) if m not in banned]
    queue = [m for m in models if _cool.get((name, m), 0) <= now] or models
    queue = queue[:MAX_MODELS] or [AI[name]["model"]]
    errors, tried = [], 0
    while queue and tried < MAX_MODELS + 2:
        model = queue.pop(0)
        tried += 1
        try:
            text = _request(name, model, prompt, as_json, temp)
            text = re.sub(r"<think>.*?</think>", "", text, flags=re.S).strip()
            if validate:
                validate(text)
            _resolved[name] = model
            return text
        except HttpErr as e:
            errors.append(f"{model}: HTTP {e.code} {e.body[:90]}")
            if e.code == 401:
                raise  # kalit noto'g'ri, boshqa model yordam bermaydi
            low = e.body.lower()
            gone = e.code in (404, 410) or (e.code == 400 and "model" in low) or (e.code == 429 and "limit: 0" in low)
            if gone:
                banned.add(model)
                for cand in re.findall(r"models/([\w.\-:]+)", e.body):  # xatoda tavsiya qilingan model
                    if cand not in banned and cand not in queue and cand != model:
                        queue.insert(0, cand)
                        break
            else:
                _cool[(name, model)] = time.time() + 60  # band: 1 daqiqa chetlab o'tamiz
            log.warning("%s: %s ishlamadi (HTTP %s), keyingisiga o'tiladi", name, model, e.code)
            if e.code == 429:
                time.sleep(1.5)
        except ValueError as e:  # javob yaroqsiz (qisqa, noto'g'ri JSON)
            errors.append(f"{model}: {e}")
        except Exception as e:  # tarmoq, vaqt tugashi va h.k.
            errors.append(f"{model}: {str(e)[:90]}")
            _cool[(name, model)] = time.time() + 60
    raise RuntimeError(" | ".join(errors) or "model topilmadi")


_ai_state = {"ok": 0.0, "fail": 0.0}


def ai_down() -> bool:
    """Oxirgi 5 daqiqada hamma AI xato bergan va undan keyin muvaffaqiyat bo'lmagan bo'lsa True."""
    return _ai_state["fail"] > _ai_state["ok"] and time.time() - _ai_state["fail"] < 300


def llm(prompt: str, as_json: bool = False, temp: float = 1.0, min_words: int = 0, check=None) -> str:
    try:
        res = _llm_impl(prompt, as_json, temp, min_words, check)
    except Exception:
        _ai_state["fail"] = time.time()
        raise
    _ai_state["ok"] = time.time()
    return res


def _llm_impl(prompt: str, as_json: bool = False, temp: float = 1.0, min_words: int = 0, check=None) -> str:
    names = available_providers()
    if not names:
        raise RuntimeError("Hech bir AI kaliti sozlanmagan (GEMINI_API_KEY, GROQ_API_KEY...)")

    def validate(text: str):
        if not text:
            raise ValueError("bo'sh javob")
        if min_words and len(text.split()) < min_words:
            raise ValueError(f"javob juda qisqa ({len(text.split())} so'z, kerak ~{min_words})")
        if as_json:
            clean_json(text)  # yaroqsiz JSON qaytargan AI poygada yutmasin
        if check:
            check(text)  # mazmun talabiga javob bermasa (masalan, slaydlar kam) keyingi modelga o'tiladi

    def call(n: str) -> str:
        return _call_provider(n, prompt, as_json, temp, validate)

    errors: dict = {}
    for round_no in range(2):
        if AI_MODE == "race" and len(names) > 1:
            ex = ThreadPoolExecutor(max_workers=len(names))
            futs = {ex.submit(call, n): n for n in names}
            try:
                for f in as_completed(futs):
                    n = futs[f]
                    try:
                        res = f.result()
                        log.info("AI javob berdi: %s (%s)", n, _model(n))
                        return res
                    except Exception as e:
                        errors[n] = str(e)[:200]
            finally:
                ex.shutdown(wait=False, cancel_futures=True)
        else:
            for n in names:
                try:
                    return call(n)
                except Exception as e:
                    errors[n] = str(e)[:200]
        if round_no == 0:
            log.warning("Hamma AI xato berdi, 6 soniyadan keyin qayta uriniladi: %s", errors)
            time.sleep(6)
    raise RuntimeError("Hamma AI xato berdi: " + "; ".join(f"{k}: {v}" for k, v in errors.items()))


def test_providers() -> list:
    names = available_providers()
    if not names:
        return ["❌ Hech bir AI kaliti topilmadi. Secrets'ni tekshiring."]
    out = [f"Rejim: {AI_MODE}"]
    for n in names:
        t0 = time.time()
        try:
            r = _call_provider(n, "Faqat bitta so'z yoz: salom", False, 0.2)
            out.append(f"✅ {n} ({_model(n)}): {time.time() - t0:.1f}s, javob: {r.strip()[:30]}, "
                       f"zaxira modellar: {max(0, len(_model_list(n)) - 1)} ta")
        except Exception as e:
            out.append(f"❌ {n}: {str(e)[:300]}")
    return out


def clean_json(text: str):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    return json.loads(text)


# Noyoblik: har buyurtmaga tasodifiy yondashuv va uslub beriladi
ANGLES = [
    "tarixiy rivojlanish nuqtai nazaridan", "amaliy misollar va holatlarga tayangan holda",
    "muammo va ularning yechimlari yondashuvi bilan", "qiyosiy (taqqoslash) yondashuv bilan",
    "O'zbekiston sharoitiga moslashtirib", "zamonaviy texnologiyalar ta'siriga urg'u berib",
    "nazariy asoslar va tushunchalarga urg'u berib", "kelajak istiqbollari va tendensiyalarga urg'u berib",
    "sabab-oqibat tahlili asosida", "tuzilma va tarkibiy qismlar tahlili asosida",
    "foyda va xavflarni baholash yondashuvi bilan", "bosqichma-bosqich jarayon sifatida",
]
STYLES = ["ilmiy-rasmiy", "tushunarli ilmiy", "tahliliy", "izchil va ravon ilmiy-ommabop", "aniq va ixcham ilmiy"]


def variety() -> str:
    return (
        f"Yondashuv: {random.choice(ANGLES)}. Uslub: {random.choice(STYLES)}. "
        f"Bu ishning noyob kodi: {random.randint(10000, 99999)}. Boshqa ishlardan farq qilishi uchun "
        "o'ziga xos sarlavhalar, misollar va iboralar ishlat, shablon va takrorlanuvchi jumlalardan qoch."
    )


STYLE = (
    "Oddiy matn bilan yoz: markdown belgilari (**, #, *) ishlatma. "
    "Aniq statistika, iqtibos va manba nomlarini o'ylab topma."
)

PROMPTS = {
    "struct": (
        "«{topic}» mavzusida o'zbek tilida (lotin yozuvida) taxminan {words} so'zli ish yoz. "
        "Tuzilishi: Kirish, 2-3 ta asosiy bo'lim, Xulosa. Har bo'lim sarlavhasini '## ' bilan boshla. "
        "Xulosa bo'limi «Xulosa qilib aytganda,» iborasi bilan boshlansin. "
        + STYLE + " {var}"
    ),
    "insho": (
        "«{topic}» mavzusida o'zbek tilida (lotin yozuvida) taxminan {words} so'zli insho yoz: "
        "kirish, asosiy fikrlar, xulosa. Sarlavha kerak emas. " + STYLE + " {var}"
    ),
    "annot": (
        "O'zbek tilida (lotin yozuvida) {label} yoz. Mavzu/ish: {topic}. Taxminan {words} so'z. "
        + STYLE + " {var}"
    ),
    "test": (
        "«{topic}» bo'yicha o'zbek tilida 25 ta test savoli tuz. Har savol 'N. savol' ko'rinishida, "
        "4 ta variant (A, B, C, D) alohida qatorlarda. To'g'ri javoblar A, B, C, D bo'yicha tasodifiy "
        "taqsimlansin. Oxirida '## Javoblar kaliti' sarlavhasi ostida to'g'ri javoblarni yoz. "
        "Faqat to'g'ri javobini aniq bilgan savollarni yoz. " + STYLE + " {var}"
    ),
    "cv": (
        "Quyidagi ma'lumotlar asosida o'zbek tilida professional rezyume (CV) matni tuz. "
        "Ma'lumotda yo'q narsani o'ylab topma. Bo'lim sarlavhalarini '## ' bilan yoz "
        "(Shaxsiy ma'lumot, Ta'lim, Tajriba, Ko'nikmalar, Tillar va h.k., faqat ma'lumot bor bo'limlar). "
        "Ma'lumot: {topic}"
    ),
    "motiv": (
        "Quyidagi ma'lumotlar asosida o'zbek tilida taxminan 350 so'zli motivatsion xat yoz. "
        "Ma'lumotda yo'q faktni o'ylab topma. Sarlavha kerak emas. Ma'lumot: {topic}"
    ),
}

REFS_NOTE = (
    "[Bu bo'limni o'zingiz haqiqiy manbalar bilan to'ldiring: darsliklar, ilmiy maqolalar, rasmiy saytlar. "
    "Sun'iy intellekt manbani o'ylab topishi mumkin, shuning uchun bu yerga yozilmadi.]"
)


# ---------------------------------------------------------------- WORD YORDAMCHILARI
def _fld(run, kind, text=None):
    if kind == "instr":
        el = OxmlElement("w:instrText")
        el.set(qn("xml:space"), "preserve")
        el.text = text
    else:
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
    run._r.append(el)


def _page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _fld(p.add_run(), "begin")
    _fld(p.add_run(), "instr", " PAGE ")
    _fld(p.add_run(), "end")


def _set_font(run, size=14, bold=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    if bold is not None:
        run.bold = bold


def _page_setup(doc):
    for sec in doc.sections:
        sec.left_margin, sec.right_margin = Cm(3), Cm(1.5)
        sec.top_margin = sec.bottom_margin = Cm(2)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    _page_number(doc.sections[0])


def _add_par(doc, text, heading=False):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    if heading:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.25)
    _set_font(p.add_run(text), bold=True if heading else None)
    return p


def _plain(doc, text="", size=14, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(0)  # titul bir betga sig'sin
    if text:
        _set_font(p.add_run(text), size, bold)
    return p


def _title_page(doc, kind_title: str, topic: str, prof: dict, key: str = "referat"):
    _plain(doc, "O'ZBEKISTON RESPUBLIKASI OLIY TA'LIM, FAN VA INNOVATSIYALAR VAZIRLIGI", 13, True)
    for _ in range(5):
        _plain(doc)
    _plain(doc, title_sentence(prof, key), 18, True)
    for _ in range(3):
        _plain(doc)
    _plain(doc, "MAVZU:", 16, True)
    _plain(doc, topic, 22, True)
    for _ in range(6):
        _plain(doc)
    _plain(doc, "Tekshirdi: ____________________", 14, False, WD_ALIGN_PARAGRAPH.RIGHT)
    for _ in range(2):
        _plain(doc)
    _plain(doc, f"{time.strftime('%Y')}-yil")
    doc.add_page_break()


def parse_blocks(text: str) -> list:
    """'## ' bilan boshlangan qatorlar sarlavha. Natija: [(sarlavha|None, [abzaclar])]"""
    blocks, cur_h, cur_p = [], None, []
    for line in text.splitlines():
        line = line.replace("**", "").strip()
        if not line:
            continue
        if line.startswith("#"):
            if cur_h is not None or cur_p:
                blocks.append((cur_h, cur_p))
            cur_h, cur_p = line.lstrip("# ").strip(), []
        else:
            cur_p.append(re.sub(r"^[*\-]\s+", "• ", line))
    if cur_h is not None or cur_p:
        blocks.append((cur_h, cur_p))
    return blocks


def write_docx(blocks, path, title_page=None):
    doc = Document()
    _page_setup(doc)
    if title_page:
        doc.sections[0].different_first_page_header_footer = True  # titulda bet raqami yo'q
        _title_page(doc, *title_page)
    for h, paras in blocks:
        if h:
            _add_par(doc, h, heading=True)
        for t in paras:
            _add_par(doc, t)
    doc.save(path)


def read_docx_text(src) -> str:
    return "\n".join(p.text for p in Document(src).paragraphs if p.text.strip())


# ---------------------------------------------------------------- SLAYD (har safar boshqa dizayn, rasmli)
THEMES = [
    dict(bg="1B2A2A", title="F5F5F0", text="E3EAE8", accent="F08A4B", font="Arial"),
    dict(bg="0F172A", title="F8FAFC", text="CBD5E1", accent="38BDF8", font="Calibri"),
    dict(bg="FFFFFF", title="1E3A8A", text="334155", accent="F59E0B", font="Calibri"),
    dict(bg="FDF6EC", title="7C2D12", text="44403C", accent="EA580C", font="Arial"),
    dict(bg="ECFDF5", title="064E3B", text="1F2937", accent="10B981", font="Verdana"),
    dict(bg="1E1B4B", title="FFFFFF", text="E0E7FF", accent="A78BFA", font="Trebuchet MS"),
    dict(bg="F8FAFC", title="831843", text="374151", accent="EC4899", font="Arial"),
    dict(bg="111827", title="FDE68A", text="E5E7EB", accent="F59E0B", font="Calibri"),
    dict(bg="EFF6FF", title="0C4A6E", text="1E293B", accent="0EA5E9", font="Calibri"),
    dict(bg="022C22", title="D1FAE5", text="A7F3D0", accent="34D399", font="Verdana"),
]
TITLE_FONTS = ["Georgia", "Cambria", "Times New Roman"]
BULLETS = ["•", "▪", "◆", "➤", "✓", "●"]
WM_UA = f"TalabaBot/1.0 (https://t.me/{ADMIN_USERNAME}; talabalar uchun slayd boti)"
_img_lock = threading.Lock()


def _rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h)


def _rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = _rgb(color)
    s.line.fill.background()
    return s


def _tb(slide, x, y, w, h, lines, size, color, font, bold=False, align=PP_ALIGN.LEFT, space=0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = PPt(space)
        r = p.add_run()
        r.text = line
        r.font.size, r.font.bold, r.font.name = PPt(size), bold, font
        r.font.color.rgb = _rgb(color)
    return tb


def _bullets_box(slide, x, y, w, h, items, size, color, font, char, accent, numbered=False, start=1):
    """Osilgan (hanging) belgili ro'yxat: uzun gaplar chiroyli o'raladi."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = PPt(10)
        r = p.add_run()
        r.text = item
        r.font.size, r.font.name = PPt(size), font
        r.font.color.rgb = _rgb(color)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", "342900")
        pPr.set("indent", "-342900")
        clr = POxml("a:buClr")
        c = POxml("a:srgbClr")
        c.set("val", accent)
        clr.append(c)
        pPr.append(clr)
        if numbered:
            bu = POxml("a:buAutoNum")
            bu.set("type", "arabicPeriod")
            bu.set("startAt", str(start))
        else:
            bu = POxml("a:buChar")
            bu.set("char", char)
        pPr.append(bu)
    return tb


def _frame(prs, th, lay, tfont, title, num, total):
    """Sarlavhali slayd tayyorlaydi. Qaytaradi: (slayd, matn_x, matn_y)."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = _rgb(th["bg"])
    if lay == "A":
        _rect(s, 0, 0, 0.35, 7.5, th["accent"])
        _tb(s, 0.9, 0.4, 11.7, 1.3, [title], 32, th["title"], tfont, True)
        _rect(s, 0.9, 1.6, 2.2, 0.08, th["accent"])
        x, top = 0.9, 2.0
    elif lay == "B":
        _rect(s, 0, 0, 13.333, 1.5, th["title"])
        _tb(s, 0.7, 0.25, 12, 1.1, [title], 30, th["bg"], tfont, True)
        _rect(s, 0, 1.5, 13.333, 0.1, th["accent"])
        x, top = 0.9, 1.95
    else:
        _rect(s, 0.7, 0.45, 0.95, 0.95, th["accent"], MSO_SHAPE.OVAL)
        _tb(s, 0.7, 0.62, 0.95, 0.6, [str(num)], 24, th["bg"], tfont, True, PP_ALIGN.CENTER)
        _tb(s, 1.95, 0.4, 10.8, 1.2, [title], 30, th["title"], tfont, True)
        _rect(s, 1.95, 1.62, 3, 0.07, th["accent"])
        x, top = 1.95, 2.0
    _tb(s, 0.9, 7.0, 2.5, 0.35, [f"{num} / {total}"], 11, th["text"], th["font"])
    return s, x, top


def _title_slide(prs, th, tfont, sentence, topic):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = _rgb(th["bg"])
    size = 30 if len(sentence) <= 230 else 26
    _tb(s, 0.8, 0.95, 11.7, 2.9, [sentence], size, th["title"], th["font"], True, PP_ALIGN.CENTER)
    _rect(s, 5.9, 3.95, 1.5, 0.07, th["accent"])
    _tb(s, 0.8, 4.15, 11.7, 0.5, ["Mavzu"], 22, th["accent"], th["font"], True, PP_ALIGN.CENTER)
    _tb(s, 0.8, 4.7, 11.7, 2.2, [topic], 36 if len(topic) <= 70 else 30, th["title"], tfont, True, PP_ALIGN.CENTER)


def _content_slide(prs, th, lay, tfont, bul, num, total, title, bullets, img):
    s, x, top = _frame(prs, th, lay, tfont, title, num, total)
    chars = sum(len(b) for b in bullets)
    right = 13.333 - 0.6
    if img:
        iw = 4.5
        ix = right - iw
        tw = ix - x - 0.35
        size = 20 if chars <= 600 else 18 if chars <= 760 else 16
    else:
        tw = right - x
        size = 24 if chars <= 520 else 22 if chars <= 700 else 20
    _bullets_box(s, x, top, tw, 6.9 - top, bullets, size, th["text"], th["font"], bul, th["accent"])
    if img:
        data, w, h, credit = img
        bx, by, bw, bh = ix, top + 0.05, iw, 4.5
        sc = min(bw / w, bh / h)
        pw, ph = w * sc, h * sc
        pic = s.shapes.add_picture(io.BytesIO(data), Inches(bx + (bw - pw) / 2), Inches(by + (bh - ph) / 2),
                                   Inches(pw), Inches(ph))
        pic.line.color.rgb = _rgb(th["accent"])
        pic.line.width = PPt(1.5)
        _tb(s, bx, by + (bh + ph) / 2 + 0.04, bw, 0.3, [credit], 9, th["text"], th["font"], align=PP_ALIGN.CENTER)


# ---- Internetdan rasm (Wikimedia Commons: ochiq litsenziyali sxema va diagrammalar)
def _wm_search(query: str, limit: int = 12) -> list:
    params = {
        "action": "query", "format": "json", "generator": "search", "gsrnamespace": "6",
        "gsrsearch": f"{query} filetype:bitmap|drawing", "gsrlimit": str(limit), "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata", "iiurlwidth": "1000", "iiextmetadatafilter": "LicenseShortName",
    }
    data = _http("https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params),
                 headers={"User-Agent": WM_UA}, timeout=30)
    pages = (data.get("query") or {}).get("pages") or {}
    skip = ("logo", "icon", "flag", "coat of arms", "portrait", "signature", "stub", "symbol")
    good = ("diagram", "scheme", "schematic", "chart", "infographic", "structure", "cycle", "process",
            "graph", "table", "model", "flow")
    out = []
    for pg in pages.values():
        info = (pg.get("imageinfo") or [{}])[0]
        mime = info.get("mime", "")
        title = pg.get("title", "")
        low = title.lower()
        if mime not in ("image/png", "image/jpeg", "image/svg+xml") or any(x in low for x in skip):
            continue
        if mime != "image/svg+xml" and (info.get("width", 0) < 400 or info.get("height", 0) < 300):
            continue
        tw, th_ = info.get("thumbwidth") or info.get("width") or 1, info.get("thumbheight") or info.get("height") or 1
        if not 0.55 <= tw / th_ <= 2.4:
            continue
        lic = ((info.get("extmetadata") or {}).get("LicenseShortName") or {}).get("value", "")
        score = (10 if any(x in low for x in good) else 0) - pg.get("index", 99)
        out.append({"title": title, "url": info.get("thumburl") or info.get("url"), "license": lic, "score": score})
    return sorted(out, key=lambda c: -c["score"])


def _download(url: str, limit: int = 4_000_000) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": WM_UA})
    with urllib.request.urlopen(req, timeout=25) as r:
        data = r.read(limit + 1)
    if len(data) > limit:
        raise ValueError("rasm juda katta")
    return data


def _prep_image(data: bytes):
    """Rasmni oq fonda RGB ko'rinishiga keltiradi (shaffof diagramma qora fonda yo'qolmasin)."""
    from PIL import Image

    im = Image.open(io.BytesIO(data))
    fmt = im.format
    im.load()
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "white")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    if im.width < 300 or im.height < 200:
        raise ValueError("rasm kichik")
    out = io.BytesIO()
    if fmt == "JPEG":
        im.save(out, "JPEG", quality=88)
    else:
        im.save(out, "PNG")
    return out.getvalue(), im.width, im.height


def _license_uz(lic: str) -> str:
    """Litsenziya nomini o'zbekchaga o'giradi (CC kodlari xalqaro belgi, shunday qoladi)."""
    low = (lic or "").strip().lower()
    if not low:
        return "ochiq litsenziya"
    if "public domain" in low or low == "pd" or low.startswith("pd-"):
        return "ommaviy mulk"
    if "cc0" in low:
        return "CC0, ommaviy mulk"
    if low.startswith("cc"):
        return f"{lic.strip()} litsenziyasi"
    return lic.strip()


def fetch_image(query: str, used: set):
    """Mavzuga mos sxema/diagramma topadi. Topilmasa None (slayd rasmsiz chiqadi)."""
    query = (query or "").strip()
    if not query:
        return None
    words = query.split()
    variants = [query]
    if "diagram" not in query.lower():
        variants.append(query + " diagram")
    if len(words) > 2:
        variants.append(" ".join(words[:2]) + " scheme")
    for q in variants:
        try:
            cands = _wm_search(q)
        except Exception as e:
            log.warning("Rasm qidirishda xato (%s): %s", q, str(e)[:120])
            continue
        for cand in cands:
            with _img_lock:
                if cand["title"] in used or not cand["url"]:
                    continue
                used.add(cand["title"])
            try:
                data, w, h = _prep_image(_download(cand["url"]))
            except Exception as e:
                log.warning("Rasm yuklanmadi (%s): %s", cand["title"], str(e)[:100])
                continue
            return data, w, h, f"Rasm manbasi: Vikiombor, {_license_uz(cand['license'])}"
    return None


def _slides_list(text: str) -> list:
    raw = clean_json(text)
    data = raw.get("slides") if isinstance(raw, dict) else raw
    if not isinstance(data, list):
        raise ValueError("slaydlar ro'yxati topilmadi")
    return [d for d in data if isinstance(d, dict) and isinstance(d.get("bullets"), list)]


def _plan_items(text: str) -> list:
    raw = clean_json(text)
    items = raw.get("plan") if isinstance(raw, dict) else raw
    if not isinstance(items, list):
        raise ValueError("reja ro'yxati topilmadi")
    out = []
    for it in items:
        if isinstance(it, dict) and it.get("title"):
            out.append({"title": str(it["title"]).strip(), "image_query": str(it.get("image_query", "")).strip()})
        elif isinstance(it, str) and it.strip():
            out.append({"title": it.strip(), "image_query": ""})
    return out


def make_pptx(topic: str, slides: int, prof: dict, path: str, key: str = "slide") -> int:
    """Titul, Reja, rasmli kontent slaydlar va Xulosa. Qaytaradi: qo'shilgan rasmlar soni."""
    has_plan = slides >= 5
    k = slides - 3 if has_plan else slides - 2  # kontent slaydlar soni
    var = variety()

    # 1) Reja (sarlavhalar + rasm qidiruv so'rovlari)
    plan_prompt = (
        f"Mavzu: «{topic}». Taqdimot uchun aynan {k} ta bo'limdan iborat REJA tuz (Xulosa kerak emas, uni alohida yozaman; "
        "birinchi bo'lim kirish xarakterida bo'lsin). Har bo'lim uchun: o'zbekcha qisqa sarlavha (\"title\", 3-8 so'z, "
        "bir-biridan farqli) va shu bo'limga mos ilmiy sxema yoki diagramma topish uchun INGLIZCHA qidiruv so'rovi "
        "(\"image_query\", 2-4 so'z, masalan: halogens periodic table diagram). " + var
        + ' FAQAT JSON obyekt qaytar: {"plan": [{"title": "...", "image_query": "..."}]}'
    )

    def plan_check(text: str):
        got = len(_plan_items(text))
        if got < k:
            raise ValueError(f"reja bo'limlari kam ({got}/{k})")

    plan = _plan_items(llm(plan_prompt, True, check=plan_check))[:k]
    titles = [p["title"] for p in plan]

    # Rasmlar fonda yuklanadi, matn esa ketma-ket yoziladi
    used: set = set()
    pool = ThreadPoolExecutor(max_workers=3)
    img_futs = [pool.submit(fetch_image, p["image_query"], used) for p in plan]

    # 2) Har bo'lim matni (5 tadan guruhlab)
    outline = "; ".join(f"{n + 1}) {t}" for n, t in enumerate(titles))
    bullets_all: list = []
    for a in range(0, k, 5):
        b = min(a + 5, k)
        m = b - a
        prompt = (
            f"Mavzu: «{topic}». Taqdimot rejasi: {outline}. Endi faqat {a + 1}-dan {b}-gacha bo'limlar uchun slayd matnini yoz "
            f"(aynan {m} ta slayd, rejadagi tartibda). Har slaydda 4 ta (ba'zan 5 ta) TO'LIQ gap bo'lsin, har gap 14-20 so'z: "
            "ta'rif, sabab-oqibat, misol va tushuntirishlar bilan mazmunli yozilsin, slaydni to'ldirsin. "
            "Aniq statistika, sana va manba nomlarini o'ylab topma, ishonching komil bo'lmasa umumiyroq yoz. "
            + var + ' FAQAT JSON obyekt qaytar: {"slides": [{"title": "...", "bullets": ["...", "..."]}]}'
        )

        def chk(text: str, m=m):
            items = _slides_list(text)
            if len(items) < m:
                raise ValueError(f"slaydlar kam ({len(items)}/{m})")
            part = items[:m]
            if min(len(it["bullets"]) for it in part) < 3:
                raise ValueError("slaydda bandlar kam")
            words = [len(str(x).split()) for it in part for x in it["bullets"]]
            if sum(words) / len(words) < 9:
                raise ValueError("gaplar juda qisqa")

        res = _slides_list(llm(prompt, True, check=chk))[:m]
        bullets_all += [[str(x).strip() for x in it["bullets"] if str(x).strip()][:5] for it in res]

    # 3) Xulosa ("Xulosa qilib aytganda, ...")
    concl_prompt = (
        f"Mavzu: «{topic}». Taqdimot bo'limlari: {'; '.join(titles)}. Taqdimot uchun XULOSA yoz: 5 ta to'liq gap, har gap "
        "12-20 so'z. Birinchi gap aynan «Xulosa qilib aytganda,» so'zlari bilan boshlansin, qolgan gaplar asosiy "
        "g'oyalarni umumlashtirsin. " + var + ' FAQAT JSON obyekt qaytar: {"conclusion": ["...", "..."]}'
    )

    def concl_check(text: str):
        d = clean_json(text)
        c = d.get("conclusion") if isinstance(d, dict) else None
        if not isinstance(c, list) or len(c) < 3:
            raise ValueError("xulosa qisqa")

    conclusion = [str(x).strip() for x in clean_json(llm(concl_prompt, True, check=concl_check))["conclusion"]][:6]
    if not conclusion[0].lower().startswith("xulosa qilib aytganda"):
        conclusion[0] = "Xulosa qilib aytganda, " + conclusion[0][:1].lower() + conclusion[0][1:]

    images = []
    for f in img_futs:
        try:
            images.append(f.result(timeout=90))
        except Exception:
            images.append(None)
    pool.shutdown(wait=False)

    # 4) Slaydlarni yig'ish
    th = random.choice(THEMES)
    lay = random.choice("ABC")
    bul = random.choice(BULLETS)
    tfont = random.choice(TITLE_FONTS)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    _title_slide(prs, th, tfont, title_sentence(prof, key), topic)
    num = 1
    if has_plan:
        num += 1
        s, x, top = _frame(prs, th, lay, tfont, "Reja", num, slides)
        right = 13.333 - 0.6
        if k <= 9:
            _bullets_box(s, x, top, right - x, 6.9 - top, titles, 24, th["text"], th["font"], bul, th["accent"], True)
        else:
            half = (k + 1) // 2
            colw = (right - x) / 2 - 0.2
            sz = 22 if k <= 12 else 20 if k <= 16 else 16
            _bullets_box(s, x, top, colw, 6.9 - top, titles[:half], sz, th["text"], th["font"], bul, th["accent"], True, 1)
            _bullets_box(s, x + colw + 0.4, top, colw, 6.9 - top, titles[half:], sz, th["text"], th["font"], bul,
                         th["accent"], True, half + 1)
    for i in range(k):
        num += 1
        _content_slide(prs, th, lay, tfont, bul, num, slides, titles[i], bullets_all[i], images[i])
    num += 1
    s, x, top = _frame(prs, th, lay, tfont, "Xulosa", num, slides)
    chars = sum(len(c) for c in conclusion)
    _bullets_box(s, x, top, 13.333 - 0.6 - x, 6.9 - top, conclusion, 24 if chars <= 520 else 22 if chars <= 700 else 20,
                 th["text"], th["font"], bul, th["accent"])
    prs.save(path)
    return sum(1 for im in images if im)


# ---------------------------------------------------------------- HUJJATLAR
def make_doc(key: str, d: dict, path: str) -> bool:
    """Hujjat yaratadi. Qaytaradi: manbalar eslatmasi qo'shildimi."""
    s = SERVICES[key]
    topic = d["topic"]
    label, pages = "", d.get("count") or 1
    if s.get("tiers"):
        label, _, pages = s["tiers"][d["tier"]]
    words = int(pages * WORDS_PER_PAGE)
    refs = bool(s.get("sectioned"))
    var = variety()
    mw = int(words * 0.5) if (s.get("sectioned") or key in ("insho", "annot")) else 0

    if s.get("sectioned") and words > 1500:
        n = max(4, min(12, round(pages / 2.5) + random.choice([-1, 0, 1])))
        plan_prompt = (
            f"«{topic}» mavzusida o'zbek tilida {n} ta bo'limdan iborat reja tuz. Birinchisi Kirish, "
            f"oxirgisi Xulosa. Bo'lim nomlari o'ziga xos bo'lsin. {var} "
            'FAQAT JSON obyekt qaytar: {"sections": ["...", "..."]}'
        )
        def plan_check(text: str):
            got = clean_json(text).get("sections")
            if not isinstance(got, list) or len(got) < max(3, n - 2):
                raise ValueError(f"reja bo'limlari kam ({len(got) if isinstance(got, list) else 0}/{n})")

        raw = clean_json(llm(plan_prompt, True, check=plan_check))["sections"]
        sections = [x if isinstance(x, str) else x.get("heading", "") for x in raw]
        per = max(150, words // len(sections))
        blocks = []
        for h in sections:
            sec_prompt = (
                f"Mavzu: «{topic}». Reja: {'; '.join(sections)}. Endi faqat «{h}» bo'limini yoz: "
                f"taxminan {per} so'z, o'zbek tilida (lotin yozuvida), ketma-ket paragraflar bilan, "
                f"ro'yxat va markdown belgilarisiz. {var} "
                "Aniq statistika, iqtibos va manba nomlarini o'ylab topma."
            )
            if h.lower().startswith("xulosa"):
                sec_prompt += " Matn «Xulosa qilib aytganda,» iborasi bilan boshlansin."
            text = llm(sec_prompt, min_words=int(per * 0.5)).replace("**", "").replace("#", "")
            blocks.append((h, [x.strip() for x in text.splitlines() if x.strip()]))
    else:
        tpl = PROMPTS["struct"] if (s.get("sectioned") or key not in PROMPTS) else PROMPTS[key]
        blocks = parse_blocks(llm(tpl.format(topic=topic, words=words, label=label, var=var), min_words=mw))

    if refs:
        blocks.append(("Foydalanilgan adabiyotlar", [REFS_NOTE]))
    prof = full_prof(d)
    title_page = (s["title"].split(" ", 1)[1], topic, prof, key) if (s.get("titul") and prof) else None
    write_docx(blocks, path, title_page)
    return refs


def chunk_text(text: str, size=3500) -> list:
    chunks, cur = [], ""
    for para in text.splitlines():
        if len(cur) + len(para) > size and cur:
            chunks.append(cur)
            cur = ""
        cur += para + "\n"
    if cur.strip():
        chunks.append(cur)
    return chunks


def make_rewrite_or_translate(key: str, d: dict, path: str):
    out = []
    for ch in chunk_text(d["content"]):
        if key == "rewrite":
            p = (
                "Quyidagi matnni ma'nosini va faktlarini saqlagan holda, o'z so'zlaringiz bilan to'liq "
                "qayta yoz (parafraz): jumla tuzilishi, so'z tanlash va gaplar tartibini o'zgartir. "
                "Tilni o'zgartirma, qisqartirma. Faqat natijani qaytar, izoh yozma.\n\n" + ch
            )
            out.append(llm(p, temp=0.9, min_words=int(len(ch.split()) * 0.5)).replace("**", "").strip())
        else:
            p = (
                f"Quyidagi matnni {LANGS[d['lang']]}ga tarjima qil. Ma'noni va abzaclarni saqla. "
                "Faqat tarjimani qaytar, izoh yozma.\n\n" + ch
            )
            out.append(llm(p, temp=0.3, min_words=int(len(ch.split()) * 0.3)).replace("**", "").strip())
    write_docx([(None, [x for x in "\n".join(out).splitlines() if x.strip()])], path)


def make_format(src_path: str, path: str):
    doc = Document(src_path)
    _page_setup(doc)
    for p in doc.paragraphs:
        is_head = (p.style.name or "").lower().startswith(("heading", "title"))
        p.paragraph_format.line_spacing = 1.5
        if is_head:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif p.text.strip():
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Cm(1.25)
        for r in p.runs:
            _set_font(r, 14, True if is_head else None)
    doc.save(path)


def produce(key: str, d: dict, order_id: int) -> tuple[str, str, str]:
    """Bloklovchi funksiya (to_thread). Qaytaradi: (yo'l, fayl nomi, izoh)."""
    s = SERVICES[key]
    kind = s["kind"]
    ext = "pptx" if kind == "pptx" else "docx"
    fd, path = tempfile.mkstemp(suffix="." + ext)
    os.close(fd)
    note = "✅ Ishingiz tayyor!"
    if kind == "pptx":
        n_img = make_pptx(d["topic"], d["count"], full_prof(d), path, key)
        note += " Matnni ko'rib chiqib, kerak bo'lsa tahrirlang."
        note += (f" {n_img} ta rasm qo'shildi (manbasi slayd tagida ko'rsatilgan)." if n_img
                 else " Rasm topilmadi, slaydlar rasmsiz tayyorlandi.")
    elif kind == "doc":
        if make_doc(key, d, path):
            note += (" Matnni albatta o'qib chiqing. «Foydalanilgan adabiyotlar» bo'limini haqiqiy "
                     "manbalar bilan o'zingiz to'ldiring.")
        else:
            note += " Matnni ko'rib chiqing."
    elif kind in ("rewrite", "translate"):
        make_rewrite_or_translate(key, d, path)
    elif kind == "format":
        make_format(d["src_path"], path)
        note += " Shrift, interval, chekka va bet raqamlari sozlandi."
    return path, f"{key}_{order_id}.{ext}", note


async def send_materials_to_admin(order_id: int, d: dict):
    """Qo'lda bajariladigan buyurtma: talaba ma'lumoti va materiallarni admin botga uzatish."""
    prof = full_prof(d)
    head = f"🛠 Buyurtma #{order_id}\n"
    if prof:
        head += "\nTITUL UCHUN MA'LUMOT:\n" + profile_text(prof) + "\n"
    texts = [m["v"] for m in d.get("materials", []) if m["t"] == "text"]
    await to_admins(
        "send_message", head + "\nMateriallar:\n" + ("\n\n".join(texts)[:3000] or "(faqat fayllar)")
    )
    for m in d.get("materials", []):
        if m["t"] == "text":
            continue
        buf = await client_bot.download(m["id"])
        f = BufferedInputFile(buf.read(), filename=m.get("name", "fayl.jpg"))
        if m["t"] == "photo":
            await to_admins("send_photo", f)
        else:
            await to_admins("send_document", f)
    await to_admins(
        "send_message",
        f"Tayyor bo'lgach faylni shu botga yuboring, izohiga #{order_id} deb yozing. "
        "Fayl mijozga avtomatik ketadi.",
    )


async def run_order(order_id: int):
    with db() as c:
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
        c.execute("UPDATE orders SET status='working' WHERE id=?", (order_id,))
    d = json.loads(o["details"])
    key = o["service"]
    s = SERVICES[key]
    try:
        if s["kind"] == "manual":
            await send_materials_to_admin(order_id, d)
            await client_bot.send_message(
                o["user_id"],
                "Materiallaringiz qabul qilindi. Ishni mutaxassis bajarmoqda, tayyor bo'lgach shu yerga yuboriladi.",
            )
            return
        if s["kind"] == "format":
            buf = await client_bot.download(d["file_id"])
            fd, src = tempfile.mkstemp(suffix=".docx")
            os.close(fd)
            Path(src).write_bytes(buf.read())
            d["src_path"] = src
        path, fname, note = await asyncio.to_thread(produce, key, d, order_id)
        await client_bot.send_document(o["user_id"], FSInputFile(path, filename=fname), caption=note)
        os.remove(path)
        if d.get("src_path"):
            os.remove(d["src_path"])
        with db() as c:
            c.execute("UPDATE orders SET status='done' WHERE id=?", (order_id,))
        await to_admins("send_message", f"✅ Buyurtma #{order_id} yuborildi.")
    except Exception as e:
        log.exception("Buyurtma #%s xato", order_id)
        with db() as c:
            c.execute("UPDATE orders SET status='failed', error=?, notified=0 WHERE id=?", (str(e)[:500], order_id))
        await notify_failure(order_id)


_sent_parts: set = set()  # (buyurtma, "c"/"a"): xabar allaqachon yetkazilgan


async def _try_send(order_id: int, part: str, send) -> bool:
    if (order_id, part) in _sent_parts:
        return True
    try:
        await send()
    except TelegramForbiddenError:
        pass  # mijoz botni bloklagan yoki admin botga /start bosmagan: qayta urinib foyda yo'q
    except Exception as e:
        log.warning("Xabar yetkazilmadi (buyurtma #%s, internet uzilgan bo'lishi mumkin): %s", order_id, str(e)[:80])
        return False
    _sent_parts.add((order_id, part))
    return True


async def notify_failure(order_id: int) -> bool:
    """Xato haqida mijoz va adminga xabar beradi. Internet uzilgan bo'lsa, keyinroq qayta uriniladi."""
    with db() as c:
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    ok_c = await _try_send(order_id, "c", lambda: client_bot.send_message(
        o["user_id"], f"{TECH_FAIL}\n\nMurojaat uchun: {ADMIN_LINK}", parse_mode="HTML", link_preview_options=NOPREV))
    ok_a = await _try_send(order_id, "a", lambda: to_admins(
        "send_message", f"❌ Buyurtma #{order_id} xato berdi: {o['error'] or '—'}\nMijoz: {o['user_id']}\n"
                  f"Qayta boshlash: /qayta {order_id}"))
    if ok_c and ok_a:
        with db() as c:
            c.execute("UPDATE orders SET notified=1 WHERE id=?", (order_id,))
    return ok_c and ok_a


async def retry_notifications():
    """Har daqiqada xabar berilmagan xatolarni qayta yuboradi (internet qaytgach yetib boradi)."""
    while True:
        await asyncio.sleep(60)
        try:
            with db() as c:
                ids = [r["id"] for r in c.execute("SELECT id FROM orders WHERE status='failed' AND notified=0")]
            for oid in ids:
                await notify_failure(oid)
        except Exception:
            log.exception("Xabarlarni qayta yuborishda xato")


# ---------------------------------------------------------------- TO'LOVNI TASDIQLASH (yagona nuqta)
async def confirm_payment(order_id: int) -> bool:
    """To'lov tasdiqlandi. Hozir admin tugmasi, keyin Payme/Click webhook chaqiradi."""
    with db() as c:
        cur = c.execute(
            "UPDATE orders SET status='paid' WHERE id=? AND status IN ('waiting_confirm','awaiting_payment')",
            (order_id,),
        )
        if cur.rowcount == 0:
            return False
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    await client_bot.send_message(
        o["user_id"], f"✅ To'lov tasdiqlandi! Buyurtma #{order_id} ustida ish boshlandi. Biroz kuting..."
    )
    asyncio.create_task(run_order(order_id))
    return True


# ---------------------------------------------------------------- MIJOZ BOTI
client_router = Router()


class Flow(StatesGroup):
    tier = State()
    lang = State()
    content = State()
    materials = State()
    prof_choice = State()
    prof = State()
    fan = State()
    topic = State()
    count = State()


def main_menu() -> InlineKeyboardMarkup:
    btns = [InlineKeyboardButton(text=s["title"], callback_data=f"svc:{k}") for k, s in SERVICES.items()]
    return InlineKeyboardMarkup(inline_keyboard=[btns[i:i + 2] for i in range(0, len(btns), 2)])


async def advance(target: Message, user: User, state: FSMContext):
    """Keyingi kerakli ma'lumotni so'raydi yoki buyurtmani yakunlaydi."""
    d = await state.get_data()
    key = d["svc"]
    s = SERVICES[key]
    kind = s["kind"]

    if s.get("tiers") and "tier" not in d:
        await state.set_state(Flow.tier)
        kb = [[InlineKeyboardButton(text=f"{t[0]} — {fmt(t[1])} so'm", callback_data=f"tier:{i}")]
              for i, t in enumerate(s["tiers"])]
        return await target.answer("Turini tanlang:", reply_markup=InlineKeyboardMarkup(inline_keyboard=kb))

    # Talaba ma'lumotlari: ishni boshlashdan oldin
    if s.get("titul") and "prof" not in d:
        saved = get_profile(user.id)
        if saved and not d.get("prof_new"):
            await state.set_state(Flow.prof_choice)
            kb = [[InlineKeyboardButton(text="✅ Shu ma'lumotlar to'g'ri", callback_data="prof:use")],
                  [InlineKeyboardButton(text="✏️ O'zgartirish", callback_data="prof:new")],
                  [InlineKeyboardButton(text="🗑 Ma'lumotlarimni o'chirish", callback_data="prof:del")]]
            return await target.answer("Saqlangan ma'lumotlaringiz:\n\n" + profile_text(saved),
                                       reply_markup=InlineKeyboardMarkup(inline_keyboard=kb))
        await state.set_state(Flow.prof)
        return await target.answer(profile_ask())
    if s.get("titul") and "fan" not in d:
        await state.set_state(Flow.fan)
        return await target.answer(FAN_ASK)

    if kind == "translate" and "lang" not in d:
        await state.set_state(Flow.lang)
        kb = [[InlineKeyboardButton(text=v.split(" (")[0].capitalize(), callback_data=f"lang:{k}")]
              for k, v in LANGS.items()]
        return await target.answer("Qaysi tilga tarjima qilamiz?", reply_markup=InlineKeyboardMarkup(inline_keyboard=kb))
    if kind in ("rewrite", "translate", "format") and "content" not in d and "file_id" not in d:
        await state.set_state(Flow.content)
        if kind == "format":
            ask = "Rasmiylashtirish kerak bo'lgan Word (.docx) faylni yuboring."
        else:
            ask = (f"Matnni yuboring (xabar sifatida yoki .docx/.txt fayl). Narx: "
                   f"{fmt(s['price'])} so'm / bet, 1 bet ≈ {CHARS_PER_PAGE} belgi. Eng ko'pi {s['max']} bet.")
        return await target.answer(ask)
    if kind == "manual" and not d.get("ready"):
        await state.set_state(Flow.materials)
        return await target.answer(
            "Topshiriq shartini yuboring: matn, rasm yoki fayl (bir nechta xabar bo'lishi mumkin). "
            "Qo'shimcha talablarni ham yozing (variant, hajm va h.k.). Tugatgach «✅ Tayyor» ni bosing."
        )
    if kind in ("pptx", "doc") and "topic" not in d:
        await state.set_state(Flow.topic)
        return await target.answer(s["ask"])
    if kind in ("pptx", "doc") and s.get("unit") and "count" not in d:
        await state.set_state(Flow.count)
        return await target.answer(f"Nechta {s['unit']} kerak? ({s['min']}–{s['max']} oralig'ida raqam yozing)")
    await finish_order(target, user, state)


async def finish_order(target: Message, user: User, state: FSMContext):
    d = await state.get_data()
    key = d["svc"]
    await state.clear()
    if SERVICES[key]["kind"] in AI_KINDS and ai_down():
        return await target.answer(TECH_DOWN)  # to'lovdan oldin: mijoz bekorga to'lamasin
    base, discounted = calc_price(key, d, user.id)
    amount = unique_amount(base)
    details = {k: v for k, v in d.items() if k not in ("svc", "pstep", "pdata", "prof_new")}
    with db() as c:
        cur = c.execute(
            "INSERT INTO orders (user_id, username, service, details, amount, status) "
            "VALUES (?,?,?,?,?, 'awaiting_payment')",
            (user.id, user.username, key, json.dumps(details, ensure_ascii=False), amount),
        )
        order_id = cur.lastrowid
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    disc = f"\n🎁 Birinchi buyurtmaga {FIRST_DISCOUNT}% chegirma qo'llandi." if discounted else ""
    await target.answer(
        f"🧾 Buyurtma #{order_id}\n{summary(o, details)}{disc}\n\n"
        f"💳 To'lov summasi: <b>{fmt(amount)} so'm</b>\n"
        f"Karta: <code>{CARD_NUMBER}</code>\nEgasi: {CARD_OWNER}\n\n"
        "⚠️ Aynan shu summani o'tkazing (tiyinigacha), shunda to'lovingiz tez topiladi.\n"
        "To'lagach, <b>chek skrinshotini rasm (foto) sifatida shu yerga yuboring</b>.",
        parse_mode="HTML",
    )


@client_router.message(CommandStart())
async def c_start(m: Message, state: FSMContext):
    add_user(m.from_user)
    await state.clear()
    await m.answer("Assalomu alaykum! Sizga qaysi xizmat kerak?", reply_markup=main_menu())


@client_router.message(Command("ochir"))
async def c_delete_me(m: Message, state: FSMContext):
    await state.clear()
    done = delete_profile(m.from_user.id)
    await m.answer("🗑 Saqlangan ma'lumotlaringiz o'chirildi. Keyingi buyurtmada ularni qaytadan yozasiz."
                   if done else "Sizda saqlangan ma'lumot yo'q.")


@client_router.message(Command("narx"))
async def c_price(m: Message):
    await m.answer(price_list(), parse_mode="HTML", link_preview_options=NOPREV)


@client_router.callback_query(F.data.startswith("svc:"))
async def c_service(cb: CallbackQuery, state: FSMContext):
    key = cb.data.split(":")[1]
    if key not in SERVICES:
        return await cb.answer()
    add_user(cb.from_user)
    await state.clear()
    svc = SERVICES[key]
    if svc.get("contact_admin"):
        await cb.answer()
        return await cb.message.answer(
            f"{ADMIN_LINK}ga murojaat qiling, {svc.get('contact_name', 'bu')} ishingizni adminimiz tayyorlab beradi.",
            parse_mode="HTML", link_preview_options=NOPREV,
        )
    if svc["kind"] in AI_KINDS and ai_down():
        await cb.answer()
        return await cb.message.answer(TECH_DOWN)
    await state.update_data(svc=key)
    await cb.answer()
    await advance(cb.message, cb.from_user, state)


@client_router.callback_query(Flow.tier, F.data.startswith("tier:"))
async def c_tier(cb: CallbackQuery, state: FSMContext):
    await state.update_data(tier=int(cb.data.split(":")[1]))
    await cb.answer()
    await advance(cb.message, cb.from_user, state)


@client_router.callback_query(Flow.lang, F.data.startswith("lang:"))
async def c_lang(cb: CallbackQuery, state: FSMContext):
    await state.update_data(lang=cb.data.split(":")[1])
    await cb.answer()
    await advance(cb.message, cb.from_user, state)


@client_router.callback_query(Flow.prof_choice, F.data.in_({"prof:use", "prof:new", "prof:del"}))
async def c_prof_choice(cb: CallbackQuery, state: FSMContext):
    if cb.data == "prof:use":
        await state.update_data(prof=get_profile(cb.from_user.id))
    elif cb.data == "prof:del":
        delete_profile(cb.from_user.id)
        await cb.message.answer("🗑 Saqlangan ma'lumotlaringiz o'chirildi. Buyurtma uchun yangi ma'lumotlarni yozing.")
    else:
        await state.update_data(prof_new=True)
    await cb.answer()
    await advance(cb.message, cb.from_user, state)


@client_router.message(Flow.prof, F.text)
async def c_prof(m: Message, state: FSMContext):
    prof = parse_profile(m.text)
    if not prof:
        return await m.answer(
            "Ma'lumot 5 qismdan iborat bo'lishi kerak: institut, fakultet, yo'nalish, guruh, ism familiya. "
            "Hammasini bitta xabarda, vergul bilan ajratib yozing. Masalan:\n\n" + profile_example()
        )
    save_profile(m.from_user.id, prof)
    await state.update_data(prof=prof)
    await advance(m, m.from_user, state)


@client_router.message(Flow.fan, F.text)
async def c_fan(m: Message, state: FSMContext):
    val = m.text.strip()
    if len(val) < 2 or len(val) > 150:
        return await m.answer("Fan nomini 2 dan 150 belgigacha yozing.")
    await state.update_data(fan=val)
    await advance(m, m.from_user, state)


@client_router.message(Flow.topic, F.text)
async def c_topic(m: Message, state: FSMContext):
    s = SERVICES[(await state.get_data())["svc"]]
    maxlen = s.get("maxlen", 300)
    t = m.text.strip()
    if len(t) < 3 or len(t) > maxlen:
        return await m.answer(f"Matn 3 dan {maxlen} belgigacha bo'lsin. Qayta yozing.")
    await state.update_data(topic=t)
    await advance(m, m.from_user, state)


@client_router.message(Flow.count, F.text)
async def c_count(m: Message, state: FSMContext):
    s = SERVICES[(await state.get_data())["svc"]]
    if not m.text.strip().isdigit() or not (s["min"] <= int(m.text) <= s["max"]):
        return await m.answer(f"{s['min']} dan {s['max']} gacha raqam yozing.")
    await state.update_data(count=int(m.text))
    await advance(m, m.from_user, state)


@client_router.message(Flow.content, F.text | F.document)
async def c_content(m: Message, state: FSMContext):
    d = await state.get_data()
    s = SERVICES[d["svc"]]
    if s["kind"] == "format":
        if not m.document or not (m.document.file_name or "").lower().endswith(".docx"):
            return await m.answer("Iltimos, .docx formatidagi Word fayl yuboring.")
        if m.document.file_size and m.document.file_size > 15_000_000:
            return await m.answer("Fayl juda katta (15 MB dan oshmasin).")
        await state.update_data(file_id=m.document.file_id)
        return await advance(m, m.from_user, state)
    text = m.text or ""
    if m.document:
        name = (m.document.file_name or "").lower()
        if not name.endswith((".docx", ".txt")) or (m.document.file_size or 0) > 5_000_000:
            return await m.answer("Faqat .docx yoki .txt fayl (5 MB gacha) yuboring.")
        buf = await client_bot.download(m.document.file_id)
        try:
            text = read_docx_text(buf) if name.endswith(".docx") else buf.read().decode("utf-8", "ignore")
        except Exception:
            return await m.answer("Faylni o'qib bo'lmadi. Matnni xabar sifatida yuboring.")
    text = text.strip()
    pages = max(1, math.ceil(len(text) / CHARS_PER_PAGE))
    if len(text) < 50:
        return await m.answer("Matn juda qisqa. Kamida bir necha gap yuboring.")
    if pages > s["max"]:
        return await m.answer(f"Matn juda uzun ({pages} bet). Eng ko'pi {s['max']} bet. Qismlarga bo'lib yuboring.")
    await state.update_data(content=text, count=pages)
    await m.answer(f"Matn qabul qilindi: taxminan {pages} bet.")
    await advance(m, m.from_user, state)


@client_router.message(Flow.materials, F.text | F.photo | F.document)
async def c_material(m: Message, state: FSMContext):
    d = await state.get_data()
    mats = d.get("materials", [])
    if len(mats) >= 10:
        return await m.answer("Ko'pi bilan 10 ta xabar. «✅ Tayyor» ni bosing.")
    if m.photo:
        mats.append({"t": "photo", "id": m.photo[-1].file_id})
    elif m.document:
        if (m.document.file_size or 0) > 15_000_000:
            return await m.answer("Fayl juda katta (15 MB gacha).")
        mats.append({"t": "doc", "id": m.document.file_id, "name": m.document.file_name or "fayl"})
    else:
        mats.append({"t": "text", "v": m.text[:3000]})
    await state.update_data(materials=mats)
    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="✅ Tayyor", callback_data="mat:done")]])
    await m.answer(f"Qabul qilindi ({len(mats)}). Yana yuborishingiz yoki «Tayyor» ni bosishingiz mumkin.", reply_markup=kb)


@client_router.callback_query(Flow.materials, F.data == "mat:done")
async def c_mat_done(cb: CallbackQuery, state: FSMContext):
    d = await state.get_data()
    if not d.get("materials"):
        return await cb.answer("Avval topshiriqni yuboring.", show_alert=True)
    await state.update_data(ready=True)
    await cb.answer()
    await advance(cb.message, cb.from_user, state)


# Eslatma: holatli (FSM) handlerlar yuqorida, shuning uchun foto skrinshot handleri pastda.
@client_router.message(F.photo)
async def c_screenshot(m: Message):
    with db() as c:
        o = c.execute(
            "SELECT * FROM orders WHERE user_id=? AND status='awaiting_payment' ORDER BY id DESC LIMIT 1",
            (m.from_user.id,),
        ).fetchone()
        if not o:
            return await m.answer("To'lov kutilayotgan buyurtma yo'q. /start bosing.")
        c.execute("UPDATE orders SET status='waiting_confirm' WHERE id=?", (o["id"],))

    d = json.loads(o["details"])
    try:
        buf = await client_bot.download(m.photo[-1].file_id)  # file_id botlararo ishlamaydi
        kb = InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(text="✅ Tasdiqlash", callback_data=f"ok:{o['id']}"),
            InlineKeyboardButton(text="❌ Rad etish", callback_data=f"no:{o['id']}"),
        ]])
        caption = (
            f"🆕 Buyurtma #{o['id']}\nMijoz: @{m.from_user.username or '—'} ({o['user_id']})\n"
            f"{summary(o, d)}\nKutilgan summa: {fmt(o['amount'])} so'm\n\n"
            "Avval karta ilovangizda pul tushganini tekshiring!"
        )
        sent = await to_admins(
            "send_photo", BufferedInputFile(buf.read(), filename=f"chek_{o['id']}.jpg"),
            caption=caption[:1000], reply_markup=kb,
        )
        CHECK_MSGS[o["id"]] = [(x.chat.id, x.message_id) for x in sent]
    except Exception as e:  # aloqa uzilgan: buyurtma "kutilmoqda"da qotib qolmasin
        log.warning("Chek adminga yuborilmadi (buyurtma #%s): %s", o["id"], str(e)[:100])
        with db() as c:
            c.execute("UPDATE orders SET status='awaiting_payment' WHERE id=?", (o["id"],))
        return await m.answer("Aloqada nosozlik bo'ldi, chekingiz adminga yetib bormadi. "
                              "Iltimos, 1-2 daqiqadan keyin chekni qayta yuboring.")
    await m.answer(f"Chek qabul qilindi. {ADMIN_LINK} tekshirmoqda, biroz kuting ⏳",
                   parse_mode="HTML", link_preview_options=NOPREV)


@client_router.message()
async def c_other(m: Message):
    await m.answer("Boshlash uchun /start bosing. Narxlar: /narx")


# ---------------------------------------------------------------- ADMIN BOTI
admin_router = Router()
admin_router.message.filter(F.from_user.id.in_(ADMIN_IDS))
admin_router.callback_query.filter(F.from_user.id.in_(ADMIN_IDS))


@admin_router.message(CommandStart())
async def a_start(m: Message):
    await m.answer(
        "Admin bot ishlayapti. Cheklar shu yerga keladi.\n"
        "/orders — oxirgi buyurtmalar\n"
        "/elon — hamma foydalanuvchiga e'lon (yoki shunchaki xabar yozing)\n"
        "/yubor ID matn — bitta kishiga xabar\n"
        "/profil_ochir [ID] — saqlangan talaba ma'lumotini o'chirish (ID yozilmasa, o'zingizniki)\n"
        "/ai — AI provayderlarni tekshirish\n"
        "/qayta N — xato bergan buyurtmani qayta boshlash\n"
        "/bekor — amalni bekor qilish\n"
        "Qo'lda bajarilgan ishni yuborish: faylni yuboring, izohiga #buyurtma_raqami yozing."
    )


@admin_router.message(Command("bekor"))
async def a_cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.")


@admin_router.message(Command("elon"))
async def a_elon(m: Message, state: FSMContext):
    await m.answer(
        "📢 E'lon yuborish: shunchaki e'lon matnini (yoki rasm + izoh) shu yerga yozing, "
        f"men tasdiq so'rayman. Hozir {len(active_users())} ta foydalanuvchi bor."
    )


@admin_router.message(F.photo | (F.text & ~F.text.startswith("/")))
async def a_elon_text(m: Message, state: FSMContext):
    text = (m.caption if m.photo else m.text) or ""
    if len(text) > (1000 if m.photo else 4000):
        return await m.answer("Matn juda uzun. Qisqartirib qayta yuboring.")
    await state.update_data(text=text, photo=m.photo[-1].file_id if m.photo else None)
    await m.answer("👇 E'lon shunday ko'rinadi:")
    await m.copy_to(m.chat.id)
    kb = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Hammaga yuborish", callback_data="elon:send"),
        InlineKeyboardButton(text="❌ Bekor", callback_data="elon:cancel"),
    ]])
    await m.answer(f"Bu e'lon {len(active_users())} ta foydalanuvchiga yuboriladi. Tasdiqlaysizmi?", reply_markup=kb)


@admin_router.callback_query(F.data == "elon:cancel")
async def a_elon_cancel(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    await cb.answer("Bekor qilindi")
    await cb.message.edit_reply_markup(reply_markup=None)


@admin_router.callback_query(F.data == "elon:send")
async def a_elon_send(cb: CallbackQuery, state: FSMContext):
    d = await state.get_data()
    await state.clear()
    await cb.answer("Yuborilmoqda...")
    await cb.message.edit_reply_markup(reply_markup=None)
    asyncio.create_task(broadcast(d.get("text", ""), d.get("photo")))


async def _send_one(uid: int, text: str, photo: bytes | None):
    for _ in range(2):
        try:
            if photo:
                await client_bot.send_photo(uid, BufferedInputFile(photo, "elon.jpg"), caption=text or None)
            else:
                await client_bot.send_message(uid, text)
            return True
        except TelegramRetryAfter as e:
            await asyncio.sleep(e.retry_after + 1)
        except TelegramForbiddenError:  # foydalanuvchi botni bloklagan
            mark_blocked(uid)
            return False
        except Exception as e:
            log.warning("E'lon %s ga ketmadi: %s", uid, e)
            return False
    return False


async def broadcast(text: str, photo_id: str | None):
    users = active_users()
    photo = None
    if photo_id:
        photo = (await admin_bot.download(photo_id)).read()
    sent = 0
    for uid in users:
        if await _send_one(uid, text, photo):
            sent += 1
        await asyncio.sleep(0.06)  # Telegram limiti: sekundiga ~30 ta xabar
    await to_admins(
        "send_message", f"📢 E'lon tugadi.\n✅ Yetib bordi: {sent}\n❌ Yetmadi (botni bloklagan va h.k.): {len(users) - sent}"
    )


@admin_router.message(Command("yubor"))
async def a_direct(m: Message, command: CommandObject):
    parts = (command.args or "").split(maxsplit=1)
    if len(parts) < 2 or not parts[0].isdigit():
        return await m.answer("Format: /yubor MIJOZ_ID xabar matni\n(Mijoz ID'si chek kelgan xabarda yozilgan.)")
    try:
        await client_bot.send_message(int(parts[0]), parts[1])
        await m.answer("✅ Yuborildi.")
    except Exception as e:
        await m.answer(f"❌ Yuborilmadi: {e}")


@admin_router.message(Command("profil_ochir"))
async def a_del_profile(m: Message, command: CommandObject):
    arg = (command.args or "").strip()
    uid = int(arg) if arg.isdigit() else m.from_user.id  # ID yozilmasa, o'zingizniki
    await m.answer("🗑 Saqlangan ma'lumot o'chirildi." if delete_profile(uid)
                   else "Bu foydalanuvchida saqlangan ma'lumot yo'q.")


@admin_router.message(Command("ai"))
async def a_ai(m: Message):
    await m.answer("AI provayderlar tekshirilmoqda, 10-30 soniya kuting...")
    await m.answer("\n".join(await asyncio.to_thread(test_providers)))


@admin_router.message(Command("qayta"))
async def a_retry(m: Message, command: CommandObject):
    arg = (command.args or "").strip()
    if not arg.isdigit():
        return await m.answer("Format: /qayta BUYURTMA_RAQAMI (xato bergan yoki noto'g'ri chiqqan buyurtmani qayta bajaradi)")
    with db() as c:
        cur = c.execute("UPDATE orders SET status='paid' WHERE id=? AND status IN ('failed','working','done')", (int(arg),))
    if cur.rowcount == 0:
        return await m.answer("Bu buyurtma topilmadi yoki to'lanmagan.")
    asyncio.create_task(run_order(int(arg)))
    await m.answer(f"🔁 Buyurtma #{arg} qayta boshlandi.")


@admin_router.message(Command("orders"))
async def a_orders(m: Message):
    with db() as c:
        rows = c.execute("SELECT * FROM orders ORDER BY id DESC LIMIT 10").fetchall()
    if not rows:
        return await m.answer("Buyurtma yo'q.")
    await m.answer("\n".join(
        f"#{r['id']} | {r['status']} | {SERVICES[r['service']]['title']} | {fmt(r['amount'])} so'm" for r in rows
    ))


@admin_router.message(F.document, F.caption.regexp(r"^#\d+"))
async def a_deliver(m: Message):
    order_id = int(re.match(r"^#(\d+)", m.caption).group(1))
    with db() as c:
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if not o or o["status"] not in ("working", "paid"):
        return await m.answer("Bu buyurtma topilmadi yoki ish bosqichida emas.")
    buf = await admin_bot.download(m.document.file_id)
    await client_bot.send_document(
        o["user_id"],
        BufferedInputFile(buf.read(), filename=m.document.file_name or f"ish_{order_id}"),
        caption="✅ Ishingiz tayyor!",
    )
    with db() as c:
        c.execute("UPDATE orders SET status='done' WHERE id=?", (order_id,))
    await m.answer(f"✅ Buyurtma #{order_id} mijozga yuborildi.")


async def mark_check(order_id: int, cb: CallbackQuery, label: str):
    """Chek xabarini ikkala adminda ham yangilaydi (kim hal qilgani ko'rinadi)."""
    who = cb.from_user.full_name or str(cb.from_user.id)
    text = (cb.message.caption or "")[:880] + f"\n\n{label} ({who})"
    targets = CHECK_MSGS.pop(order_id, [(cb.message.chat.id, cb.message.message_id)])
    for chat_id, msg_id in targets:
        try:
            await admin_bot.edit_message_caption(chat_id=chat_id, message_id=msg_id, caption=text, reply_markup=None)
        except Exception as e:
            log.warning("Chek xabari yangilanmadi (%s): %s", chat_id, str(e)[:80])


@admin_router.callback_query(F.data.startswith("ok:"))
async def a_ok(cb: CallbackQuery):
    order_id = int(cb.data.split(":")[1])
    done = await confirm_payment(order_id)
    await cb.answer("Tasdiqlandi" if done else "Bu buyurtma allaqachon ko'rib chiqilgan", show_alert=not done)
    if done:
        await mark_check(order_id, cb, "✅ TASDIQLANDI")


@admin_router.callback_query(F.data.startswith("no:"))
async def a_no(cb: CallbackQuery):
    order_id = int(cb.data.split(":")[1])
    with db() as c:
        cur = c.execute("UPDATE orders SET status='rejected' WHERE id=? AND status='waiting_confirm'", (order_id,))
        o = c.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
    if cur.rowcount == 0:
        return await cb.answer("Bu buyurtma allaqachon ko'rib chiqilgan", show_alert=True)
    await client_bot.send_message(
        o["user_id"],
        f"❌ Buyurtma #{order_id}: to'lov tushmadi. Iltimos, {fmt(o['amount'])} so'm to'lab, "
        f"yangi buyurtma bering (/start). Savol bo'lsa {ADMIN_LINK} ga yozing.",
        parse_mode="HTML", link_preview_options=NOPREV,
    )
    await cb.answer("Rad etildi")
    await mark_check(order_id, cb, "❌ RAD ETILDI")


# ---------------------------------------------------------------- ISHGA TUSHIRISH
async def wait_for_network():
    """Internet yo'q paytda ishga tushsa, o'chib qolmasdan ulanishni kutadi."""
    while True:
        try:
            await client_bot.get_me()
            await admin_bot.get_me()
            return
        except TelegramUnauthorizedError:
            log.error("Bot tokeni noto'g'ri! CLIENT_BOT_TOKEN va ADMIN_BOT_TOKEN ni tekshiring.")
            raise SystemExit(1)
        except Exception as e:
            log.warning("Telegram'ga ulanib bo'lmadi (internet?): %s. 10 soniyadan keyin qayta uriniladi.", str(e)[:80])
            await asyncio.sleep(10)


async def start_health_server():
    """Render Web Service port ochiq bo'lishini talab qiladi (PORT berilganda ishga tushadi)."""
    port = os.getenv("PORT")
    if not port:
        return None

    async def handle(reader, writer):
        try:
            await reader.read(1024)
            writer.write(b"HTTP/1.1 200 OK\r\nContent-Type: text/plain\r\nContent-Length: 2\r\nConnection: close\r\n\r\nok")
            await writer.drain()
        finally:
            writer.close()

    server = await asyncio.start_server(handle, "0.0.0.0", int(port))
    log.info("Health server %s portda", port)
    return server


async def main():
    await start_health_server()
    init_db()
    with db() as c:  # bot o'chib qolganda yarim qolgan buyurtmalar
        n = c.execute("UPDATE orders SET status='failed', error='Bot qayta ishga tushdi, ish yarim qolgan', "
                      "notified=0 WHERE status='working'").rowcount
    if n:
        log.warning("%s ta yarim qolgan buyurtma 'failed' qilindi, adminga xabar beriladi", n)
    await wait_for_network()
    dp_client, dp_admin = Dispatcher(), Dispatcher()
    dp_client.include_router(client_router)
    dp_admin.include_router(admin_router)
    ai_names = ", ".join(available_providers()) or "YO'Q (kalitlarni tekshiring)"
    log.info("Botlar ishga tushdi. AI: %s (%s)", ai_names, AI_MODE)
    log.info("ADMIN_IDS = %s", ADMIN_IDS)
    try:
        await to_admins("send_message", f"✅ Bot ishga tushdi.\nAI: {ai_names} ({AI_MODE})\n/ai bilan tekshirib ko'ring.")
    except Exception:
        pass  # admin botga hali /start bosilmagan bo'lishi mumkin
    bg = asyncio.create_task(retry_notifications())
    try:
        await asyncio.gather(
            dp_client.start_polling(client_bot),
            dp_admin.start_polling(admin_bot),
        )
    finally:
        bg.cancel()


if __name__ == "__main__":
    asyncio.run(main())
