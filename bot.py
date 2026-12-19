import os
import re
import json
import html
import sqlite3
import logging
import asyncio
import urllib.parse
import urllib.request
from io import BytesIO
from datetime import datetime, timedelta

import pytz
import docx
import google.generativeai as genai
from PIL import Image
from pypdf import PdfReader
from pptx import Presentation
from pptx.util import Pt
from duckduckgo_search import DDGS

from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import Command
from aiogram.types import BotCommand, ReplyKeyboardMarkup, KeyboardButton, BufferedInputFile

from apscheduler.schedulers.asyncio import AsyncIOScheduler
from apscheduler.jobstores.sqlalchemy import SQLAlchemyJobStore
from apscheduler.triggers.date import DateTrigger
from apscheduler.triggers.cron import CronTrigger

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
GEMINI_KEY = os.getenv("GEMINI_API_KEY")
if not BOT_TOKEN or not GEMINI_KEY:
    raise RuntimeError("TELEGRAM_BOT_TOKEN va GEMINI_API_KEY muhit o'zgaruvchilari o'rnatilishi shart!")

genai.configure(api_key=GEMINI_KEY)
MODEL_NAME = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
TASHKENT_TZ = pytz.timezone("Asia/Tashkent")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
scheduler = AsyncIOScheduler(
    jobstores={"default": SQLAlchemyJobStore(url="sqlite:///jobs.sqlite")},
    timezone=TASHKENT_TZ,
)

user_mode: dict[int, str] = {}

DB_PATH = "memory.sqlite"
with sqlite3.connect(DB_PATH) as _conn:
    _conn.execute("CREATE TABLE IF NOT EXISTS history (id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, role TEXT, text TEXT)")
    _conn.execute("CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)")
    _conn.execute("CREATE TABLE IF NOT EXISTS todos (id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, task TEXT, done INTEGER DEFAULT 0)")

MENU_TEXTS = {
    "👔 Menejer (Standart)",
    "🚀 Katta Topshiriq (Jamoa)",
    "🔍 Tadqiqotchi",
    "✍️ Ijrochi",
    "🧐 Sifat Nazoratchi",
    "⏰ Taymerlarim",
    "🌤 Ob-havo",
    "💱 Valyuta",
    "📝 Vazifalar",
    "ℹ️ Ma'lumot",
    "🧹 Xotirani tozalash",
}


def get_main_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="👔 Menejer (Standart)"), KeyboardButton(text="🚀 Katta Topshiriq (Jamoa)")],
            [KeyboardButton(text="🔍 Tadqiqotchi"), KeyboardButton(text="✍️ Ijrochi"), KeyboardButton(text="🧐 Sifat Nazoratchi")],
            [KeyboardButton(text="⏰ Taymerlarim"), KeyboardButton(text="🌤 Ob-havo"), KeyboardButton(text="💱 Valyuta")],
            [KeyboardButton(text="📝 Vazifalar"), KeyboardButton(text="ℹ️ Ma'lumot"), KeyboardButton(text="🧹 Xotirani tozalash")],
        ],
        resize_keyboard=True,
        input_field_placeholder="Savol yozing yoki 'Ertaga 9:00 da eslat' deb taymer qo'ying...",
    )


def add_history(user_id: int, role: str, text: str) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("INSERT INTO history (user_id, role, text) VALUES (?, ?, ?)", (user_id, role, text))
        conn.execute(
            "DELETE FROM history WHERE user_id = ? AND id NOT IN (SELECT id FROM history WHERE user_id = ? ORDER BY id DESC LIMIT 12)",
            (user_id, user_id),
        )


def clear_history(user_id: int) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM history WHERE user_id = ?", (user_id,))


def format_history(user_id: int) -> str:
    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute(
            "SELECT role, text FROM history WHERE user_id = ? ORDER BY id DESC LIMIT 8", (user_id,)
        ).fetchall()
    return "\n".join(f"{r.capitalize()}: {t}" for r, t in reversed(rows)) or "Tarix bo'sh."


async def send_long(message: types.Message, text: str, reply_markup=None) -> None:
    """4096 belgidan oshgan xabarlarni bo'lib yuboradi."""
    chunks = [text[i:i + 4000] for i in range(0, len(text), 4000)] or ["..."]
    for idx, chunk in enumerate(chunks):
        markup = reply_markup if idx == len(chunks) - 1 else None
        await message.answer(chunk, reply_markup=markup)


async def ask_gemini(prompt_or_parts) -> str:
    model = genai.GenerativeModel(MODEL_NAME)
    res = await asyncio.to_thread(model.generate_content, prompt_or_parts)
    return res.text.strip()


_currency_cache: dict = {"ts": 0.0, "text": ""}


def get_currency_rates() -> str:
    """O'zbekiston Markaziy Banki (cbu.uz) dan bugungi valyuta kurslarini oladi."""
    import time
    now_ts = time.time()
    if _currency_cache["text"] and now_ts - _currency_cache["ts"] < 900:
        return _currency_cache["text"]
    try:
        req = urllib.request.Request("https://cbu.uz/uz/arkhiv-kursov-valyut/json/", headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        wanted = {item["Ccy"]: item for item in data if item.get("Ccy") in ("USD", "EUR", "RUB")}
        lines = ["💱 <b>Markaziy Bank valyuta kurslari:</b>\n"]
        for ccy, flag in (("USD", "🇺🇸"), ("EUR", "🇪🇺"), ("RUB", "🇷🇺")):
            if ccy in wanted:
                it = wanted[ccy]
                diff = float(it.get("Diff", 0))
                sign = "📈 +" if diff > 0 else ("📉 " if diff < 0 else "➖ ")
                lines.append(f"{flag} <b>1 {ccy}</b> = <b>{it['Rate']} so'm</b> ({sign}{it['Diff']})")
        res = "\n".join(lines)
        _currency_cache.update({"ts": now_ts, "text": res})
        return res
    except Exception as e:
        return f"⚠️ Valyuta kursini olishda xatolik: {e}"


_weather_cache: dict = {"ts": 0.0, "text": ""}


def get_bekabad_weather() -> str:
    """Bekobod shahri ob-havosini oladi (MET Norway + wttr.in + Open-Meteo, 15 daqiqa kesh)."""
    import time
    now_ts = time.time()
    if _weather_cache["text"] and now_ts - _weather_cache["ts"] < 900:
        return _weather_cache["text"]

    # 1-urinish: MET Norway (yr.no) - Render IP larida cheklovsiz
    try:
        req = urllib.request.Request(
            "https://api.met.no/weatherapi/locationforecast/2.0/compact?lat=40.2206&lon=69.2697",
            headers={"User-Agent": "ai_team_bot/1.0 (telegram:@aiworkersfreebot)"},
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        ts0 = data["properties"]["timeseries"][0]["data"]
        det = ts0["instant"]["details"]
        sym = ts0.get("next_1_hours", {}).get("summary", {}).get("symbol_code", "")
        res = (
            f"🌍 <b>Toshkent viloyati, Bekobod shahri ob-havosi:</b>\n\n"
            f"• Holat: 🌤 {html.escape(sym.replace('_', ' ')) or 'Ochiq'}\n"
            f"• Hozirgi harorat: <b>{det['air_temperature']}°C</b>\n"
            f"• Namlik: {det['relative_humidity']}%\n"
            f"• Shamol: {round(det['wind_speed'] * 3.6, 1)} km/soat"
        )
        _weather_cache.update({"ts": now_ts, "text": res})
        return res
    except Exception:
        pass

    # 2-urinish: wttr.in
    try:
        req = urllib.request.Request("https://wttr.in/Bekabad,Uzbekistan?format=j1", headers={"User-Agent": "curl/8.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        cur = data["current_condition"][0]
        day = data["weather"][0]
        desc = cur["weatherDesc"][0]["value"]
        res = (
            f"🌍 <b>Toshkent viloyati, Bekobod shahri ob-havosi:</b>\n\n"
            f"• Holat: 🌤 {html.escape(desc)}\n"
            f"• Hozirgi harorat: <b>{cur['temp_C']}°C</b> (his qilinishi: {cur['FeelsLikeC']}°C)\n"
            f"• Bugungi min / max: <b>{day['mintempC']}°C</b> / <b>{day['maxtempC']}°C</b>\n"
            f"• Namlik: {cur['humidity']}%\n"
            f"• Shamol: {cur['windspeedKmph']} km/soat"
        )
        _weather_cache.update({"ts": now_ts, "text": res})
        return res
    except Exception:
        pass

    # 2-urinish: Open-Meteo
    url = (
        "https://api.open-meteo.com/v1/forecast?latitude=40.2206&longitude=69.2697"
        "&current=temperature_2m,relative_humidity_2m,wind_speed_10m,weather_code"
        "&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max"
        "&timezone=Asia%2FTashkent&forecast_days=1"
    )
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        cur, daily = data["current"], data["daily"]
        res = (
            f"🌍 <b>Toshkent viloyati, Bekobod shahri ob-havosi:</b>\n\n"
            f"• Hozirgi harorat: <b>{cur['temperature_2m']}°C</b>\n"
            f"• Bugungi min / max: <b>{daily['temperature_2m_min'][0]}°C</b> / <b>{daily['temperature_2m_max'][0]}°C</b>\n"
            f"• Namlik: {cur['relative_humidity_2m']}%\n"
            f"• Shamol: {cur['wind_speed_10m']} km/soat\n"
            f"• Yog'ingarchilik ehtimoli: {daily['precipitation_probability_max'][0]}%"
        )
        _weather_cache.update({"ts": now_ts, "text": res})
        return res
    except Exception as e:
        return f"⚠️ Ob-havo ma'lumotini olishda xatolik: {e}"


async def send_daily_weather():
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = 'admin_chat_id'").fetchone()
    if row:
        try:
            await bot.send_message(
                int(row[0]),
                f"🌅 <b>Xayrli tong, Admin!</b>\n\n{get_bekabad_weather()}",
                parse_mode="HTML",
                reply_markup=get_main_keyboard(),
            )
        except Exception as e:
            logging.error(f"Kunlik ob-havo yuborishda xatolik: {e}")


async def send_daily_digest():
    """Har kuni 09:00 da ishonchli manbadan (BBC Uzbek / Wikipedia) qiziqishlarga mos 1 ta mavzu yuboradi."""
    import xml.etree.ElementTree as ET
    with sqlite3.connect(DB_PATH) as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = 'admin_chat_id'").fetchone()
        pref_row = conn.execute("SELECT value FROM settings WHERE key = 'interests'").fetchone()
    if not row:
        return
    uid = int(row[0])
    interests = pref_row[0] if pref_row else "Texnologiya, Sun'iy intellekt, Ilm-fan, Biznes"

    news_items = []
    try:
        req = urllib.request.Request("https://feeds.bbci.co.uk/uzbek/rss.xml", headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            root = ET.fromstring(resp.read())
        for item in root.findall("./channel/item")[:8]:
            title = item.findtext("title", "")
            link = item.findtext("link", "")
            desc = item.findtext("description", "")
            if title:
                news_items.append(f"- {title}: {desc} ({link})")
    except Exception:
        pass

    sources_ctx = "\n".join(news_items) if news_items else "BBC Uzbek RSS vaqtincha ochilmadi, umumiy ilmiy/texnologik fakt tanla."
    prompt = (
        f"Adminning qiziqishlari: {interests}.\n"
        f"Quyidagi ishonchli manba (BBC Uzbek) yangiliklaridan Adminning qiziqishlariga eng mos 1 tasini tanla "
        f"(yoki shunga mos ishonchli ilmiy-texnologik fakt ber):\n{sources_ctx}\n\n"
        "O'zbek tilida qisqa, qiziqarli xulosa yoz (manba havolasini ham qo'sh). "
        "Oxirida: 'Shu mavzu bo'yicha savolingiz bo'lsa, bemalol so'rang, Admin!' deb yoz."
    )
    try:
        digest = await ask_gemini(prompt)
        add_history(uid, "model", digest)
        await send_long(
            await bot.send_message(uid, "📰 <b>Kunning qiziqarli mavzusi (Admin uchun):</b>", parse_mode="HTML"),
            digest,
            reply_markup=get_main_keyboard(),
        )
    except Exception as e:
        logging.error(f"Kunlik mavzu yuborishda xatolik: {e}")


def search_web(query: str, max_results: int = 3) -> str:
    if len(query.strip()) < 6 or any(w in query.lower() for w in ("salom", "qalesan", "privet", "hello")):
        return ""
    try:
        with DDGS(timeout=5) as ddgs:
            results = list(ddgs.text(query, max_results=max_results))
            return "\n\n".join(f"📌 {r.get('title')}: {r.get('body')} ({r.get('href')})" for r in results)
    except Exception:
        return ""


def generate_ai_image(prompt_text: str) -> BytesIO:
    encoded = urllib.parse.quote(prompt_text.replace("\n", " ").strip()[:200])
    urls = [
        f"https://image.pollinations.ai/prompt/{encoded}?model=turbo",
        f"https://image.pollinations.ai/prompt/{encoded}?model=flux&width=1024&height=1024",
    ]
    last_err = None
    for url in urls:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                data = resp.read()
                if len(data) > 1000:
                    return BytesIO(data)
        except Exception as e:
            last_err = e
    raise RuntimeError(f"Rasm serverida vaqtinchalik cheklov: {last_err}")


def create_docx_file(title: str, content: str) -> BytesIO:
    doc = docx.Document()
    doc.add_heading(title, 0)
    for p in (s.strip() for s in content.split("\n\n") if s.strip()):
        if p.startswith("# "):
            doc.add_heading(p[2:], level=1)
        elif p.startswith("## "):
            doc.add_heading(p[3:], level=2)
        elif p.startswith("### "):
            doc.add_heading(p[4:], level=3)
        else:
            doc.add_paragraph(p)
    stream = BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream


def create_pptx_presentation(title: str, content: str) -> BytesIO:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = "AI Agentlar Jamoasi tomonidan tayyorlandi"

    for sec in [s.strip() for s in content.split("\n\n") if s.strip()][:10]:
        lines = sec.split("\n")
        header = lines[0].replace("#", "").replace("*", "").strip()
        body_lines = lines[1:] if len(lines) > 1 else [header]
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = header[:60]
        tf = slide.placeholders[1].text_frame
        tf.text = ""
        for b in body_lines:
            clean = b.lstrip("-* ").strip()
            if clean:
                p = tf.add_paragraph()
                p.text = clean[:120]
                p.font.size = Pt(16)

    stream = BytesIO()
    prs.save(stream)
    stream.seek(0)
    return stream


def extract_document_text(file_bytes: bytes, ext: str) -> str:
    try:
        if ext == ".pdf":
            reader = PdfReader(BytesIO(file_bytes))
            return "\n".join(p.extract_text() or "" for p in reader.pages[:15])[:10000]
        if ext == ".docx":
            doc = docx.Document(BytesIO(file_bytes))
            return "\n".join(p.text for p in doc.paragraphs if p.text)[:10000]
        if ext == ".pptx":
            prs = Presentation(BytesIO(file_bytes))
            runs = [
                p.text
                for s in prs.slides
                for sh in s.shapes if sh.has_text_frame
                for p in sh.text_frame.paragraphs if p.text
            ]
            return "\n".join(runs)[:10000]
        if ext == ".txt":
            return file_bytes.decode("utf-8", errors="ignore")[:10000]
    except Exception:
        pass
    return ""


# ==================== TAYMER TIZIMI ====================

async def send_scheduled_reminder(user_id: int, reminder_text: str):
    try:
        await bot.send_message(
            chat_id=user_id,
            text=f"⏰ <b>Eslatma!</b>\n\n{html.escape(reminder_text)}",
            parse_mode="HTML",
            reply_markup=get_main_keyboard(),
        )
    except Exception as e:
        logging.error(f"Eslatma yuborishda xatolik [{user_id}]: {e}")


async def parse_timer_intent(user_msg: str) -> dict | None:
    now = datetime.now(TASHKENT_TZ).strftime("%Y-%m-%d %H:%M:%S")
    prompt = (
        f"You are a timer parser (Tashkent UTC+5, now: {now}).\n"
        f'User message: "{user_msg}"\n'
        "If the user wants a reminder/timer/alarm, return ONLY valid JSON:\n"
        '- One-time: {"type":"once","run_at":"YYYY-MM-DD HH:MM:SS","message":"text in Uzbek"}\n'
        '- Recurring: {"type":"recurring","cron":"MM HH * * *","message":"text in Uzbek"}\n'
        '- Interval: {"type":"interval","seconds":<int>,"message":"text in Uzbek"}\n'
        "If NOT a timer request, return: null\nJSON only."
    )
    try:
        raw = await ask_gemini(prompt)
        raw = re.sub(r"^```[a-z]*\n?|\n?```$", "", raw).strip()
        return None if raw.lower() in ("null", "") else json.loads(raw)
    except Exception as e:
        logging.warning(f"Taymer parse xatoligi: {e}")
        return None


async def schedule_timer(user_id: int, info: dict) -> str:
    now = datetime.now(TASHKENT_TZ)
    msg = info.get("message", "Eslatma!")
    job_id = f"user_{user_id}_{now.strftime('%Y%m%d%H%M%S%f')}"
    t_type = info.get("type", "once")

    if t_type == "interval":
        sec = max(5, int(info.get("seconds", 60)))
        run_at = now + timedelta(seconds=sec)
        scheduler.add_job(send_scheduled_reminder, DateTrigger(run_date=run_at, timezone=TASHKENT_TZ),
                          args=[user_id, msg], id=job_id, replace_existing=True)
        return f"✅ <b>Taymer o'rnatildi!</b>\n⏱ {sec} soniyadan keyin eslataman:\n📝 <i>{html.escape(msg)}</i>"

    if t_type == "once":
        try:
            run_at = TASHKENT_TZ.localize(datetime.strptime(info.get("run_at", ""), "%Y-%m-%d %H:%M:%S"))
            if run_at <= now:
                run_at = now + timedelta(minutes=1)
        except Exception:
            run_at = now + timedelta(minutes=5)
        scheduler.add_job(send_scheduled_reminder, DateTrigger(run_date=run_at, timezone=TASHKENT_TZ),
                          args=[user_id, msg], id=job_id, replace_existing=True)
        return f"✅ <b>Eslatma o'rnatildi!</b>\n📅 {run_at.strftime('%d-%m-%Y %H:%M')} da:\n📝 <i>{html.escape(msg)}</i>"

    if t_type == "recurring":
        parts = info.get("cron", "0 9 * * *").split()
        m, h, d, mo, dow = parts if len(parts) == 5 else ("0", "9", "*", "*", "*")
        scheduler.add_job(send_scheduled_reminder,
                          CronTrigger(minute=m, hour=h, day=d, month=mo, day_of_week=dow, timezone=TASHKENT_TZ),
                          args=[user_id, msg], id=job_id, replace_existing=True)
        return f"✅ <b>Takroriy eslatma o'rnatildi!</b>\n🔁 Jadval: <code>{html.escape(' '.join([m,h,d,mo,dow]))}</code>\n📝 <i>{html.escape(msg)}</i>"

    return "❌ Taymer turini aniqlab bo'lmadi."


def get_user_jobs(user_id: int) -> list:
    prefix = f"user_{user_id}_"
    return [j for j in scheduler.get_jobs() if j.id.startswith(prefix)]


# ==================== AGENTLAR LOGIKASI ====================

async def run_full_team_pipeline(user_query: str, status_msg: types.Message | None = None) -> str:
    if status_msg:
        await status_msg.edit_text("⏳ <b>1/4:</b> Menejer reja tuzmoqda...", parse_mode="HTML")
    plan = await ask_gemini(f"Sen Team Leadsan. Topshiriq: '{user_query}'. Qisqa reja tuz.")

    if status_msg:
        await status_msg.edit_text("🔍 <b>2/4:</b> Tadqiqotchi ma'lumot yig'moqda...", parse_mode="HTML")
    web_data = await asyncio.to_thread(search_web, user_query[:100])
    research = await ask_gemini(f"Sen Tadqiqotchisan. Topshiriq: '{user_query}'. Reja: {plan}. Web: {web_data}. Tahlil qil.")

    if status_msg:
        await status_msg.edit_text("✍️ <b>3/4:</b> Ijrochi yechim tayyorlamoqda...", parse_mode="HTML")
    execution = await ask_gemini(f"Sen Ijrochisan. Topshiriq: '{user_query}'. Tadqiqot: {research}. Mukammal yechim yoz.")

    if status_msg:
        await status_msg.edit_text("🧐 <b>4/4:</b> Sifat nazoratchi tekshirmoqda...", parse_mode="HTML")
    critic = await ask_gemini(f"Sen Sifat Nazoratchisisan. Topshiriq: '{user_query}'. Natija: {execution}. Kamchilik va tavsiyalar yoz.")

    return await ask_gemini(
        f'Sen Team Leadsan. Topshiriq: "{user_query}"\nNatija: {execution}\nNazorat: {critic}\n'
        "O'zbek tilida chiroyli yakuniy hisobot tayyorla."
    )


# ==================== TELEGRAM HANDLERLARI ====================

HELP_TEXT = (
    "🤖 <b>AI Jamoa Bot — Barcha imkoniyatlar va buyruqlar:</b>\n\n"
    "👔 <b>Rejimlar (tugmalar orqali):</b>\n"
    "• <b>Menejer (Standart)</b> — tez javob, internet qidiruv, doimiy xotira.\n"
    "• <b>Katta Topshiriq (Jamoa)</b> — 4 ta AI mutaxassis hisobot + Word (.docx) / Slayd (.pptx) tayyorlaydi.\n"
    "• <b>Tadqiqotchi / Ijrochi / Sifat Nazoratchi</b> — alohida mutaxassislar.\n\n"
    "⚡ <b>Aqlli funksiyalar:</b>\n"
    "• <b>🌤 Ob-havo</b> — Bekobod shahri ob-havosi (har kuni 08:00 da avtomatik ham keladi).\n"
    "• <b>💱 Valyuta</b> — Markaziy Bank (USD, EUR, RUB) kurslari.\n"
    "• <b>📝 Vazifalar</b> — <code>vazifa: ...</code> deb qo'shing, <code>/vazifalar</code> va <code>/bajarildi ID</code>.\n"
    "• <b>⏰ Taymerlarim</b> — <i>'10 daqiqadan keyin uyg'ot'</i>, <i>'har kuni 9:00 da eslat'</i>, <i>'taymerlarni bekor qil'</i>.\n"
    "• <b>🎨 Rasm chizish</b> — <i>'quyosh rasmini chizib ber'</i>.\n"
    "• <b>🎙 Ovozli xabar</b> — ovozli xabar yuborsangiz tinglab javob beradi.\n"
    "• <b>📑 Hujjat va Rasm tahlili</b> — PDF, DOCX, PPTX, TXT va rasm yuboring.\n"
    "• <b>📰 Kunlik mavzu</b> — har kuni 09:00 da qiziqishlaringizga mos yangilik.\n\n"
    "📌 <b>Buyruqlar:</b>\n"
    "/start — Bosh menyu\n"
    "/vazifalar — Vazifalar ro'yxati\n"
    "/bajarildi — Vazifani bajarilgan deb belgilash\n"
    "/timers — Faol taymerlar\n"
    "/qiziqishlar — Kunlik mavzu qiziqishlarini sozlash\n"
    "/clear — Suhbat xotirasini tozalash"
)


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    user_mode[message.from_user.id] = "lead"
    await message.answer(
        f"👋 <b>Assalomu alaykum, Admin!</b>\n\n{HELP_TEXT}",
        reply_markup=get_main_keyboard(),
        parse_mode="HTML",
    )


@dp.message(Command("vazifalar"))
async def cmd_todos(message: types.Message):
    uid = message.from_user.id
    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute("SELECT id, task, done FROM todos WHERE user_id = ? ORDER BY id DESC LIMIT 15", (uid,)).fetchall()
    if not rows:
        await message.answer("📝 <b>Vazifalar ro'yxati bo'sh, Admin.</b>\nQo'shish: <code>vazifa: Kitob o'qish</code>", parse_mode="HTML")
        return
    lines = [f"{'✅' if d else '⬜'} <code>{tid}</code>. {html.escape(t)}" for tid, t, d in rows]
    await message.answer("📝 <b>Vazifalaringiz:</b>\n\n" + "\n".join(lines) + "\n\nBelgilash: <code>/bajarildi ID</code>", parse_mode="HTML")


@dp.message(Command("bajarildi"))
async def cmd_todo_done(message: types.Message):
    parts = (message.text or "").split(maxsplit=1)
    if len(parts) < 2 or not parts[1].strip().isdigit():
        await message.answer("ℹ️ Namuna: <code>/bajarildi 1</code>", parse_mode="HTML")
        return
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("UPDATE todos SET done = 1 WHERE id = ? AND user_id = ?", (int(parts[1].strip()), message.from_user.id))
    await message.answer("✅ <b>Vazifa bajarildi deb belgilandi, Admin!</b>", parse_mode="HTML")


@dp.message(Command("qiziqishlar"))
async def cmd_interests(message: types.Message):
    parts = (message.text or "").split(maxsplit=1)
    if len(parts) < 2:
        with sqlite3.connect(DB_PATH) as conn:
            row = conn.execute("SELECT value FROM settings WHERE key = 'interests'").fetchone()
        cur = row[0] if row else "Texnologiya, Sun'iy intellekt, Ilm-fan, Biznes"
        await message.answer(
            f"🎯 <b>Hozirgi qiziqishlaringiz:</b> {html.escape(cur)}\n\n"
            "O'zgartirish uchun shunday yozing:\n<code>/qiziqishlar AI, kiberxavfsizlik, startaplar</code>",
            parse_mode="HTML",
            reply_markup=get_main_keyboard(),
        )
        return
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('interests', ?)", (parts[1].strip(),))
    await message.answer(f"✅ <b>Qiziqishlar saqlandi, Admin:</b> {html.escape(parts[1].strip())}", parse_mode="HTML")


@dp.message(Command("clear"))
async def cmd_clear(message: types.Message):
    clear_history(message.from_user.id)
    user_mode[message.from_user.id] = "lead"
    await message.answer("🧹 <b>Xotira tozalandi, Admin!</b>", reply_markup=get_main_keyboard(), parse_mode="HTML")


@dp.message(Command("timers"))
async def cmd_timers(message: types.Message):
    jobs = get_user_jobs(message.from_user.id)
    if not jobs:
        await message.answer(
            "⏰ <b>Faol taymerlaringiz yo'q.</b>\nMasalan: <i>'5 daqiqadan keyin uyg'ot'</i>",
            parse_mode="HTML",
            reply_markup=get_main_keyboard(),
        )
        return
    lines = [f"• <code>{j.id[-8:]}</code> → ⏰ {j.next_run_time.strftime('%d-%m-%Y %H:%M')}" for j in jobs if j.next_run_time]
    await message.answer(
        f"⏰ <b>Faol taymerlar ({len(lines)} ta):</b>\n\n" + "\n".join(lines) + "\n\n🗑 Bekor qilish: <i>'taymerlarni bekor qil'</i>",
        parse_mode="HTML",
        reply_markup=get_main_keyboard(),
    )


@dp.message(F.text.in_(MENU_TEXTS))
async def handle_menu_buttons(message: types.Message):
    uid, text = message.from_user.id, message.text
    mode_map = {
        "👔 Menejer (Standart)": ("lead", "👔 <b>Menejer rejimi.</b> Savolingizni yozing:"),
        "🚀 Katta Topshiriq (Jamoa)": ("team", "🚀 <b>Butun Jamoa rejimi!</b> Topshiriq yozing — 4 ta mutaxassis hisobot va Word/PPTX tayyorlaydi:"),
        "🔍 Tadqiqotchi": ("researcher", "🔍 <b>Tadqiqotchi bilan suhbat.</b> Savolingizni yozing:"),
        "✍️ Ijrochi": ("executor", "✍️ <b>Ijrochi bilan suhbat.</b> Kod yoki matn topshiring:"),
        "🧐 Sifat Nazoratchi": ("critic", "🧐 <b>Sifat Nazoratchi.</b> Tekshirish uchun matn/kod yuboring:"),
    }
    if text in mode_map:
        user_mode[uid], reply = mode_map[text]
        await message.answer(reply, reply_markup=get_main_keyboard(), parse_mode="HTML")
    elif text == "⏰ Taymerlarim":
        await cmd_timers(message)
    elif text == "🌤 Ob-havo":
        weather_text = await asyncio.to_thread(get_bekabad_weather)
        await message.answer(f"Salom, Admin!\n\n{weather_text}", parse_mode="HTML", reply_markup=get_main_keyboard())
    elif text == "💱 Valyuta":
        rates_text = await asyncio.to_thread(get_currency_rates)
        await message.answer(f"Salom, Admin!\n\n{rates_text}", parse_mode="HTML", reply_markup=get_main_keyboard())
    elif text == "📝 Vazifalar":
        await cmd_todos(message)
    elif text == "🧹 Xotirani tozalash":
        await cmd_clear(message)
    elif text == "ℹ️ Ma'lumot":
        await message.answer(HELP_TEXT, reply_markup=get_main_keyboard(), parse_mode="HTML")


@dp.message(F.voice | F.audio)
async def handle_voice(message: types.Message):
    status = await message.answer("🎙 <i>Ovozli xabar tinglanmoqda...</i>", parse_mode="HTML")
    try:
        file_obj = message.voice or message.audio
        buf = BytesIO()
        await bot.download(file_obj, destination=buf)
        mime = "audio/ogg" if message.voice else (message.audio.mime_type or "audio/mpeg")
        res = await ask_gemini([
            "Sen AI yordamchisan. Foydalanuvchiga doim 'Admin' deb murojaat qil. "
            "Ushbu ovozli xabarni tinglab, unga o'zbek tilida aniq va foydali javob ber.",
            {"mime_type": mime, "data": buf.getvalue()},
        ])
        await status.delete()
        await send_long(message, res, reply_markup=get_main_keyboard())
    except Exception as e:
        await status.edit_text(f"⚠️ Ovozli xabarda xatolik: {e}")


@dp.message(F.photo)
async def handle_photo(message: types.Message):
    status = await message.answer("📸 <i>Rasm tahlil qilinmoqda...</i>", parse_mode="HTML")
    try:
        buf = BytesIO()
        await bot.download(message.photo[-1], destination=buf)
        img = Image.open(BytesIO(buf.getvalue()))
        caption = message.caption or "Ushbu rasmni tahlil qil."
        res = await ask_gemini([f"Sen AI mutaxassisisan. {caption}. O'zbek tilida javob ber.", img])
        await status.delete()
        await send_long(message, res, reply_markup=get_main_keyboard())
    except Exception as e:
        await status.edit_text(f"⚠️ Xatolik: {e}")


@dp.message(F.document)
async def handle_document(message: types.Message):
    fname = message.document.file_name or "hujjat"
    ext = os.path.splitext(fname.lower())[1]
    if ext not in (".pdf", ".docx", ".pptx", ".txt"):
        await message.answer("⚠️ Faqat PDF, DOCX, PPTX va TXT formatlar qo'llab-quvvatlanadi.")
        return

    status = await message.answer(f"📑 <i>'{html.escape(fname)}' o'rganilmoqda...</i>", parse_mode="HTML")
    try:
        buf = BytesIO()
        await bot.download(message.document, destination=buf)
        doc_text = extract_document_text(buf.getvalue(), ext)
        task = message.caption or "Ushbu hujjatning asosiy mazmuni va xulosalarini tahlil qil."
        report = await run_full_team_pipeline(f"Hujjat: {fname}\nTopshiriq: {task}\nMazmuni:\n{doc_text}", status)
        await status.delete()
        await send_long(message, report)

        docx_file = create_docx_file(f"Hisobot: {fname}", report)
        await message.answer_document(
            BufferedInputFile(docx_file.getvalue(), filename=f"Tahlil_{fname}.docx"),
            caption="📄 Tahlilning Word (DOCX) hujjati",
            reply_markup=get_main_keyboard(),
        )
    except Exception as e:
        await status.edit_text(f"⚠️ Xatolik: {e}")


@dp.message()
async def handle_user_message(message: types.Message):
    text = message.text
    if not text:
        return
    uid = message.from_user.id
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('admin_chat_id', ?)", (str(uid),))
    lower = text.lower()
    mode = user_mode.get(uid, "lead")
    add_history(uid, "user", text)

    if any(k in lower for k in ("ob havo", "ob-havo", "obhavo", "погода", "weather")):
        weather_text = await asyncio.to_thread(get_bekabad_weather)
        await message.answer(f"Salom, Admin!\n\n{weather_text}", parse_mode="HTML", reply_markup=get_main_keyboard())
        return

    if any(k in lower for k in ("kurs", "valyuta", "dollar", "evro", "rubl")):
        rates_text = await asyncio.to_thread(get_currency_rates)
        await message.answer(f"Salom, Admin!\n\n{rates_text}", parse_mode="HTML", reply_markup=get_main_keyboard())
        return

    if lower.startswith("vazifa:"):
        task_text = text.split(":", 1)[1].strip()
        if task_text:
            with sqlite3.connect(DB_PATH) as conn:
                conn.execute("INSERT INTO todos (user_id, task) VALUES (?, ?)", (uid, task_text))
            await message.answer(f"✅ <b>Vazifa qo'shildi, Admin:</b> {html.escape(task_text)}\nKo'rish: /vazifalar", parse_mode="HTML")
            return

    if any(k in lower for k in ("taymerlarni bekor qil", "taymerlarni o'chir", "stop timer", "timerni bekor")):
        jobs = get_user_jobs(uid)
        for j in jobs:
            j.remove()
        await message.answer(
            f"🗑 <b>{len(jobs)} ta taymer bekor qilindi.</b>" if jobs else "ℹ️ Faol taymer topilmadi.",
            reply_markup=get_main_keyboard(),
            parse_mode="HTML",
        )
        return

    timer_kw = ("daqiqadan", "soatdan", "soniyadan", "eslat", "uyg'ot", "har kuni", "har soat", "taymer", "timer", "alarm", "remind")
    if any(k in lower for k in timer_kw):
        info = await parse_timer_intent(text)
        if info:
            await message.answer(await schedule_timer(uid, info), parse_mode="HTML", reply_markup=get_main_keyboard())
            return

    if any(k in lower for k in ("chizib ber", "chizgin", "rasm yarat", "rasmini yarat", "surat chiz", "draw")):
        status = await message.answer("🎨 <i>Rasm chizilmoqda...</i>", parse_mode="HTML")
        try:
            eng = await ask_gemini(f"Convert to a single-line detailed English image prompt (no quotes): {text}")
            img_io = await asyncio.to_thread(generate_ai_image, eng.replace('"', ""))
            await status.delete()
            raw = img_io.getvalue()
            await message.answer_photo(BufferedInputFile(raw, filename="image.jpg"), caption=f"✨ {text}", reply_markup=get_main_keyboard())
            await message.answer_document(BufferedInputFile(raw, filename="image_HD.jpg"), caption="📁 HD format")
        except Exception as e:
            await status.edit_text(f"⚠️ Rasm chizishda xatolik: {e}")
        return

    await bot.send_chat_action(message.chat.id, "typing")

    if mode == "team":
        status = await message.answer("⏳ <b>Jamoa ishga tushdi...</b>", parse_mode="HTML")
        try:
            report = await run_full_team_pipeline(text, status)
            add_history(uid, "model", report)
            await status.delete()
            await send_long(message, report, reply_markup=get_main_keyboard())

            if any(w in lower for w in ("slayd", "taqdimot", "prezentatsiya", "pptx")):
                pptx = create_pptx_presentation("AI Taqdimot", report)
                await message.answer_document(BufferedInputFile(pptx.getvalue(), filename="Taqdimot.pptx"), caption="📊 PowerPoint (.pptx)")

            if any(w in lower for w in ("hujjat", "word", "docx", "hisobot", "maqola")) or len(report) > 1500:
                doc = create_docx_file("Topshiriq Hisoboti", report)
                await message.answer_document(BufferedInputFile(doc.getvalue(), filename="Hisobot.docx"), caption="📄 Word (.docx)")

            user_mode[uid] = "lead"
        except Exception as e:
            await status.edit_text(f"⚠️ Xatolik: {e}")
        return

    roles = {
        "lead": "Sen do'stona Jamoa Menejerisan. Foydalanuvchiga doim 'Admin' deb hurmat bilan murojaat qil. Tez va tabiiy javob ber.",
        "researcher": "Sen Tadqiqotchisan. Foydalanuvchiga doim 'Admin' deb murojaat qil. Chuqur faktlar va tahlil ber.",
        "executor": "Sen Ijrochisan. Foydalanuvchiga doim 'Admin' deb murojaat qil. Aniq kodlar va amaliy yechim yoz.",
        "critic": "Sen Sifat Nazoratchisisan. Foydalanuvchiga doim 'Admin' deb murojaat qil. Kamchiliklarni topib, yaxshilashni ko'rsat.",
    }
    try:
        web_ctx = ""
        if mode in ("lead", "researcher") and len(text.strip()) >= 6:
            web_res = await asyncio.to_thread(search_web, text[:120])
            if web_res:
                web_ctx = f"\nInternetdan topilgan yangi ma'lumotlar:\n{web_res}\n"
        prompt = (
            f"{roles.get(mode, roles['lead'])}\n"
            f"Suhbat tarixi:\n{format_history(uid)}\n"
            f"{web_ctx}"
            f"Admin: {text}\n"
            "O'zbek tilida javob ber (agar internet ma'lumoti bo'lsa, undan foydalanib aniq javob ber)."
        )
        reply = await ask_gemini(prompt)
        add_history(uid, "model", reply)
        await send_long(message, reply, reply_markup=get_main_keyboard())
    except Exception as e:
        await message.answer(f"⚠️ Xatolik: {e}")


# ==================== 24/7 BULUT HEALTH-CHECK SERVER ====================

async def start_health_server():
    """Render, Koyeb, HF Spaces kabi free-tier bulutlar uchun yengil HTTP server."""
    port = int(os.getenv("PORT", "8080"))

    async def handle_client(reader: asyncio.StreamReader, writer: asyncio.StreamWriter):
        await reader.read(1024)
        writer.write(b"HTTP/1.1 200 OK\r\nContent-Type: text/plain\r\nContent-Length: 2\r\n\r\nOK")
        await writer.drain()
        writer.close()

    server = await asyncio.start_server(handle_client, "0.0.0.0", port)
    logging.info(f"Health-check server 0.0.0.0:{port} da ishga tushdi")
    return server


async def main():
    scheduler.add_job(
        send_daily_weather,
        CronTrigger(hour=8, minute=0, timezone=TASHKENT_TZ),
        id="daily_bekabad_weather",
        replace_existing=True,
    )
    scheduler.add_job(
        send_daily_digest,
        CronTrigger(hour=9, minute=0, timezone=TASHKENT_TZ),
        id="daily_news_digest",
        replace_existing=True,
    )
    scheduler.start()
    await start_health_server()
    await bot.set_my_commands([
        BotCommand(command="start", description="🚀 Bosh menyu"),
        BotCommand(command="vazifalar", description="📝 Vazifalar ro'yxati"),
        BotCommand(command="bajarildi", description="✅ Vazifani bajarilgan deb belgilash"),
        BotCommand(command="timers", description="⏰ Faol taymerlar"),
        BotCommand(command="qiziqishlar", description="🎯 Kunlik mavzu qiziqishlari"),
        BotCommand(command="clear", description="🧹 Xotirani tozalash"),
    ])
    logging.info("AI Agentlar Jamoasi ishga tushdi!")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
