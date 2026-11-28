import asyncio
import io
import json
import logging
import os
import re
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart
from aiogram.types import (
    BufferedInputFile,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
    WebAppInfo,
)
from docx import Document
from fastapi import FastAPI
from fastapi.responses import HTMLResponse
from fpdf import FPDF
from google import genai
from pptx import Presentation
import uvicorn

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


def clean_url(raw_url: str, fallback: str = "https://med-student-live.onrender.com") -> str:
    if not raw_url:
        return fallback
    match = re.search(r"https://[^\s\]\)\"']+", raw_url.strip())
    if match:
        return match.group(0).rstrip(".,;]")
    return fallback


BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
WEBAPP_URL = clean_url(os.getenv("WEBAPP_URL", ""))
PORT = int(os.getenv("PORT", "10000"))

if not BOT_TOKEN:
    raise RuntimeError("BOT_TOKEN muhit o'zgaruvchisi topilmadi!")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
app_fastapi = FastAPI(title="MED STUDENT AI")

gemini_client = genai.Client(api_key=GEMINI_API_KEY) if GEMINI_API_KEY else None


@app_fastapi.get("/", response_class=HTMLResponse)
async def serve_index():
    index_path = Path("index.html")
    if index_path.exists():
        return HTMLResponse(content=index_path.read_text(encoding="utf-8"))
    return HTMLResponse(content="<h1>MED STUDENT AI ishlamoqda</h1>")


def build_prompt(data: dict) -> str:
    category = data.get("category") or "Referat"
    extra_action = data.get("extra_action") or ""
    topic = data.get("topic") or "Tibbiyot mavzusi"
    notes = data.get("notes") or ""
    pages = data.get("pages") or "10 bet / slayd"
    language = data.get("language") or "O'zbek tili"
    fmt = data.get("format") or "DOCX"
    include_images = data.get("include_images", True)
    include_tables = data.get("include_tables", True)

    return (
        f"Sen tibbiyot talabalari uchun professional akademik hujjat tayyorlovchi yordamchisan.\n"
        f"Hujjat turi: {category}\n"
        f"Qo'shimcha amal: {extra_action}\n"
        f"Mavzu yoki matn: {topic}\n"
        f"Qo'shimcha izoh / ko'rsatma: {notes}\n"
        f"Hajmi: {pages}\n"
        f"Til: {language}\n"
        f"Format: {fmt}\n"
        f"Jadvallar qo'shish: {'Ha' if include_images or include_tables else 'Ixtiyoriy'}\n\n"
        f"Talablar:\n"
        f"- Mazmunni aniq, ilmiy va tibbiy terminologiyaga mos holda yoz.\n"
        f"- Sarlavhalarni '##' yoki '###' bilan ajrat.\n"
        f"- Agar jadval kerak bo'lsa, oddiy matn yoki '|' belgisi yordamida aniq jadval tuz.\n"
        f"- Ortiqcha kirish gaplarsiz, to'g'ridan-to'g'ri hujjat matnini tayyorla."
    )


async def generate_ai_text(prompt: str) -> str:
    if not gemini_client:
        raise RuntimeError("GEMINI_API_KEY sozlanmagan.")

    response = await asyncio.to_thread(
        gemini_client.models.generate_content,
        model="gemini-3.8-flash",
        contents=prompt,
    )
    text = getattr(response, "text", None)
    if not text:
        raise RuntimeError("Gemini modelidan bo'sh javob qaytdi.")
    return text.strip()


def create_docx_bytes(title: str, content: str) -> bytes:
    doc = Document()
    doc.add_heading(title, level=1)

    for line in content.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("### "):
            doc.add_heading(stripped[4:].strip(), level=3)
        elif stripped.startswith("## "):
            doc.add_heading(stripped[3:].strip(), level=2)
        elif stripped.startswith("# "):
            doc.add_heading(stripped[2:].strip(), level=1)
        elif stripped.startswith(("- ", "* ")):
            doc.add_paragraph(stripped[2:].strip(), style="List Bullet")
        else:
            doc.add_paragraph(stripped)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def create_pptx_bytes(title: str, content: str) -> bytes:
    prs = Presentation()
    blank_layout = prs.slide_layouts[6]

    sections = []
    current_heading = title
    current_lines = []

    for line in content.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("## ") or stripped.startswith("# "):
            if current_lines:
                sections.append((current_heading, current_lines))
                current_lines = []
            current_heading = stripped.lstrip("#").strip()
        else:
            current_lines.append(stripped.lstrip("-* ").strip())

    if current_lines or not sections:
        sections.append((current_heading, current_lines or [title]))

    for heading, lines in sections[:12]:
        slide = prs.slides.add_slide(blank_layout)
        title_box = slide.shapes.add_textbox(
            left=914400 * 0.6,
            top=914400 * 0.4,
            width=914400 * 8.8,
            height=914400 * 0.8,
        )
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = heading[:120]

        body_box = slide.shapes.add_textbox(
            left=914400 * 0.6,
            top=914400 * 1.4,
            width=914400 * 8.8,
            height=914400 * 5.2,
        )
        tf_body = body_box.text_frame
        tf_body.word_wrap = True
        for idx, item in enumerate(lines[:8]):
            p = tf_body.paragraphs[0] if idx == 0 else tf_body.add_paragraph()
            p.text = f"• {item[:220]}"

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def create_pdf_bytes(title: str, content: str) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", size=14)

    safe_title = title.encode("latin-1", errors="replace").decode("latin-1")
    pdf.multi_cell(0, 10, safe_title)
    pdf.ln(4)

    pdf.set_font("Helvetica", size=11)
    for line in content.splitlines():
        safe_line = line.encode("latin-1", errors="replace").decode("latin-1")
        pdf.multi_cell(0, 7, safe_line)

    out = pdf.output()
    return bytes(out) if isinstance(out, (bytes, bytearray)) else out.encode("latin-1")


def safe_filename(topic: str, ext: str) -> str:
    cleaned = re.sub(r"[^\w\s-]", "", topic, flags=re.UNICODE).strip()
    cleaned = re.sub(r"\s+", "_", cleaned)[:40] or "hujjat"
    return f"{cleaned}.{ext}"


@dp.message(CommandStart())
async def cmd_start(message: Message):
    keyboard = ReplyKeyboardMarkup(
        keyboard=[
            [
                KeyboardButton(
                    text="MED STUDENT AI ni ochish",
                    web_app=WebAppInfo(url=WEBAPP_URL),
                )
            ]
        ],
        resize_keyboard=True,
    )
    await message.answer(
        "Assalomu alaykum! MED STUDENT AI botiga xush kelibsiz.\n"
        "Hujjat tayyorlash uchun pastdagi tugmani bosing:",
        reply_markup=keyboard,
    )


@dp.message(F.web_app_data)
async def handle_webapp_data(message: Message):
    raw_data = message.web_app_data.data
    try:
        data = json.loads(raw_data) if isinstance(raw_data, str) else {}
    except json.JSONDecodeError:
        data = {"topic": str(raw_data)}

    topic = (data.get("topic") or "Tibbiy hujjat").strip()
    fmt_raw = (data.get("format") or "DOCX").upper()

    status_msg = await message.answer(
        "So'rov qabul qilindi. AI hujjatni tayyorlamoqda, biroz kuting..."
    )

    try:
        prompt = build_prompt(data)
        ai_text = await generate_ai_text(prompt)

        if "PPTX" in fmt_raw or "POWERPOINT" in fmt_raw or "SLAYD" in fmt_raw:
            file_bytes = create_pptx_bytes(topic, ai_text)
            filename = safe_filename(topic, "pptx")
        elif "PDF" in fmt_raw:
            file_bytes = create_pdf_bytes(topic, ai_text)
            filename = safe_filename(topic, "pdf")
        else:
            file_bytes = create_docx_bytes(topic, ai_text)
            filename = safe_filename(topic, "docx")

        doc_file = BufferedInputFile(file_bytes, filename=filename)
        await message.answer_document(
            document=doc_file,
            caption=f"Tayyor hujjat: {topic}",
        )
        await status_msg.delete()

    except Exception as exc:
        logger.exception("Hujjat tayyorlashda xatolik:")
        await status_msg.edit_text(f"Xatolik yuz berdi: {exc}")


async def run_web_server():
    config = uvicorn.Config(app_fastapi, host="0.0.0.0", port=PORT, log_level="info")
    server = uvicorn.Server(config)
    await server.serve()


async def main():
    await bot.delete_webhook(drop_pending_updates=True)
    await asyncio.gather(
        run_web_server(),
        dp.start_polling(bot),
    )


if __name__ == "__main__":
    asyncio.run(main())
