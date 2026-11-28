import asyncio
import json
import os
import tempfile
from pathlib import Path

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import CommandStart
from aiogram.types import (
    FSInputFile,
    KeyboardButton,
    ReplyKeyboardMarkup,
    WebAppInfo,
)
from dotenv import load_dotenv
from docx import Document
from fastapi import FastAPI
from fastapi.responses import FileResponse
from fpdf import FPDF
from google import genai
from pptx import Presentation
import uvicorn

load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
WEBAPP_URL = os.getenv("WEBAPP_URL", "https://sizning-domeningiz.uz").strip()

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
ai_client = genai.Client(api_key=GEMINI_API_KEY)

app = FastAPI(title="MED STUDENT AI")
BASE_DIR = Path(__file__).resolve().parent


@app.get("/")
async def serve_webapp():
    return FileResponse(BASE_DIR / "index.html")


def generate_ai_text(payload: dict) -> str:
    service = payload.get("service", "Referat")
    file_tool = payload.get("file_tool")
    topic = payload.get("topic", "")
    extra_notes = payload.get("extra_notes", "")
    pages = payload.get("pages", 10)
    language = payload.get("language", "O'zbek tili")
    include_tables = payload.get("include_tables", True)

    task_name = file_tool if file_tool else service
    prompt = (
        f"Sen tibbiyot va oliy ta'lim talabalari uchun akademik yordamchisan.\n"
        f"Xizmat turi: {task_name}\n"
        f"Mavzu: {topic}\n"
        f"Til: {language}\n"
        f"Hajmi: taxminan {pages} sahifa yoki slaydga mos tuzilma.\n"
        f"Jadvallar kerakmi: {'Ha' if include_tables else 'Yoq'}\n"
        f"Qo'shimcha ko'rsatma yoki matn: {extra_notes}\n\n"
        f"Hujjatni aniq bo'limlar (Kirish, Asosiy qism, Xulosa va Foydalanilgan adabiyotlar) "
        f"bilan tartibli, ilmiy va tushunarli tilda yozib ber."
    )

    response = ai_client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
    )
    return response.text or "Matn yaratilmadi."


def build_docx(title: str, content: str, out_path: str):
    doc = Document()
    doc.add_heading(title or "MED STUDENT AI Hujjati", level=1)
    for para in content.split("\n\n"):
        if para.strip():
            doc.add_paragraph(para.strip())
    doc.save(out_path)


def build_pptx(title: str, content: str, out_path: str):
    prs = Presentation()
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    slide.shapes.title.text = title or "MED STUDENT AI Prezentatsiya"
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = "Talabalar uchun tayyorlangan taqdimot"

    chunks = [c.strip() for c in content.split("\n\n") if c.strip()]
    bullet_layout = prs.slide_layouts[1]
    for idx, chunk in enumerate(chunks[:25], start=1):
        s = prs.slides.add_slide(bullet_layout)
        lines = chunk.splitlines()
        s.shapes.title.text = lines[0][:80] if lines else f"{idx}-slayd"
        body = "\n".join(lines[1:]) if len(lines) > 1 else chunk
        s.placeholders[1].text = body[:900]

    prs.save(out_path)


def build_pdf(title: str, content: str, out_path: str):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Helvetica", size=12)
    safe_title = (title or "MED STUDENT AI").encode("latin-1", "replace").decode("latin-1")
    pdf.cell(0, 10, safe_title, ln=True)
    pdf.ln(4)
    safe_body = content.encode("latin-1", "replace").decode("latin-1")
    pdf.multi_cell(0, 7, safe_body)
    pdf.output(out_path)


@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    kb = ReplyKeyboardMarkup(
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
        reply_markup=kb,
    )


@dp.message(F.web_app_data)
async def handle_webapp_data(message: types.Message):
    wait_msg = await message.answer("So'rov qabul qilindi. AI hujjatni tayyorlamoqda, biroz kuting...")
    try:
        payload = json.loads(message.web_app_data.data)
        topic = payload.get("topic") or payload.get("service") or "Hujjat"
        fmt = payload.get("format", "DOCX").upper()

        text = await asyncio.to_thread(generate_ai_text, payload)

        with tempfile.TemporaryDirectory() as tmpdir:
            if fmt == "PPTX":
                file_path = os.path.join(tmpdir, "tayyor_prezentatsiya.pptx")
                build_pptx(topic, text, file_path)
            elif fmt == "PDF":
                file_path = os.path.join(tmpdir, "tayyor_hujjat.pdf")
                build_pdf(topic, text, file_path)
            else:
                file_path = os.path.join(tmpdir, "tayyor_hujjat.docx")
                build_docx(topic, text, file_path)

            await message.answer_document(
                FSInputFile(file_path),
                caption=f"Tayyor! Mavzu: {topic} ({fmt})",
            )
        await wait_msg.delete()
    except Exception as exc:
        await wait_msg.edit_text(f"Xatolik yuz berdi: {exc}")


async def start_services():
    config = uvicorn.Config(app, host="0.0.0.0", port=int(os.getenv("PORT", "8000")))
    server = uvicorn.Server(config)
    await asyncio.gather(
        server.serve(),
        dp.start_polling(bot),
    )


if __name__ == "__main__":
    asyncio.run(start_services())
