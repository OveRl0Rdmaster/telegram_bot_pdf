import asyncio
import logging
import os
import uuid
import pythoncom

from aiogram import Bot, Dispatcher, F
from aiogram.types import (
    Message,
    CallbackQuery,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    FSInputFile
)
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import StatesGroup, State
from aiogram.fsm.storage.memory import MemoryStorage

from docx2pdf import convert as docx2pdf_convert
from pdf2docx import Converter
import win32com.client

# ===== CONFIG =====
BOT_TOKEN = "8787414467:AAGVirRAVGUldu1hDVEhmkx5fPTOwPMXJNo"

logging.basicConfig(level=logging.INFO)

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher(storage=MemoryStorage())

# ===== FSM =====
class ConvertState(StatesGroup):
    choosing = State()
    waiting_file = State()

# ===== MENU =====
def main_menu():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📄 Word → PDF", callback_data="word_pdf")],
        [InlineKeyboardButton(text="📑 PDF → Word", callback_data="pdf_word")],
        [InlineKeyboardButton(text="📊 PPT → PDF", callback_data="ppt_pdf")]
    ])

# ===== PPT → PDF FIXED =====
def ppt_to_pdf(input_path, output_path):
    pythoncom.CoInitialize()  # 🔥 stability fix

    powerpoint = win32com.client.Dispatch("PowerPoint.Application")

    try:
        presentation = powerpoint.Presentations.Open(
            os.path.abspath(input_path),
            WithWindow=False
        )

        presentation.SaveAs(os.path.abspath(output_path), 32)
        presentation.Close()

    finally:
        powerpoint.Quit()

# ===== START =====
@dp.message(CommandStart())
async def start(message: Message, state: FSMContext):
    await state.set_state(ConvertState.choosing)
    await message.answer("👇 Amalni tanla:", reply_markup=main_menu())

# ===== MODE =====
@dp.callback_query(F.data.in_(["word_pdf", "pdf_word", "ppt_pdf"]))
async def choose_mode(callback: CallbackQuery, state: FSMContext):
    await state.update_data(mode=callback.data)
    await state.set_state(ConvertState.waiting_file)

    await callback.message.edit_text("📤 Fayl yubor...")
    await callback.answer()

# ===== FILE HANDLER =====
@dp.message(ConvertState.waiting_file, F.document)
async def handle_file(message: Message, state: FSMContext):
    data = await state.get_data()
    mode = data.get("mode")

    if message.document.file_size > 50 * 1024 * 1024:
        await message.answer("❌ Max 50MB")
        return

    loading = await message.answer("⏳ Sabr...")

    ext = message.document.file_name.split('.')[-1] if message.document.file_name else "tmp"

    input_path = f"temp_{uuid.uuid4()}.{ext}"
    output_path = ""

    try:
        # download file
        await message.bot.download(message.document, destination=input_path)

        # ===== WORD → PDF =====
        if mode == "word_pdf":
            if not input_path.endswith(".docx"):
                raise Exception("Faqat .docx file yubor")

            output_path = input_path.replace(".docx", ".pdf")
            docx2pdf_convert(input_path, output_path)

        # ===== PDF → WORD =====
        elif mode == "pdf_word":
            if not input_path.endswith(".pdf"):
                raise Exception("Faqat .pdf file yubor")

            output_path = input_path.replace(".pdf", ".docx")
            cv = Converter(input_path)
            cv.convert(output_path)
            cv.close()

        # ===== PPT → PDF (FIXED) =====
        elif mode == "ppt_pdf":
            if not input_path.endswith(".pptx"):
                raise Exception("Faqat .pptx file yubor")

            output_path = os.path.splitext(input_path)[0] + ".pdf"

            ppt_to_pdf(input_path, output_path)

            if not os.path.exists(output_path):
                raise Exception("PDF yaratilmadi")

        # ===== SEND RESULT =====
        await message.answer_document(
            document=FSInputFile(output_path),
            caption="✅ Tayyor!"
        )

        await loading.delete()

    except Exception as e:
        await loading.edit_text(f"❌ Xatolik:\n{e}")

    finally:
        # cleanup
        if os.path.exists(input_path):
            os.remove(input_path)
        if output_path and os.path.exists(output_path):
            os.remove(output_path)

# ===== FALLBACK =====
@dp.message()
async def fallback(message: Message):
    await message.answer("❗ /start ni bosib qayta urin")

# ===== MAIN =====
async def main():
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())