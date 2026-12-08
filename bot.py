python-telegram-bot
import os
import tempfile
from pypdf import PdfReader
from pptx import Presentation
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, filters

BOT_TOKEN = os.environ.get("BOT_TOKEN")


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Salom! Menga PDF yoki PPTX slayd fayl yuboring — ichidagi matnni ajratib beraman."
    )


def extract_pdf_text(path: str) -> str:
    reader = PdfReader(path)
    parts = []
    for i, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        if txt:
            parts.append(f"--- PDF {i}-bet ---\n{txt}")
    return "\n\n".join(parts)


def extract_pptx_text(path: str) -> str:
    prs = Presentation(path)
    parts = []
    for i, slide in enumerate(prs.slides, start=1):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                texts.append(shape.text_frame.text.strip())
        if texts:
            parts.append(f"--- Slayd {i} ---\n" + "\n".join(texts))
    return "\n\n".join(parts)


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if not doc:
        return

    file_name = (doc.file_name or "").lower()
    if not (file_name.endswith(".pdf") or file_name.endswith(".pptx")):
        await update.message.reply_text("Faqat .pdf yoki .pptx fayl yuboring.")
        return

    status_msg = await update.message.reply_text("Fayl o‘qilyapti...")

    with tempfile.TemporaryDirectory() as tmpdir:
        suffix = ".pdf" if file_name.endswith(".pdf") else ".pptx"
        local_path = os.path.join(tmpdir, f"file{suffix}")
        tg_file = await doc.get_file()
        await tg_file.download_to_drive(local_path)

        text = extract_pdf_text(local_path) if suffix == ".pdf" else extract_pptx_text(local_path)

    if not text:
        await status_msg.edit_text("Bu fayldan matn topilmadi (ehtimol skanerlangan rasm yoki bo‘sh slayd).")
        return

    # Telegram xabar uzunligi chegarasi (4096 belgi) bo‘yicha bo‘lib yuborish
    chunk_size = 3800
    await status_msg.delete()
    for start_idx in range(0, len(text), chunk_size):
        await update.message.reply_text(text[start_idx : start_idx + chunk_size])


def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN muhit o‘zgaruvchisi topilmadi!")
    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.run_polling()


if __name__ == "__main__":
    main()
