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
        await status_msg.edit_text("Bu fayldan matn topilmadi.")
        return

    chunk_size = 3800
    await status_msg.delete()
    for start_idx in range(0, len(text), chunk_size):
        await update.message.reply_text(text[start_idx : start_idx + chunk_size])


def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN topilmadi!")
    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.run_polling()


if __name__ == "__main__":
    main()
import os
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from threading import Thread
from pypdf import PdfReader
from pptx import Presentation
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, filters

BOT_TOKEN = os.environ.get("BOT_TOKEN")


class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.send_header("Content-type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(b"Bot is running")

    def log_message(self, format, *args):
        return


def start_health_server():
    port = int(os.environ.get("PORT", "10000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), HealthHandler)
    Thread(target=server.serve_forever, daemon=True).start()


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
        await status_msg.edit_text("Bu fayldan matn topilmadi.")
        return

    chunk_size = 3800
    await status_msg.delete()
    for start_idx in range(0, len(text), chunk_size):
        await update.message.reply_text(text[start_idx : start_idx + chunk_size])


def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN topilmadi!")
    start_health_server()
    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.run_polling()


if __name__ == "__main__":
    main()
import io
import os
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from threading import Thread
from pptx import Presentation
from pptx.util import Inches, Pt
from pypdf import PdfReader
from telegram import InputFile, Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, filters

BOT_TOKEN = os.environ.get("BOT_TOKEN")


class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.send_header("Content-type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(b"Bot is running")

    def log_message(self, format, *args):
        return


def start_health_server():
    port = int(os.environ.get("PORT", "10000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), HealthHandler)
    Thread(target=server.serve_forever, daemon=True).start()


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Salom! Men ikki ishni bajaraman:\n"
        "1) Menga .pdf yoki .pptx fayl yuborsangiz — ichidagi matnni ajratib beraman.\n"
        "2) Menga matn yozsangiz — undan yangi .pptx slayd fayl yasab beraman."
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


def build_pptx_from_text(raw_text: str) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blocks = [b.strip() for b in raw_text.strip().split("\n\n") if b.strip()]
    if not blocks:
        blocks = [line.strip() for line in raw_text.strip().splitlines() if line.strip()]
    if not blocks:
        blocks = ["Bo‘sh matn"]

    blank_layout = prs.slide_layouts[6]

    for idx, block in enumerate(blocks, start=1):
        lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
        first_line = lines[0]
        if len(first_line) <= 80 and len(lines) > 1:
            title_text = first_line
            body_text = "\n".join(lines[1:])
        else:
            title_text = f"Slayd {idx}"
            body_text = "\n".join(lines)

        slide = prs.slides.add_slide(blank_layout)

        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(11.7), Inches(1.0))
        title_tf = title_box.text_frame
        title_tf.word_wrap = True
        title_p = title_tf.paragraphs[0]
        title_p.text = title_text
        title_p.font.size = Pt(28)
        title_p.font.bold = True

        body_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(11.7), Inches(5.0))
        body_tf = body_box.text_frame
        body_tf.word_wrap = True
        body_p = body_tf.paragraphs[0]
        body_p.text = body_text[:1800]
        body_p.font.size = Pt(18)

    output = io.BytesIO()
    prs.save(output)
    output.seek(0)
    return output.read()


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
        await status_msg.edit_text("Bu fayldan matn topilmadi.")
        return

    chunk_size = 3800
    await status_msg.delete()
    for start_idx in range(0, len(text), chunk_size):
        await update.message.reply_text(text[start_idx : start_idx + chunk_size])


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.message or not update.message.text:
        return

    user_text = update.message.text.strip()
    if user_text.startswith("/pptx"):
        user_text = user_text[5:].strip()

    if not user_text:
        await update.message.reply_text("Slayd yasash uchun matn yozib yuboring.")
        return

    wait_msg = await update.message.reply_text("PPTX slayd tayyorlanyapti...")
    pptx_bytes = build_pptx_from_text(user_text)
    await wait_msg.delete()

    await update.message.reply_document(
        document=InputFile(io.BytesIO(pptx_bytes), filename="taqdimot.pptx"),
        caption="Tayyor PPTX fayl!",
    )


def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN topilmadi!")
    start_health_server()
    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    app.run_polling()


if __name__ == "__main__":
    main()
