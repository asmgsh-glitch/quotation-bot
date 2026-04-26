import os
import re
import logging
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, ContextTypes, filters

from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN")
VAT_RATE = 0.15
OUTPUT_DIR = Path("outputs")
OUTPUT_DIR.mkdir(exist_ok=True)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


def set_cell_text(cell, text, bold=False, size=10, align="center"):
    cell.text = ""
    p = cell.paragraphs[0]
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # RTL paragraph for Arabic tables
    p_pr = p._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    p_pr.append(bidi)

    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def parse_request(text: str):
    """
    Expected format:
    اسم القطاع: رويال
    سعر المتر: 420
    المقاسات:
    2.42 * 1.00
    2.66 * 2.47
    """

    sector_match = re.search(r"(?:اسم\s*القطاع|القطاع|name)\s*[:：]?\s*(.+)", text, re.IGNORECASE)
    price_match = re.search(r"(?:سعر\s*المتر|السعر|price)\s*[:：]?\s*([0-9]+(?:\.[0-9]+)?)", text, re.IGNORECASE)

    sector = sector_match.group(1).strip() if sector_match else "عرض سعر"
    meter_price = float(price_match.group(1)) if price_match else None

    dimensions = []
    # Supports: 2.42 * 1.00, 2.42 x 1.00, 2.42 × 1.00, 2.42م*1.00م
    pattern = re.compile(r"([0-9]+(?:\.[0-9]+)?)\s*م?\s*[\*xX×]\s*([0-9]+(?:\.[0-9]+)?)\s*م?")
    for w, h in pattern.findall(text):
        dimensions.append((float(w), float(h)))

    if meter_price is None:
        raise ValueError("ما لقيت سعر المتر. اكتب مثل: سعر المتر: 420")
    if not dimensions:
        raise ValueError("ما لقيت مقاسات. اكتب مثل: 2.42 * 1.00")

    return sector, meter_price, dimensions


def create_quote_docx(sector: str, meter_price: float, dimensions):
    doc = Document()

    section = doc.sections[0]
    section.top_margin = Pt(36)
    section.bottom_margin = Pt(36)
    section.left_margin = Pt(36)
    section.right_margin = Pt(36)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run(f"عرض سعر قطاع {sector}")
    r.bold = True
    r.font.size = Pt(18)

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    meta.add_run(f"التاريخ: {datetime.now().strftime('%Y/%m/%d')}\n")
    meta.add_run(f"سعر المتر: {meter_price:,.2f} ريال\n")
    meta.add_run("السلام عليكم ورحمة الله وبركاته،\nيسرنا تقديم عرض السعر حسب المقاسات التالية:")

    headers = ["الرقم", "المقاس التصنيعي", "المساحة م2", "سعر المتر", "الإجمالي غير شامل الضريبة"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    for i, h in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], h, bold=True, size=10)

    subtotal = 0
    for idx, (w, h) in enumerate(dimensions, start=1):
        area = round(w * h, 2)
        total = round(area * meter_price, 2)
        subtotal += total

        cells = table.add_row().cells
        row_data = [
            idx,
            f"{w:.2f} م × {h:.2f} م",
            f"{area:.2f}",
            f"{meter_price:,.2f}",
            f"{total:,.2f}",
        ]
        for cell, value in zip(cells, row_data):
            set_cell_text(cell, value, size=10)

    vat = round(subtotal * VAT_RATE, 2)
    grand = round(subtotal + vat, 2)

    doc.add_paragraph("")
    summary = doc.add_table(rows=3, cols=2)
    summary.style = "Table Grid"
    summary.alignment = WD_TABLE_ALIGNMENT.RIGHT
    summary_rows = [
        ("الإجمالي قبل الضريبة", f"{subtotal:,.2f} ريال"),
        ("ضريبة القيمة المضافة 15%", f"{vat:,.2f} ريال"),
        ("الإجمالي شامل الضريبة", f"{grand:,.2f} ريال"),
    ]

    for r_i, (label, value) in enumerate(summary_rows):
        set_cell_text(summary.rows[r_i].cells[0], label, bold=True, align="right")
        set_cell_text(summary.rows[r_i].cells[1], value, bold=True, align="center")

    terms = doc.add_paragraph()
    terms.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    terms.add_run("\nملاحظات:\n").bold = True
    terms.add_run("- الأسعار غير شاملة أي أعمال إضافية غير مذكورة.\n")
    terms.add_run("- يتم تعديل السعر عند اختلاف المقاسات الفعلية في الموقع.\n")
    terms.add_run("- صلاحية العرض أسبوع واحد من تاريخ الإصدار.\n")

    safe_sector = re.sub(r"[^\w\u0600-\u06FF]+", "_", sector).strip("_")
    output = OUTPUT_DIR / f"عرض_سعر_{safe_sector}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(output)
    return output


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    example = """ارسل لي العرض بهذا الشكل:

اسم القطاع: رويال
سعر المتر: 420
المقاسات:
2.42 * 1.00
2.42 * 1.00
2.66 * 2.47
2.64 * 2.50

وأنا أرجع لك ملف Word جاهز."""
    await update.message.reply_text(example)


async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        sector, price, dims = parse_request(update.message.text)
        file_path = create_quote_docx(sector, price, dims)
        await update.message.reply_document(
            document=open(file_path, "rb"),
            filename=file_path.name,
            caption=f"تم تجهيز عرض سعر {sector} بسعر متر {price:,.2f} ريال."
        )
    except Exception as e:
        await update.message.reply_text(f"فيه خطأ: {e}\n\nاكتب /start وشوف المثال.")


def main():
    if not BOT_TOKEN:
        raise RuntimeError("حط BOT_TOKEN داخل ملف .env")
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    app.run_polling()


if __name__ == "__main__":
    main()