import os
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters,
)

from config import TOKEN, TARGET_FACULTY
from pathlib import Path

import logging
logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(name)s - %(levelname)s - %(message)s")

from processor import (
    load_excel,
    detect_faculty_range,
    build_summary,
    create_report_sheet,
    save_report,
)
from pdf_generator import worksheet_to_pdf

TEMP_FOLDER = "temp"

os.makedirs(TEMP_FOLDER, exist_ok=True)


def convert_xls_to_xlsx(xls_path: str) -> str:
    """Convert an .xls file to .xlsx using xlrd + openpyxl directly.

    This reads every sheet, every row, and every cell from the old-format
    workbook and writes the values into a new .xlsx workbook.  Dates are
    converted properly via xlrd.xldate_as_datetime.

    Args:
        xls_path: Path to the source .xls file.
    Returns:
        Path to the newly created .xlsx file.
    Raises:
        Exception: If the conversion fails for any reason.
    """
    import xlrd
    from openpyxl import Workbook as OpenpyxlWorkbook
    from datetime import datetime

    xls_wb = xlrd.open_workbook(xls_path, formatting_info=False)
    xlsx_wb = OpenpyxlWorkbook()
    # Remove the default sheet created by openpyxl
    xlsx_wb.remove(xlsx_wb.active)

    for sheet_name in xls_wb.sheet_names():
        xls_sheet = xls_wb.sheet_by_name(sheet_name)
        xlsx_sheet = xlsx_wb.create_sheet(title=sheet_name)

        for row_idx in range(xls_sheet.nrows):
            for col_idx in range(xls_sheet.ncols):
                cell = xls_sheet.cell(row_idx, col_idx)
                value = cell.value

                # xlrd cell types: 0=empty, 1=text, 2=number, 3=date, 4=boolean, 5=error, 6=blank
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        value = xlrd.xldate_as_datetime(value, xls_wb.datemode)
                    except Exception:
                        pass  # keep raw value if date conversion fails
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(value)
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    value = None  # drop error cells
                elif cell.ctype == xlrd.XL_CELL_EMPTY:
                    continue  # skip empty cells entirely

                # openpyxl is 1-indexed
                xlsx_sheet.cell(row=row_idx + 1, column=col_idx + 1, value=value)

    converted_path = os.path.join(
        TEMP_FOLDER, f"{Path(xls_path).stem}_converted.xlsx"
    )
    xlsx_wb.save(converted_path)
    logger.info(
        "XLS→XLSX conversion complete: %d sheet(s) written to %s",
        len(xls_wb.sheet_names()),
        converted_path,
    )
    return converted_path

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 أهلاً بك.\n\n"
        "أرسل ملف Excel وسأقوم بمعالجته."
    )


async def receive_file(update: Update, context: ContextTypes.DEFAULT_TYPE):

    document = update.message.document

    if not (
        document.file_name.endswith(".xlsx")
        or document.file_name.endswith(".xls")
    ):
        await update.message.reply_text("❌ الرجاء إرسال ملف Excel فقط.")
        return

    file = await context.bot.get_file(document.file_id)

    save_path = os.path.join(TEMP_FOLDER, document.file_name)

    await file.download_to_drive(save_path)

    await update.message.reply_text(
        f"✅ تم استلام الملف:\n{document.file_name}"
    )

    # Determine if conversion is needed
    file_path_to_process = save_path
    if document.file_name.lower().endswith('.xls'):
        logger.info("Detected .xls file, converting to .xlsx for processing")
        try:
            file_path_to_process = convert_xls_to_xlsx(save_path)
            logger.info("Converted .xls to temporary .xlsx: %s", file_path_to_process)
        except Exception as conv_exc:
            logger.exception("Failed to convert .xls file: %s", conv_exc)
            await update.message.reply_text("❌ لا يمكن تحويل الملف .xls. يرجى التحقق من صحة الملف.")
            return

    # ---------------------------------------------------------------------
    # Process the uploaded Excel file and generate the report & PDF
    # ---------------------------------------------------------------------
    try:
        # Load workbook (now always .xlsx)
        wb = load_excel(file_path_to_process)
        ws = wb.active  # assume data are in the first sheet
        # Find the rows that belong to the target faculty
        first_row, last_row = detect_faculty_range(ws, TARGET_FACULTY)
        # Build summary (Amount, Count, Total)
        summary = build_summary(ws, first_row, last_row)
        # Create the report sheet
        report_ws = create_report_sheet(wb, summary)
        # Save the new workbook
        report_path = Path(TEMP_FOLDER) / f"{Path(save_path).stem}_report.xlsx"
        save_report(wb, str(report_path))
        # Generate PDF from the report sheet
        pdf_path = Path(TEMP_FOLDER) / f"{Path(save_path).stem}_report.pdf"
        worksheet_to_pdf(report_ws, str(pdf_path))
        # Send the generated files back to the user
        await context.bot.send_document(
            chat_id=update.effective_chat.id,
            document=open(report_path, "rb"),
            caption="✅ تم إنشاء تقرير Excel",
        )
        await context.bot.send_document(
            chat_id=update.effective_chat.id,
            document=open(pdf_path, "rb"),
            caption="✅ تم إنشاء تقرير PDF",
        )
    except Exception as exc:
        logger.exception("Processing failed: %s", exc)
        await update.message.reply_text(
            "❌ حدث خطأ أثناء معالجة الملف. يرجى التأكد من أن الملف يحتوي على البيانات المطلوبة."
        )
    finally:
        # Clean up temporary converted file if it was created
        if document.file_name.lower().endswith('.xls') and os.path.exists(file_path_to_process) and file_path_to_process != save_path:
            try:
                os.remove(file_path_to_process)
                logger.info(f"Removed temporary converted file: {file_path_to_process}")
            except Exception as cleanup_exc:
                logger.warning(f"Failed to remove temporary file {file_path_to_process}: {cleanup_exc}")
def main():

    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))

    app.add_handler(
        MessageHandler(
            filters.Document.ALL,
            receive_file,
        )
    )

    print("Bot Started...")

    app.run_polling()


if __name__ == "__main__":
    main()