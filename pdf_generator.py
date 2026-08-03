import logging
from pathlib import Path
from typing import List, Tuple

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from arabic_reshaper import reshape
from bidi.algorithm import get_display

logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(name)s - %(levelname)s - %(message)s")

# Register Arabic-supporting font if available
_arabic_font_path = Path(__file__).with_name('arial.ttf')
if _arabic_font_path.is_file():
    pdfmetrics.registerFont(TTFont('Arabic', str(_arabic_font_path)))
else:
    logger.warning('Arabic font file arial.ttf not found; default font will be used for Arabic text.')




def _extract_table_data(ws: Worksheet) -> List[List]:
    """Extract table rows from the given worksheet.

    Returns a list of rows where each row is a list of cell values. Empty trailing rows are ignored.
    """
    data = []
    for row in ws.iter_rows(values_only=True):
        if all(cell is None for cell in row):
            continue
        data.append([cell if cell is not None else "" for cell in row])
    return data


def worksheet_to_pdf(ws: Worksheet, pdf_path: str) -> None:
    """Generate a PDF containing only the report table from ``ws``.

    Args:
        ws: The worksheet that contains the report (usually the sheet named "Report").
        pdf_path: Destination file path for the generated PDF.
    """
    try:
        logger.info("Generating PDF from worksheet %s to %s", ws.title, pdf_path)
        data = _extract_table_data(ws)
        if not data:
            raise ValueError("Worksheet contains no data to export.")
        # Format numeric values for PDF display with commas and two decimal places
        # Apply numeric and Arabic formatting suitable for PDF display
        formatted_data = []
        for row_idx, row in enumerate(data):
            formatted_row = []
            for col_idx, cell in enumerate(row):
                # Reshape Arabic text if needed
                if isinstance(cell, str):
                    try:
                        # Simple heuristic: check for Arabic characters
                        if any('\u0600' <= ch <= '\u06FF' for ch in cell):
                            reshaped = reshape(cell)
                            cell = get_display(reshaped)
                    except Exception:
                        pass
                if isinstance(cell, (int, float)):
                    # Determine formatting based on column (header row assumed at index 0)
                    header = data[0][col_idx] if data else None
                    # If value is a whole number, show without decimals
                    if isinstance(cell, float) and not cell.is_integer():
                        formatted = f"{cell:,.2f}"
                    else:
                        formatted = f"{int(cell):,}"
                    formatted_row.append(formatted)
                else:
                    formatted_row.append(cell)
            formatted_data.append(formatted_row)
        data = formatted_data

        doc = SimpleDocTemplate(pdf_path, pagesize=A4, rightMargin=10*mm, leftMargin=10*mm, topMargin=20*mm, bottomMargin=20*mm)
        styles = getSampleStyleSheet()
        elements = []

        # Optional title row — replace Excel title with "MOKOPA" in PDF
        if isinstance(data[0][0], str) and data[0][0].strip().lower() == "report":
            title = Paragraph("MOKOPA", styles["Title"])  # type: ignore
            elements.append(title)
            data = data[1:]

        # Reverse column order for RTL layout: Total | Count | Amount | No.
        data = [row[::-1] for row in data]

        table = Table(data, repeatRows=1, hAlign='RIGHT')
        # Base table style
        table_style = TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),  # Header background
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
            ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
            ("ALIGN", (0, 1), (0, -1), "CENTER"),  # No. column (now last) centered
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 16),
            ("GRID", (0, 0), (-1, -1), 0.8, colors.grey),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 8),
        ])
        # Apply zebra striping to odd data rows (excluding header row 0 and last row if it is Grand Total)
        total_rows = len(data)
        for r in range(1, total_rows - 1):  # exclude header and potential Grand Total row
            # Detect if this row is a Grand Total row by checking for typical labels
            last_cell = str(data[r][-1]).strip().lower()
            first_cell = str(data[r][0]).strip().lower()
            if "total" in last_cell or "total" in first_cell or "الإجمالي" in last_cell or "الإجمالي" in first_cell:
                continue
            if (r - 1) % 2 == 0:  # odd data row (1st,3rd,... after header)
                table_style.add("BACKGROUND", (0, r), (-1, r), colors.Color(0.85, 0.85, 0.85))  # darker gray D9D9D9 approx
        table.setStyle(table_style)
        elements.append(table)

        doc.build(elements)
        logger.info("PDF successfully generated at %s", pdf_path)
    except Exception as exc:
        logger.exception("Failed to generate PDF: %s", exc)
        raise
