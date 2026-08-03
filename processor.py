import logging
from pathlib import Path
from typing import List, Tuple

from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill, numbers

logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(name)s - %(levelname)s - %(message)s")

class ProcessingError(Exception):
    """Custom exception for processing failures."""

def load_excel(path: str) -> Workbook:
    """Load an Excel workbook.

    Args:
        path: Path to the Excel file.
    Returns:
        An openpyxl Workbook instance.
    Raises:
        ProcessingError: If the workbook cannot be loaded.
    """
    try:
        wb = load_workbook(path, data_only=True)
        logger.info("Workbook loaded from %s", path)
        return wb
    except Exception as exc:
        logger.exception("Failed to load workbook: %s", exc)
        raise ProcessingError(f"Could not load workbook: {exc}")

def detect_faculty_range(ws: Worksheet, faculty_name: str) -> Tuple[int, int]:
    """Detect the first and last row indices of a given faculty in column F.

    Args:
        ws: Worksheet to search.
        faculty_name: The faculty name to locate (exact match).
    Returns:
        A tuple ``(first_row, last_row)`` (1‑based row numbers).
    Raises:
        ProcessingError: If the faculty name is not found.
    """
    first = None
    last = None
    for idx, row in enumerate(ws.iter_rows(min_row=1, max_col=6, values_only=True), start=1):
        if row[5] == faculty_name:
            if first is None:
                first = idx
            last = idx
    if first is None:
        raise ProcessingError(f"Faculty '{faculty_name}' not found in column F.")
    logger.info("Faculty range for '%s': rows %d-%d", faculty_name, first, last)
    return first, last

def build_summary(ws: Worksheet, start_row: int, end_row: int) -> List[Tuple[float, int, float]]:
    """Build the summary of distinct amounts within the faculty range.

    Args:
        ws: Worksheet containing the data.
        start_row: First row (inclusive) of the faculty section.
        end_row: Last row (inclusive) of the faculty section.
    Returns:
        A list of tuples ``(amount, count, total)`` sorted by amount ascending.
    """
    amount_counts: dict[float, int] = {}
    for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=4, max_col=4, values_only=True):
        amount = row[0]
        if amount is None:
            continue
        try:
            amount_val = float(amount)
        except (ValueError, TypeError):
            logger.warning("Non‑numeric amount encountered: %s (row %d)", amount, ws.iter_rows(min_row=start_row, max_row=end_row).__next__().row)
            continue
        amount_counts[amount_val] = amount_counts.get(amount_val, 0) + 1
    sorted_items = sorted(amount_counts.items(), key=lambda x: x[0])
    summary: List[Tuple[float, int, float]] = []
    for amount, count in sorted_items:
        total = amount * count
        summary.append((amount, count, total))
    logger.info("Built summary with %d distinct amounts", len(summary))
    return summary

def _apply_style(cell, bold: bool = False, number_format: str | None = None, alignment: Alignment | None = None, font_size: int = 11):
    cell.font = Font(bold=bold, size=font_size)
    if number_format:
        cell.number_format = number_format
    if alignment:
        cell.alignment = alignment

def create_report_sheet(wb: Workbook, summary: List[Tuple[float, int, float]]) -> Worksheet:
    """Create a formatted "Report" worksheet.

    The function removes any existing "Report" sheet, adds a new one, writes the header,
    fills rows with ``summary`` data, adds a Grand Total row and applies styling.
    """
    if "Report" in wb.sheetnames:
        ws_report = wb["Report"]
        wb.remove(ws_report)
    ws = wb.create_sheet(title="Report")
    ws.sheet_view.rightToLeft = True

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    title_cell = ws.cell(row=1, column=1, value="Report")
    _apply_style(title_cell, bold=True, alignment=Alignment(horizontal="center"))

    headers = ["No.", "Amount", "Count", "Total"]
    header_alignment = Alignment(horizontal="center", vertical="center")
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        _apply_style(cell, bold=True, alignment=header_alignment)
        cell.fill = PatternFill(start_color="FFD3D3D3", fill_type="solid")

    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    data_font_size = 12
    for idx, (amount, count, total) in enumerate(summary, start=1):
        row_num = idx + 2
        # No. column as integer
        no_cell = ws.cell(row=row_num, column=1, value=idx)
        _apply_style(no_cell, number_format="0", font_size=data_font_size)
        amt_cell = ws.cell(row=row_num, column=2, value=amount)
        cnt_cell = ws.cell(row=row_num, column=3, value=count)
        tot_cell = ws.cell(row=row_num, column=4, value=total)
        _apply_style(amt_cell, number_format=numbers.FORMAT_NUMBER_COMMA_SEPARATED2, alignment=Alignment(horizontal="right"), font_size=data_font_size)
        _apply_style(cnt_cell, alignment=Alignment(horizontal="center"), font_size=data_font_size)
        _apply_style(tot_cell, number_format=numbers.FORMAT_NUMBER_COMMA_SEPARATED2, alignment=Alignment(horizontal="right"), font_size=data_font_size)
        for col in range(1, 5):
            ws.cell(row=row_num, column=col).border = thin_border
            # Apply zebra shading: odd rows darker gray, even rows white
            fill_color = "D9D9D9" if (idx % 2 == 1) else "FFFFFFFF"
            ws.cell(row=row_num, column=col).fill = PatternFill(start_color=fill_color, fill_type="solid")

    grand_total_row = len(summary) + 3
    ws.merge_cells(start_row=grand_total_row, start_column=1, end_row=grand_total_row, end_column=3)
    label_cell = ws.cell(row=grand_total_row, column=1, value="Grand Total")
    _apply_style(label_cell, bold=True, alignment=Alignment(horizontal="right"))
    # Apply fill to Grand Total label and total cells
    label_cell.fill = PatternFill(start_color="FFD3D3D3", fill_type="solid")
    grand_total_cell = ws.cell(row=grand_total_row, column=4, value=sum(t for _, _, t in summary))
    _apply_style(grand_total_cell, bold=True, number_format=numbers.FORMAT_NUMBER_COMMA_SEPARATED2, alignment=Alignment(horizontal="right"))
    grand_total_cell.fill = PatternFill(start_color="FFD3D3D3", fill_type="solid")
    for col in range(1, 5):
        ws.cell(row=grand_total_row, column=col).border = thin_border

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 20

    logger.info("Report sheet created with %d rows", len(summary) + 3)
    return ws

def save_report(wb: Workbook, output_path: str) -> None:
    """Save the workbook to the specified path.

    Args:
        wb: Workbook to save.
        output_path: Destination file path.
    """
    try:
        wb.save(output_path)
        logger.info("Workbook saved to %s", output_path)
    except Exception as exc:
        logger.exception("Failed to save workbook: %s", exc)
        raise ProcessingError(f"Could not save workbook: {exc}")
