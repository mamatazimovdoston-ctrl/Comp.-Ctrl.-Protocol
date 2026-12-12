"""Print a single staff report with its Excel formatting and recalculated values."""

import logging
import subprocess
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

import fitz
from PIL import Image
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import ColBreak, RowBreak

from config import SOFFICE

LOG = logging.getLogger(__name__)
LAST_REPORT_ROW = (12, 9, 10, 10, 10, 10, 12, 44)


def prepare_print(book, sheet, report):
    sheet.sheet_state = "visible"
    book.active = sheet
    for other in book:
        if other is not sheet:
            other.sheet_state = "hidden"
            other.print_area = None
    last_row = sheet.max_row if report is None else LAST_REPORT_ROW[report]
    last_col = max(cell.column for row in sheet.iter_rows(max_row=last_row, min_row=3 if report is not None else 1)
                   for cell in row if cell.value is not None)
    if report in (0, 1):
        last_col = max(last_col, max(region.max_col for region in sheet.merged_cells.ranges
                                     if region.min_row == last_row))
    if report is not None:
        title_range = next((region for region in sheet.merged_cells.ranges if region.min_row == 1), None)
        if title_range:
            sheet.unmerge_cells(str(title_range))
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        sheet["A1"] = sheet.title
        sheet["A1"].data_type = "s"
        sheet["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.row_dimensions[1].height = 34
    else:
        line = Side(style="thin", color="808080")
        for row in sheet.iter_rows():
            for cell in row:
                cell.border = Border(left=line, right=line, top=line, bottom=line)
    sheet.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
    sheet.print_title_rows = None
    sheet.print_title_cols = None
    sheet.row_breaks = RowBreak()
    sheet.col_breaks = ColBreak()
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.scale = None
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1 if report is not None else 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.print_options.gridLines = False


def render_report(workbook, *, single_page=True):
    with TemporaryDirectory(prefix="staff-report-") as directory:
        folder = Path(directory)
        source = folder / "report.xlsx"
        source.write_bytes(workbook)
        result = subprocess.run(
            [SOFFICE, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless",
             "--convert-to", "pdf:calc_pdf_Export", "--outdir", str(folder), str(source)],
            capture_output=True, timeout=90,
        )
        pdf = source.with_suffix(".pdf")
        if result.returncode or not pdf.exists():
            LOG.warning("Calc report conversion failed: %s", result.stderr.decode(errors="replace").strip())
            raise RuntimeError("Calc did not produce a report PDF")
        with fitz.open(pdf) as doc:
            if not len(doc) or (single_page and len(doc) != 1):
                raise RuntimeError("Unexpected number of pages in report PDF")
            for page in doc:
                content = fitz.Rect()
                for kind, area in page.get_bboxlog():
                    if kind != "ignore-text":
                        content |= fitz.Rect(area)
                if not content.is_empty:
                    content = fitz.Rect(content.x0 - 4, content.y0 - 4, content.x1 + 4, content.y1 + 4) & page.rect
                    page.set_cropbox(content)
            width = max(page.rect.width for page in doc)
            height = sum(page.rect.height for page in doc)
            scale = min(5, 6400 / width, 20000 / height, (24_000_000 / (width * height)) ** 0.5)
            matrix = fitz.Matrix(scale, scale)
            size = [page.rect.transform(matrix).irect for page in doc]
            full = Image.new("RGB", (max(rect.width for rect in size), sum(rect.height for rect in size)), "white")
            y = 0
            for page in doc:
                pixmap = page.get_pixmap(matrix=matrix, alpha=False)
                image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
                full.paste(image, (0, y))
                y += image.height
            png = BytesIO()
            full.save(png, "PNG")
            full.thumbnail((2400, 2400), Image.Resampling.LANCZOS)
            preview = Image.new("RGB", (max(full.width, (full.height + 18) // 19),
                                        max(full.height, (full.width + 18) // 19)), "white")
            preview.paste(full, ((preview.width - full.width) // 2, (preview.height - full.height) // 2))
            photo = BytesIO()
            preview.save(photo, "JPEG", quality=90)
            return png.getvalue(), doc.tobytes(garbage=3, deflate=True), photo.getvalue()
