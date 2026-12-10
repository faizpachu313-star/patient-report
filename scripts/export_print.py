"""Print copy for management: month sheets only (no Summary), same design and data, no cell notes,
no count rows (bill totals only).

Usage: python scripts/export_print.py <master.xlsx> <out.xlsx> <first sheet> <last sheet>
The master workbook is only read.
"""
import sys

import os
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, PatternFill

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import design_system as ds  # noqa: E402
from openpyxl.cell.cell import MergedCell  # noqa: F401


COUNT_LABELS = ("TOTAL PATIENTS (VISITS)", "COMBINED TOTAL PATIENTS", "Total Referrals Count")


REPORT_TITLE = "MARKETING & BUSINESS DEVELOPMENT DATA"
REPORT_SUBTITLE = "ONE YEAR PATIENT REPORT"
# Owner block, as written on the user's own proposal cover (10 Dec 2026).
OWNER_NAME = "Muhammed Faize K R"
OWNER_TITLE = "Marketing and Business Development Department"
# Fill these once the user gives the exact hospital name and logo file (never guessed).
# The logo lockup already carries the name "Truelife Speciality Hospital" (user, 10 Dec 2026),
# so the separate name line stays empty to avoid printing the name twice.
HOSPITAL_NAME = ""
HOSPITAL_LOGO = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "truelife_logo.png")


def _bar(ws, r, text, rgb, size, color, height):
    ws.merge_cells(f"A{r}:F{r}")
    for col in "ABCDEF":
        c = ws[f"{col}{r}"]
        c.fill = ds.fill(rgb)
    c = ws[f"A{r}"]
    c.value = text
    c.font = ds.font(size, True, color)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = height


def add_cover(wb, months):
    """First page: hospital logo + name, report headline and years only."""
    ws = wb.create_sheet("Cover", 0)
    for col, w in ds.COL_WIDTHS.items():
        ws.column_dimensions[col].width = w
    ds.apply_page_setup(ws, print_titles=False)
    ws.oddFooter.center.text = ""
    ws.page_setup.fitToHeight = 1
    ws.print_options.verticalCentered = True
    ws.sheet_view.showGridLines = False

    r = 1
    if HOSPITAL_LOGO:
        from openpyxl.drawing.image import Image
        img = Image(HOSPITAL_LOGO)
        scale = 140 / img.height
        img.height, img.width = 140, int(img.width * scale)
        # centre the logo over the page width (column widths in px ~ 7 * chars)
        total_px = sum(w * 7 + 5 for w in ds.COL_WIDTHS.values())
        from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.utils.units import pixels_to_EMU
        off = int((total_px - img.width) / 2)
        img.anchor = OneCellAnchor(_from=AnchorMarker(col=0, row=0, colOff=pixels_to_EMU(off)),
                                   ext=XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height)))
        ws.add_image(img)
        for _ in range(9):
            ws.row_dimensions[r].height = 18
            r += 1
    if HOSPITAL_NAME:
        _bar(ws, r, HOSPITAL_NAME.upper(), ds.WHITE, 24, ds.NAVY, 48); r += 1
        ws.row_dimensions[r].height = 24; r += 1
    _bar(ws, r, REPORT_TITLE, ds.NAVY, 30, ds.WHITE, 66); r += 1
    _bar(ws, r, REPORT_SUBTITLE, ds.HEADER_BLUE, 16, ds.WHITE, 32); r += 1
    _bar(ws, r, "", ds.TEAL, 1, ds.WHITE, ds.ROW_H["spacer"]); r += 1
    first, last = months[0], months[-1]
    years = f"{first.strftime('%B %Y')}  -  {last.strftime('%B %Y')}".upper()
    _bar(ws, r, years, ds.YELLOW, 20, ds.NAVY, 46); r += 1
    ws.row_dimensions[r].height = 40; r += 1
    _bar(ws, r, "Prepared by", ds.WHITE, 12, "FF595959", 20); r += 1
    _bar(ws, r, OWNER_NAME, ds.WHITE, 18, ds.NAVY, 30); r += 1
    _bar(ws, r, OWNER_TITLE, ds.WHITE, 13, ds.HEADER_BLUE, 22)
    ws[f"A{r}"].font = ds.font(13, False, ds.HEADER_BLUE)
    return ws


def main(master, out, first, last):
    wb = openpyxl.load_workbook(master)
    names = wb.sheetnames
    keep = names[names.index(first):names.index(last) + 1]
    for n in names:
        if n not in keep:
            wb.remove(wb[n])
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.comment is not None:
                    c.comment = None
                if getattr(c, "hyperlink", None) is not None:
                    c.hyperlink = None
        # Management print shows bill totals only: hide the count rows (formulas stay intact).
        hidden = 0
        for r in range(1, ws.max_row + 1):
            a = str(ws.cell(r, 1).value or "")
            d = str(ws.cell(r, 4).value or "")
            if a.startswith(COUNT_LABELS) or d.startswith(COUNT_LABELS):
                ws.row_dimensions[r].hidden = True
                hidden += 1
        assert hidden == 3, (ws.title, hidden)
    from datetime import datetime
    add_cover(wb, [datetime.strptime(n, "%b-%Y") for n in keep])
    wb.active = 0
    wb.save(out)
    print("print copy:", ", ".join(keep))


if __name__ == "__main__":
    main(*sys.argv[1:5])
