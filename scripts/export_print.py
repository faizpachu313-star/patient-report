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


REPORT_TITLE = "PATIENT REFERRAL REPORT"
REPORT_SUBTITLE = "Patient Visits and Radiology Referrals"
REPORT_BY = "MUHAMMED FAIZ"


def _merge(ws, r, text, style, height, size=None, color=None, h="center"):
    ws.merge_cells(f"A{r}:F{r}")
    c = ws[f"A{r}"]
    c.value = text
    for col in "ABCDEF":
        style(ws[f"{col}{r}"])
    if size:
        c.font = ds.font(size, True, color)
    c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = height


def _plain(c):
    c.font, c.border = ds.font(12), ds.BORDER


def add_cover(wb, months):
    """First page: report headline, period, prepared by, contents. No counts or amounts."""
    ws = wb.create_sheet("Cover", 0)
    for col, w in ds.COL_WIDTHS.items():
        ws.column_dimensions[col].width = w
    ds.apply_page_setup(ws, print_titles=False)
    ws.oddFooter.center.text = ""
    ws.page_setup.fitToHeight = 1  # cover is always one page
    first, last = months[0], months[-1]
    period = f"{first.strftime('%B %Y')}  -  {last.strftime('%B %Y')}"

    r = 1
    for _ in range(2):
        ws.row_dimensions[r].height = 24
        r += 1
    _merge(ws, r, REPORT_TITLE, ds.style_title, 54, size=26, color=ds.WHITE); r += 1
    _merge(ws, r, REPORT_SUBTITLE.upper(), lambda c: (setattr(c, "fill", ds.fill(ds.HEADER_BLUE)), setattr(c, "border", ds.BORDER)), 36, size=16, color=ds.WHITE); r += 1
    _merge(ws, r, "", ds.style_spacer, ds.ROW_H["spacer"]); r += 1
    ws.row_dimensions[r].height = 18; r += 1
    _merge(ws, r, f"PERIOD :  {period.upper()}", lambda c: (setattr(c, "fill", ds.fill(ds.YELLOW)), setattr(c, "border", ds.BORDER)), 34, size=16, color=ds.NAVY); r += 1
    ws.row_dimensions[r].height = 18; r += 1
    for label, value in (("Patients brought by", REPORT_BY),
                         ("Prepared for", "MANAGEMENT"),
                         ("Report date", date.today())):
        ws.merge_cells(f"A{r}:C{r}"); ws.merge_cells(f"D{r}:F{r}")
        for col in "ABCDEF":
            _plain(ws[f"{col}{r}"])
        ws[f"A{r}"].value = label
        ws[f"A{r}"].font = ds.font(13, True, ds.WHITE)
        for col in "ABC":
            ws[f"{col}{r}"].fill = ds.fill(ds.HEADER_BLUE)
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        v = ws[f"D{r}"]
        v.value = value
        v.font = ds.font(14, True, ds.NAVY)
        v.alignment = Alignment(horizontal="left", vertical="center", indent=2)
        if isinstance(value, date):
            v.number_format = ds.DATE_FMT
        ws.row_dimensions[r].height = 30
        r += 1
    ws.row_dimensions[r].height = 24; r += 1
    _merge(ws, r, "CONTENTS", ds.style_title, ds.ROW_H["title"]); r += 1
    for col, text in zip("ABCDEF", ("Sl No", "Month", "", "Section", "", "")):
        ds.style_header(ws[f"{col}{r}"])
    ws.merge_cells(f"B{r}:C{r}"); ws.merge_cells(f"D{r}:F{r}")
    ws[f"A{r}"].value, ws[f"B{r}"].value, ws[f"D{r}"].value = "Sl No", "Month", "Sections"
    ws.row_dimensions[r].height = ds.ROW_H["header"]; r += 1
    for i, m in enumerate(months, 1):
        ws.merge_cells(f"B{r}:C{r}"); ws.merge_cells(f"D{r}:F{r}")
        for col in "ABCDEF":
            ds.style_data(ws[f"{col}{r}"], "A")
        ws[f"A{r}"].value = i
        ws[f"B{r}"].value = m.strftime("%B %Y")
        ws[f"D{r}"].value = "Patient Visits  |  Radiology Referrals (Out Patients)  |  Bill Amounts (AED)"
        ws.row_dimensions[r].height = ds.ROW_H["data"]
        r += 1
    ws.sheet_view.showGridLines = False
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
