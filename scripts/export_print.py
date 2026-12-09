"""Print copy for management: month sheets only (no Summary), same design and data, no cell notes,
no count rows (bill totals only).

Usage: python scripts/export_print.py <master.xlsx> <out.xlsx> <first sheet> <last sheet>
The master workbook is only read.
"""
import sys

import openpyxl
from openpyxl.cell.cell import MergedCell  # noqa: F401


COUNT_LABELS = ("TOTAL PATIENTS (VISITS)", "COMBINED TOTAL PATIENTS", "Total Referrals Count")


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
    wb.active = 0
    wb.save(out)
    print("print copy:", ", ".join(keep))


if __name__ == "__main__":
    main(*sys.argv[1:5])
