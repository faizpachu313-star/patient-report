"""Print copy for management: month sheets only (no Summary), same design and data, no cell notes.

Usage: python scripts/export_print.py <master.xlsx> <out.xlsx> <first sheet> <last sheet>
The master workbook is only read.
"""
import sys

import openpyxl
from openpyxl.cell.cell import MergedCell  # noqa: F401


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
    wb.active = 0
    wb.save(out)
    print("print copy:", ", ".join(keep))


if __name__ == "__main__":
    main(*sys.argv[1:5])
