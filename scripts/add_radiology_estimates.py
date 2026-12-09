"""Radiology rows with no bill: fill with the AVERAGE price of the same service (user permission,
9 Dec 2026: "fill with average price ... for radiology services only"). Averages are frozen at the
time of filling and every filled cell is marked as an estimate in its note. Only blank cells.

Run after add_radiology_bills_*:  python scripts/add_radiology_estimates.py <master.xlsx>
"""
import sys
from datetime import datetime

import openpyxl
from openpyxl.comments import Comment

# (sheet, date, name start, amount, basis)
ESTIMATES = [
    ("Oct-2026", "18.10.2026", "Mohamed Abdelgaid", 454.00,
     "average of 17 CT scans on file (406-474)"),
    ("Oct-2026", "22.10.2026", "Sadam Khan", 784.44,
     "average of 48 MRI lumbar scans on file (mostly 782)"),
]


def main(path):
    wb = openpyxl.load_workbook(path)
    for sheet, d, name, amt, basis in ESTIMATES:
        ws = wb[sheet]
        dd = datetime.strptime(d, "%d.%m.%Y")
        start = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "RADIOLOGY DATA - OUT PATIENTS")
        hits = [r for r in range(start, ws.max_row + 1)
                if ws.cell(r, 2).value == dd and str(ws.cell(r, 4).value or "").startswith(name)]
        assert len(hits) == 1, (sheet, d, name, hits)
        c = ws.cell(hits[0], 6)
        if c.value is None:
            c.value = amt
            c.number_format = "#,##0.00"
            c.comment = Comment(f"ESTIMATE - {basis}; filled with average price by user permission "
                                f"(9 Dec 2026). Replace with the real bill when available.", "Claude")
    wb.save(path)
    print("radiology average estimates:", len(ESTIMATES))


if __name__ == "__main__":
    main(sys.argv[1])
