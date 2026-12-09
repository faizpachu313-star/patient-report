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


# Physio-only visits with no bill (user permission, 9 Dec 2026: "also average for physio"):
# average of 24 billed physio-only visits on file (111-270) = 158.67. Part B only for now.
PHYSIO_ESTIMATES = [
    ("Jul-2026", "01.07.2026", "Tawoor Khan", 158.67),
    ("Jul-2026", "04.07.2026", "Tawoor Khan", 158.67),
]


def fill_physio(wb):
    for sheet, d, name, amt in PHYSIO_ESTIMATES:
        ws = wb[sheet]
        dd = datetime.strptime(d, "%d.%m.%Y")
        end = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "RADIOLOGY DATA - OUT PATIENTS")
        hits = [r for r in range(4, end) if ws.cell(r, 2).value == dd and str(ws.cell(r, 4).value or "").startswith(name)]
        assert len(hits) == 1, (sheet, d, name, hits)
        assert "physio" in str(ws.cell(hits[0], 5).value).lower()
        c = ws.cell(hits[0], 6)
        if c.value is None:
            c.value = amt
            c.number_format = "#,##0.00"
            c.comment = Comment("ESTIMATE - average of 24 billed physio-only visits on file (111-270); filled "
                                "with average price by user permission (9 Dec 2026). Replace with the real "
                                "bill when available.", "Claude")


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
    fill_physio(wb)
    wb.save(path)
    print("average estimates: radiology", len(ESTIMATES), "| physio", len(PHYSIO_ESTIMATES))


if __name__ == "__main__":
    main(sys.argv[1])
