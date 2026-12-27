"""Create three small, made-up sales files to practice with."""

from datetime import date
from pathlib import Path

from openpyxl import Workbook

SAMPLES = {
    "january.xlsx": [
        ["Date", "Item", "Amount"],
        [date(2027, 1, 5), "Milk Tea", 5.5],
        [date(2027, 1, 6), "Green Tea", 4.0],
    ],
    # Same columns in a different order
    "february.xlsx": [
        ["Item", "Amount", "Date"],
        ["Milk Tea", 5.5, date(2027, 2, 3)],
        ["Taro Tea", 6.0, date(2027, 2, 9)],
    ],
    # One extra column
    "march.xlsx": [
        ["Date", "Item", "Amount", "Note"],
        [date(2027, 3, 1), "Black Tea", 4.5, "Student discount"],
    ],
}

folder = Path("sample_data")
folder.mkdir(exist_ok=True)

for name, rows in SAMPLES.items():
    workbook = Workbook()
    for row in rows:
        workbook.active.append(row)
    workbook.save(folder / name)

print(f"Created {len(SAMPLES)} files in {folder}")
