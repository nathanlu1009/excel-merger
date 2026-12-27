"""Merge every Excel file in a folder into one spreadsheet.

Usage:
    python merge_excel.py INPUT_FOLDER [OUTPUT_FILE]
"""

import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook

SOURCE_COLUMN = "From File"


def find_excel_files(folder, output_file):
    """Return the .xlsx files in a folder, sorted by name."""
    files = []
    for path in sorted(folder.glob("*.xlsx")):
        is_temp_file = path.name.startswith("~$")  # Excel makes these while a file is open
        is_output = path.resolve() == output_file.resolve()
        if not is_temp_file and not is_output:
            files.append(path)
    return files


def is_safe_to_replace(output_file):
    """Only replace a file that this tool made earlier."""
    if not output_file.exists():
        return True
    try:
        workbook = load_workbook(output_file)
        headers = [cell.value for cell in workbook.worksheets[0][1]]
        workbook.close()
    except Exception:
        return False
    return SOURCE_COLUMN in headers


def read_rows(path):
    """Read the first sheet. Return (headers, rows), where each row is a dictionary."""
    workbook = load_workbook(path, data_only=True)
    all_rows = list(workbook.worksheets[0].iter_rows(values_only=True))
    workbook.close()

    if not all_rows:
        return [], []

    headers = [str(cell).strip() if cell is not None else "" for cell in all_rows[0]]

    named = [header for header in headers if header]
    if len(named) != len(set(named)):
        raise ValueError("two columns have the same name")
    if SOURCE_COLUMN in named:
        raise ValueError(f"it already has a '{SOURCE_COLUMN}' column")

    rows = []
    for values in all_rows[1:]:
        if all(value is None for value in values):
            continue  # skip blank rows
        for header, value in zip(headers, values):
            if not header and value is not None:
                raise ValueError("a column has data but no name in row 1")
        rows.append({h: v for h, v in zip(headers, values) if h})
    return named, rows


def merge_files(files):
    """Combine all files. Columns are matched by name, not by position."""
    columns = []
    merged_rows = []
    problems = []

    for path in files:
        try:
            headers, rows = read_rows(path)
        except Exception as error:
            problems.append(f"{path.name}: {error}")
            continue

        for header in headers:
            if header not in columns:
                columns.append(header)
        for row in rows:
            row[SOURCE_COLUMN] = path.name
            merged_rows.append(row)
        print(f"Read {path.name}: {len(rows)} rows")

    return columns + [SOURCE_COLUMN], merged_rows, problems


def save_rows(columns, rows, output_file):
    """Write the merged rows to a new Excel file."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Merged"
    sheet.append(columns)
    for row in rows:
        sheet.append([row.get(column) for column in columns])
    sheet.freeze_panes = "A2"  # keep the header visible while scrolling
    workbook.save(output_file)


def main():
    if len(sys.argv) not in (2, 3):
        print("Usage: python merge_excel.py INPUT_FOLDER [OUTPUT_FILE]")
        return 1

    folder = Path(sys.argv[1])
    output_file = Path(sys.argv[2]) if len(sys.argv) == 3 else Path("merged.xlsx")

    if not folder.is_dir():
        print(f"Error: folder not found: {folder}")
        return 1
    if output_file.suffix.lower() != ".xlsx":
        print("Error: the output file name must end in .xlsx")
        return 1

    if not is_safe_to_replace(output_file):
        print(f"Error: {output_file} already exists and was not made by this tool")
        return 1

    files = find_excel_files(folder, output_file)
    if not files:
        print(f"Error: no .xlsx files found in {folder}")
        return 1

    columns, rows, problems = merge_files(files)

    if problems:
        print("\nNothing was saved. Fix these files and run again:")
        for problem in problems:
            print(f"  - {problem}")
        return 1

    save_rows(columns, rows, output_file)
    print(f"\nDone: {len(rows)} rows from {len(files)} files saved to {output_file}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
