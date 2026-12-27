"""Run with: python -m unittest"""

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from merge_excel import find_excel_files, is_safe_to_replace, merge_files, save_rows


def make_file(path, rows):
    workbook = Workbook()
    for row in rows:
        workbook.active.append(row)
    workbook.save(path)


class MergeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def test_columns_are_matched_by_name(self):
        make_file(self.folder / "a.xlsx", [["Item", "Amount"], ["Tea", 5]])
        make_file(self.folder / "b.xlsx", [["Amount", "Item", "Note"], [7, "Milk", "New"]])
        output = self.folder / "merged.xlsx"

        columns, rows, problems = merge_files(find_excel_files(self.folder, output))
        save_rows(columns, rows, output)

        saved = list(load_workbook(output).active.iter_rows(values_only=True))
        self.assertEqual(problems, [])
        self.assertEqual(saved, [
            ("Item", "Amount", "Note", "From File"),
            ("Tea", 5, None, "a.xlsx"),
            ("Milk", 7, "New", "b.xlsx"),
        ])

    def test_blank_rows_are_skipped_but_zero_is_kept(self):
        make_file(self.folder / "a.xlsx", [["Item", "Amount"], [None, None], ["Tea", 0]])
        _, rows, _ = merge_files([self.folder / "a.xlsx"])
        self.assertEqual([row["Amount"] for row in rows], [0])

    def test_old_output_and_temp_files_are_ignored(self):
        for name in ("a.xlsx", "merged.xlsx", "~$a.xlsx"):
            make_file(self.folder / name, [["Item"], ["Tea"]])
        files = find_excel_files(self.folder, self.folder / "merged.xlsx")
        self.assertEqual([path.name for path in files], ["a.xlsx"])

    def test_original_data_is_never_replaced(self):
        original = self.folder / "a.xlsx"
        make_file(original, [["Item"], ["Tea"]])
        self.assertFalse(is_safe_to_replace(original))

    def test_bad_files_are_reported(self):
        (self.folder / "broken.xlsx").write_text("not an Excel file")
        make_file(self.folder / "same.xlsx", [["Item", "Item"], ["Tea", "Milk"]])
        make_file(self.folder / "unnamed.xlsx", [["Item", None], ["Tea", 5]])
        _, _, problems = merge_files(sorted(self.folder.glob("*.xlsx")))
        self.assertEqual(len(problems), 3)


if __name__ == "__main__":
    unittest.main()
