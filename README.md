# Excel Merger

Combines every `.xlsx` file in a folder into one spreadsheet.

- Matches columns by name, even when their order is different
- Adds a `From File` column so each row can be traced back
- Never changes the original files
- Saves nothing if any file has a problem, and tells you which one

## Run it

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python make_sample_data.py
.venv/bin/python merge_excel.py sample_data
```

The result is saved as `merged.xlsx`. A `merged.xlsx` made earlier by this tool is replaced.

## Test it

```bash
.venv/bin/python -m unittest
```

## Limits

- Reads only the first sheet of each file
- Column names must be in row 1 and spelled the same way in every file
- Copies values, not colors or formulas (open and save files with formulas in Excel first)
- Does not read old `.xls` files

Built with help from Claude Code.
