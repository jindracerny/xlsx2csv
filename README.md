# Xlsx2Csv

Simple utilities to extract exactly two specified columns from the first sheet of an Excel workbook,
clean their contents (remove `|` and `*`), drop rows where either column is empty/blank, remove rows
with non-unique values in either column, and save the result as a CSV with a matching filename.

There is:
- `xlsx_csv_convert.py` — CLI script to process a single .xlsx file and write a .csv.
- `gui_excel_processor.py` — small Tkinter GUI which can call the CLI converter or save a processed file.

Features
- Requires exactly two column names to be specified.
- Removes only `|` and `*` characters from string cells.
- Drops rows where either of the two columns is empty/blank.
- Removes any rows containing values that are not unique within their column.
- Saves output as CSV (same base filename unless an explicit output path is provided).

Prerequisites
- Python 3.8+ recommended

Dependencies
- pandas
- openpyxl
- tkinter (usually included with standard Python builds on Windows and macOS)

Install dependencies
```bash
pip install pandas openpyxl
```
(If your Python build does not include tkinter, install it via your system package manager.)

Usage — CLI
```bash
# Basic usage: specify input file and exactly two column names
python xlsx_csv_convert.py -f "data.xlsx" -c "ColumnA" "ColumnB"

# Optionally, when calling the module programmatically, provide an output path:
python -c "import xlsx_csv_convert as m; m.process('data.xlsx', ['Col1','Col2'], 'out.csv')"
```

Usage — GUI
```bash
python gui_excel_processor.py
```
- Use the file selector to pick an `.xlsx` file, enter both column names, and click "Process and Save..." to choose an output path.
- If `xlsx_csv_convert.py` is importable, the GUI will prefer to save a `.csv` using the converter; otherwise it falls back to saving an `.xlsx`.

Notes and constraints
- Exactly two distinct column names are required; the script will raise an error otherwise.
- Column names must match the sheet header exactly (case-sensitive).
- Output CSV is written without an index column.
- The CLI prints basic diagnostic info (loaded columns, shape, removed rows).
- Duplicate column names in the Excel sheet are not a problem: pandas will disambiguate them by appending suffixes like `.1`, `.2`, etc. For example, if the sheet contains two columns both named `Name`, they will appear as `Name` and `Name.1` (and a third as `Name.2` and so on); you can select the specific column using that suffixed name.
