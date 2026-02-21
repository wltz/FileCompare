# FileCompare – compare two spreadsheet files

Finds common rows between two Excel (`.xlsx`) or OpenDocument (`.ods`) files (by key column or full row match).

## One-time setup (required)

Your system uses an “externally managed” Python, so install dependencies in a virtual environment:

```bash
# If you get an error about venv, install it first:
sudo apt install python3.12-venv

# Create the venv and install openpyxl + odfpy:
chmod +x setup_venv.sh
./setup_venv.sh
```

## Run

```bash
chmod +x run.sh
./run.sh file1.xlsx file2.xlsx -k ID
./run.sh file1.ods file2.ods -k Name -o common.ods
```

Or call the venv Python directly:

```bash
.venv/bin/python compare_excel.py file1.xlsx file2.xlsx -k ColumnName
.venv/bin/python compare_excel.py file1.ods file2.ods -k ColumnName -o result.ods
```

- **Input/output:** `.xlsx` (Excel) and `.ods` (LibreOffice/OpenDocument). You can mix them (e.g. file1.xlsx and file2.ods).
- **`-k COLUMN`** – compare by this column (e.g. ID, name).
- **`-o FILE`** – write result to a file (`.xlsx` or `.ods`). If omitted, prints CSV to stdout.
