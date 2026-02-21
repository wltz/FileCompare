#!/bin/bash
# Create a virtual environment and install openpyxl.
# Run once:  chmod +x setup_venv.sh && ./setup_venv.sh

set -e
cd "$(dirname "$0")"

if ! python3 -m venv .venv 2>/dev/null; then
    echo "Creating the virtual environment failed."
    echo "Install the venv package first:"
    echo "  sudo apt install python3.12-venv"
    exit 1
fi

.venv/bin/pip install --upgrade pip
.venv/bin/pip install -r requirements.txt
echo "Done. Run the compare script with:  ./run.sh file1.xlsx file2.xlsx -k ColumnName"
echo "Or:  .venv/bin/python compare_excel.py file1.xlsx file2.xlsx -k ColumnName"
