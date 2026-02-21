#!/bin/bash
# Run the Excel compare script using the project's virtual environment.
# Usage: ./run.sh file1.xlsx file2.xlsx -k ColumnName
#        ./run.sh file1.xlsx file2.xlsx -o common.xlsx

cd "$(dirname "$0")"
if [[ ! -d .venv ]]; then
    echo "Virtual environment not found. Run first:  ./setup_venv.sh"
    exit 1
fi
exec .venv/bin/python compare_excel.py "$@"
