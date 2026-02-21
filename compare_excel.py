#!/usr/bin/env python3
"""
Compare two Excel (.xlsx) or OpenDocument (.ods) files and find common items.

Common items can be found by:
- A key column (e.g. ID, name): rows with the same key in both files
- Full row match: rows that are identical in both files

Requires: openpyxl (for .xlsx), odfpy (for .ods)
"""

import argparse
import csv
import re
import sys
import unicodedata
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    openpyxl = None
else:
    openpyxl = True

try:
    from odf.opendocument import load as odf_load
    from odf.table import Table, TableRow, TableCell
    from odf.text import P
except ImportError:
    odfpy = None
else:
    odfpy = True

if not openpyxl and not odfpy:
    print(
        "This script needs at least one of: openpyxl (.xlsx), odfpy (.ods).\n"
        "Install with:  pip install openpyxl odfpy",
        file=sys.stderr,
    )
    sys.exit(1)


def _ods_cell_value(cell):
    """Extract value from an odfpy TableCell (number or string)."""
    OFFICENS = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    # 1) office:value for numbers/boolean
    val = cell.getAttrNS(OFFICENS, "value")
    if val is not None:
        return str(val)
    # 2) Use teletype.extractText to get all text (handles text:p, text:span, etc.)
    try:
        from odf.teletype import extractText
        text = extractText(cell).strip()
        if text:
            return text
    except Exception:
        pass
    # 3) Fallback: text in <text:p> children
    paras = cell.getElementsByType(P)
    if paras:
        parts = []
        for p in paras:
            text = "".join(
                n.data for n in p.childNodes if getattr(n, "data", None)
            )
            parts.append(text)
        return " ".join(parts).strip()
    return ""


def load_xlsx(path: Path):
    """Load first sheet of an .xlsx file. Returns (headers, rows)."""
    if not openpyxl:
        raise RuntimeError("Reading .xlsx requires openpyxl. Install: pip install openpyxl")
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return [], []
    headers = [str(h) if h is not None else "" for h in rows[0]]
    data_rows = [list(r) for r in rows[1:]]
    return headers, data_rows


def load_ods(path: Path):
    """Load first sheet of an .ods file. Returns (headers, rows)."""
    if not odfpy:
        raise RuntimeError("Reading .ods requires odfpy. Install: pip install odfpy")
    doc = odf_load(str(path))
    tables = doc.body.getElementsByType(Table)
    if not tables:
        return [], []
    table = tables[0]
    all_rows = table.getElementsByType(TableRow)
    if not all_rows:
        return [], []
    rows = []
    for row_el in all_rows:
        cells = row_el.getElementsByType(TableCell)
        row = [_ods_cell_value(c) for c in cells]
        rows.append(row)
    if not rows:
        return [], []
    headers = [str(h) for h in rows[0]]
    data_rows = rows[1:]
    return headers, data_rows


def load_sheet(path: str):
    """Load first sheet of an Excel (.xlsx) or ODS (.ods) file. Returns (headers, rows)."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    suf = path.suffix.lower()
    if suf == ".xlsx":
        return load_xlsx(path)
    if suf == ".ods":
        return load_ods(path)
    raise ValueError(
        f"Unsupported format: {path.suffix}. Use .xlsx or .ods"
    )


def count_items_in_file(path: str, no_header: bool = True) -> int:
    """
    Return the number of non-empty items in the first column of the file.
    Counts all rows (including the first) by default, so "65 items" = 65 rows.
    Set no_header=False to exclude the first row (treat it as header).
    """
    headers, rows = load_sheet(path)
    if not headers:
        return 0
    # First column only; include first row in count by default
    items = [_cell_str(row[0]) for row in rows if len(row) > 0]
    if no_header:
        items = [_cell_str(headers[0])] + items
    return sum(1 for x in items if x)


def _cell_str(val):
    """Normalize a cell value to a string for display/output."""
    if val is None:
        return ""
    s = str(val).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def _normalize_key(val):
    """Normalize for comparison: Unicode NFKC + strip + collapse whitespace."""
    s = _cell_str(val)
    return unicodedata.normalize("NFKC", s)


def find_common_single_column(headers1, rows1, headers2, rows2, include_first_row=False):
    """
    Both files have one column. Return items that appear in both files.
    Uses normalized comparison (Unicode NFKC, collapsed whitespace). Ignores empty cells.
    Returns (headers, rows) with rows = [[item], [item], ...] in order of file1.
    """
    if include_first_row and len(headers1) > 0 and len(headers2) > 0:
        raw1 = [_cell_str(headers1[0])] + [_cell_str(row[0]) for row in rows1 if len(row) > 0]
        raw2 = [_cell_str(headers2[0])] + [_cell_str(row[0]) for row in rows2 if len(row) > 0]
    else:
        raw1 = [_cell_str(row[0]) for row in rows1 if len(row) > 0]
        raw2 = [_cell_str(row[0]) for row in rows2 if len(row) > 0]
    # Exclude empty; compare using normalized keys so different Unicode/whitespace still match
    items1 = [( _normalize_key(x), x ) for x in raw1 if x]
    items2 = { _normalize_key(x) for x in raw2 if x }
    common_set = items2
    seen = set()
    out = []
    for key, display in items1:
        if key in common_set and key not in seen:
            seen.add(key)
            out.append([display])
    header = headers1[0] if headers1 else "Item"
    return [header], out


def find_common_by_column(headers1, rows1, headers2, rows2, key_column: str):
    """Find rows that share the same value in key_column in both files."""
    if key_column not in headers1:
        raise ValueError(
            f"Column '{key_column}' not in file 1. Available: {headers1}"
        )
    if key_column not in headers2:
        raise ValueError(
            f"Column '{key_column}' not in file 2. Available: {headers2}"
        )
    ki1 = headers1.index(key_column)
    ki2 = headers2.index(key_column)

    def key_val(rows, ki):
        return {_cell_str(row[ki]) if ki < len(row) else "" for row in rows}

    keys1 = key_val(rows1, ki1)
    keys2 = key_val(rows2, ki2)
    common_keys = keys1 & keys2
    seen = set()
    out = []
    for row in rows1:
        k = _cell_str(row[ki1]) if ki1 < len(row) else ""
        if k in common_keys and k not in seen:
            seen.add(k)
            out.append(row)
    return headers1, out


def find_common_rows(headers1, rows1, headers2, rows2):
    """Find rows that appear in both files (same columns, same values)."""
    cols = [c for c in headers1 if c in headers2]
    if not cols:
        return [], []
    idx1 = [headers1.index(c) for c in cols]
    idx2 = [headers2.index(c) for c in cols]

    def row_tuple(row, idxes):
        return tuple(str(row[i]) if i < len(row) and row[i] is not None else "" for i in idxes)

    set2 = {row_tuple(row, idx2) for row in rows2}
    out = []
    seen = set()
    for row in rows1:
        t = row_tuple(row, idx1)
        if t in set2 and t not in seen:
            seen.add(t)
            out.append([row[i] for i in idx1])
    return cols, out


def write_xlsx(path: str, headers, rows):
    """Write headers and rows to an .xlsx file. Always writes at least the header row."""
    if not openpyxl:
        raise RuntimeError("Writing .xlsx requires openpyxl. Install: pip install openpyxl")
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    out_headers = [str(h) for h in (headers or ["Item"])]
    ws.append(out_headers)
    for row in rows:
        ws.append([str(c) if c is not None else "" for c in row])
    wb.save(path)


def write_ods(path: str, headers, rows):
    """Write headers and rows to an .ods file."""
    if not odfpy:
        raise RuntimeError("Writing .ods requires odfpy. Install: pip install odfpy")
    from odf.opendocument import OpenDocument
    from odf.office import Spreadsheet
    from odf.table import Table, TableRow, TableCell
    from odf.text import P
    doc = OpenDocument("application/vnd.oasis.opendocument.spreadsheet")
    spread = Spreadsheet()
    doc.body.addElement(spread)
    table = Table(name="Sheet1")
    # Header row
    tr = TableRow()
    for h in headers:
        tc = TableCell(valuetype="string")
        tc.addElement(P(text=str(h)))
        tr.addElement(tc)
    table.addElement(tr)
    # Data rows
    for row in rows:
        tr = TableRow()
        for cell in row:
            tc = TableCell(valuetype="string")
            tc.addElement(P(text=str(cell) if cell is not None and cell != "" else ""))
            tr.addElement(tc)
        table.addElement(tr)
    spread.addElement(table)
    doc.save(path)


def write_output(path: str, headers, rows):
    """Write headers and rows to a file. Format from extension (.xlsx or .ods)."""
    suf = Path(path).suffix.lower()
    if suf == ".xlsx":
        write_xlsx(path, headers, rows)
    elif suf == ".ods":
        write_ods(path, headers, rows)
    else:
        raise ValueError(f"Unsupported output format: {suf}. Use .xlsx or .ods")


def main():
    parser = argparse.ArgumentParser(
        description="Compare two spreadsheet files (.xlsx or .ods) and output rows that appear in both."
    )
    parser.add_argument("file1", help="Path to first file (.xlsx or .ods)")
    parser.add_argument(
        "file2",
        nargs="?",
        default=None,
        help="Path to second file (optional when using --count).",
    )
    parser.add_argument(
        "--count",
        action="store_true",
        help="Return the number of items in the first file (and exit). Use with one file only.",
    )
    parser.add_argument(
        "-k",
        "--key",
        metavar="COLUMN",
        help="Compare by this column (e.g. ID, name). If omitted, compares full rows.",
    )
    parser.add_argument(
        "-o",
        "--output",
        metavar="PATH",
        help="Write common items to this file (.xlsx or .ods). If omitted, print to stdout.",
    )
    parser.add_argument(
        "--no-header",
        action="store_true",
        help="When printing to stdout, do not print a header line. (Compare always uses all rows by default.)",
    )
    parser.add_argument(
        "--has-header",
        action="store_true",
        help="First row is a header: exclude it from comparison (only compare data rows).",
    )
    parser.add_argument(
        "--count-only",
        action="store_true",
        help="Only print the number of common items (to stdout) and exit.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Print how many items were read from each file and a sample of 3 items.",
    )
    args = parser.parse_args()

    # Command: count items in one file and exit (always count all rows = total items)
    if args.count:
        if args.file2 is not None:
            print("Warning: file2 is ignored when using --count", file=sys.stderr)
        try:
            n = count_items_in_file(args.file1, no_header=True)
            print(n)
        except Exception as e:
            print(f"Error: {e}", file=sys.stderr)
            sys.exit(1)
        return

    if args.file2 is None:
        print("Error: two files required for comparison (or use --count for one file)", file=sys.stderr)
        sys.exit(1)

    try:
        headers1, rows1 = load_sheet(args.file1)
        headers2, rows2 = load_sheet(args.file2)
    except Exception as e:
        print(f"Error loading files: {e}", file=sys.stderr)
        sys.exit(1)

    # Print number of items in each file first (first column, non-empty, all rows)
    def _count_first_col(headers, rows, include_first_row):
        if include_first_row and headers:
            items = [_cell_str(headers[0])] + [_cell_str(row[0]) for row in rows if len(row) > 0]
        else:
            items = [_cell_str(row[0]) for row in rows if len(row) > 0]
        return sum(1 for x in items if x)
    # Use include_first_row=True so "File1: N items" = total rows in first column
    n1 = _count_first_col(headers1, rows1, include_first_row=True)
    n2 = _count_first_col(headers2, rows2, include_first_row=True)
    w1 = "item" if n1 == 1 else "items"
    w2 = "item" if n2 == 1 else "items"
    print(f"File1: {n1} {w1}", file=sys.stderr)
    print(f"File2: {n2} {w2}", file=sys.stderr)

    # When no -k: use first column only (single-column compare)
    if not args.key and headers1 and headers2:
        headers1 = [headers1[0]]
        rows1 = [[row[0]] if len(row) > 0 else [""] for row in rows1]
        headers2 = [headers2[0]]
        rows2 = [[row[0]] if len(row) > 0 else [""] for row in rows2]

    if args.verbose and not args.key:
        include_first = not args.has_header
        if include_first and headers1 and headers2:
            items1 = [_cell_str(headers1[0])] + [_cell_str(row[0]) for row in rows1 if len(row) > 0 and _cell_str(row[0])]
            items2 = [_cell_str(headers2[0])] + [_cell_str(row[0]) for row in rows2 if len(row) > 0 and _cell_str(row[0])]
        else:
            items1 = [_cell_str(row[0]) for row in rows1 if len(row) > 0 and _cell_str(row[0])]
            items2 = [_cell_str(row[0]) for row in rows2 if len(row) > 0 and _cell_str(row[0])]
        items1 = [x for x in items1 if x]
        items2 = [x for x in items2 if x]
        print(f"File1 ({args.file1}): {len(items1)} non-empty items (compare set)", file=sys.stderr)
        for i, x in enumerate(items1[:3]):
            print(f"  [{i+1}] {x[:80]}{'...' if len(x) > 80 else ''}", file=sys.stderr)
        print(f"File2 ({args.file2}): {len(items2)} non-empty items (compare set)", file=sys.stderr)
        for i, x in enumerate(items2[:3]):
            print(f"  [{i+1}] {x[:80]}{'...' if len(x) > 80 else ''}", file=sys.stderr)
        if len(items1) == 0 or len(items2) == 0:
            print("Tip: if the first row is a header, use --has-header to exclude it from comparison", file=sys.stderr)

    try:
        if not args.key:
            # Single column: compare all items (include first row unless --has-header)
            include_first = not args.has_header
            headers, common_rows = find_common_single_column(
                headers1, rows1, headers2, rows2,
                include_first_row=include_first,
            )
        elif args.key:
            headers, common_rows = find_common_by_column(
                headers1, rows1, headers2, rows2, args.key
            )
        else:
            headers, common_rows = find_common_rows(
                headers1, rows1, headers2, rows2
            )
        if not headers:
            headers = ["Item"]
    except ValueError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    n = len(common_rows)
    word = "item" if n == 1 else "items"
    print(f"Common {word}: {n}", file=sys.stderr)

    if args.count_only:
        print(n)
        return

    if args.output:
        write_output(args.output, headers, common_rows)
        print(f"Wrote {n} common {word} to {args.output}", file=sys.stderr)
    else:
        # Single-column common items: one per line (no CSV, so commas in text are fine)
        if len(headers) == 1 and common_rows and len(common_rows[0]) == 1:
            if not args.no_header:
                print(headers[0])
            for row in common_rows:
                print(row[0])
        else:
            writer = csv.writer(sys.stdout)
            if not args.no_header:
                writer.writerow(headers)
            writer.writerows(common_rows)


if __name__ == "__main__":
    main()
