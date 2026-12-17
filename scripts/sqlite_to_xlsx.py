#!/usr/bin/env python3
"""Step 1: export every table of a SQLite database to its own .xlsx file.

Usage:
    python3 scripts/sqlite_to_xlsx.py [DB] [OUT_DIR] [--force]

Defaults: DB = CERN.sqlite, OUT_DIR = component_tables_xlsx (relative to work/Kicad_Libs).

Writes:
    OUT_DIR/<table name>.xlsx   one worksheet, header row = column names
    OUT_DIR/_schema.json        original CREATE statements, column types and
                                table order, used by xlsx_to_sqlite.py

Text/date columns are formatted as Text ('@') so Excel/LibreOffice do not
reinterpret values (part numbers, "2018-02-21 00:00:00") when edited.
NULL is written as an empty cell. Requires: pip install openpyxl
"""

import argparse
import json
import re
import sqlite3
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent.parent
NUMERIC_TYPES = re.compile(r"INT|REAL|FLOA|DOUB|DECIMAL|NUMERIC", re.I)

# Characters XML cannot carry (control chars) or that the XML parser would
# normalise away (CR) are stored as _xHHHH_, the escape Excel itself decodes.
_UNSAFE = re.compile("[\x00-\x08\x0b\x0c\x0d\x0e-\x1f]")
_LITERAL = re.compile(r"_(x[0-9A-Fa-f]{4}_)")


def xlsx_escape(value):
    if isinstance(value, str):
        value = _LITERAL.sub(r"_x005F_\1", value)  # keep a literal "_xHHHH_" literal
        return _UNSAFE.sub(lambda m: "_x%04X_" % ord(m.group()), value)
    return value


def q(ident):
    return '"' + ident.replace('"', '""') + '"'


def safe_filename(name):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip() or "table"


def safe_sheetname(name):
    return re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "Sheet1"


def export_table(path, sheet_name, columns, types, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    text_col = [not NUMERIC_TYPES.search(t) for t in types]

    ws.append(columns)
    bold = Font(bold=True)
    for cell in ws[1]:
        cell.font = bold
        cell.number_format = "@"

    for row in rows:
        ws.append([xlsx_escape(v) for v in row])

    # Text format on existing cells and on the whole column (for new rows).
    widths = [len(c) for c in columns]
    for idx, cells in enumerate(ws.iter_cols(min_row=2, max_row=ws.max_row), start=0):
        for cell in cells:
            if text_col[idx]:
                cell.number_format = "@"
            if cell.value is not None:
                widths[idx] = max(widths[idx], len(str(cell.value).split("\n", 1)[0]))
    for idx, width in enumerate(widths, start=1):
        dim = ws.column_dimensions[get_column_letter(idx)]
        dim.width = min(max(width, 8), 60) + 2
        if text_col[idx - 1]:
            dim.number_format = "@"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("db", nargs="?", default=HERE / "CERN.sqlite", type=Path)
    ap.add_argument("out_dir", nargs="?", default=HERE / "component_tables_xlsx", type=Path)
    ap.add_argument("--force", action="store_true",
                    help="overwrite an existing export (discards edits made there)")
    args = ap.parse_args()

    if args.out_dir.exists() and any(args.out_dir.iterdir()) and not args.force:
        sys.exit(f"{args.out_dir} is not empty - refusing to overwrite possible manual edits. "
                 "Use --force to overwrite.")
    args.out_dir.mkdir(parents=True, exist_ok=True)

    con = sqlite3.connect(f"file:{args.db}?mode=ro", uri=True)
    objects = con.execute(
        "SELECT type, name, sql FROM sqlite_master "
        "WHERE name NOT LIKE 'sqlite_%' ORDER BY rowid").fetchall()

    manifest = {"source_db": args.db.name, "tables": [], "other_objects": []}
    used = set()
    for typ, name, sql in objects:
        if typ != "table":
            # indexes / views / triggers are recreated verbatim on rebuild
            manifest["other_objects"].append({"type": typ, "name": name, "sql": sql})
            continue

        info = con.execute(f"PRAGMA table_info({q(name)})").fetchall()
        columns = [c[1] for c in info]
        types = [c[2] for c in info]
        rows = con.execute(f"SELECT * FROM {q(name)} ORDER BY rowid").fetchall()

        fname = safe_filename(name) + ".xlsx"
        while fname.lower() in used:
            fname = fname[:-5] + "_.xlsx"
        used.add(fname.lower())

        export_table(args.out_dir / fname, safe_sheetname(name), columns, types, rows)
        manifest["tables"].append({
            "name": name, "file": fname, "create_sql": sql,
            "columns": columns, "types": types, "row_count": len(rows),
        })
        print(f"  {name:<32} {len(rows):>6} rows  {len(columns):>3} cols  -> {fname}")

    (args.out_dir / "_schema.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False),
                                               encoding="utf-8")
    total = sum(t["row_count"] for t in manifest["tables"])
    print(f"\nExported {len(manifest['tables'])} tables, {total} rows to {args.out_dir}")


if __name__ == "__main__":
    main()
