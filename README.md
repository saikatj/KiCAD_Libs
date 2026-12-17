# CERN KiCad Libraries

## A. About

These are the component libraries used at CERN for electronics design using
KiCad. They have been open-sourced so they can be used freely by designers
outside CERN – including, but not only, CERN contractors.

The libraries are the result of automatically converting the original Altium
Designer source libraries maintained by the fine folks at CERN's Electronics
Design Office, using `kicad-cli` every night. They contain symbols and
footprints for each component. Please note that 3D models and datasheets are not
included, as many of them are not CERN's IP (for example, obtained from
component vendors).

> **Technical Note:** These libraries are currently generated using KiCad v9.x.
> While they are also compatible with KiCad v10.x, the native v10.x version of
> these libraries is also coming soon – stay tuned!

The sharing of these libraries is part of the larger Open Hardware activity at
CERN. Open Hardware is a key part of CERN's [Open Science
Policy](https://openscience.cern/hardware) and its implementation at CERN is
supported by our [Open Source Program Office](https://opensource.cern/) (OSPO).
See the [OSPO documentation](https://ospo.docs.cern.ch/) for more details and
feel free to ask any questions in the [OSPO forums](https://ospo.web.cern.ch/).

## B. Licence

The libraries are made available under the [permissive
variant](https://ohwr.org/cern_ohl_p_v2.txt) of the [CERN Open Hardware Licence
v2](https://cern-ohl.web.cern.ch/) (short SPDX identifier `CERN-OHL-P-2.0`).
This means you can use them in any kind of design, Open Source or proprietary.
This variant was selected to maximise compatibility with a broad range of
projects and with other libraries.

## C. Disclaimer

Please read the complete licence text, and in particular section 5 ("DISCLAIMER
AND LIABILITY"). Very importantly, the libraries are made available "as is" with
no express or implied warranties of any kind. While we hope these libraries are
useful, please note that there aren't any resources allocated for providing user
support or assisting with the correct use of the libraries. The "as is"
provision therefore applies in this respect, as well.

## D. Reporting issues

If you use the libraries, you may come across a genuine error, be it derived
from the original symbols and footprints or introduced during the automatic
conversion process. Feel free to [report it via the project's issue
tracker](https://gitlab.com/ohwr/cern-kicad-libs/-/work_items/new?type=Issue&initialCreationContext=list-route)
and we will do our best to follow up and fix it.

## E. Editing the component database through Excel based tables

`CERN.sqlite` is the parts database that KiCad reads through
`CERN.kicad_dbl`. It has one table per component category. This helps keep a track of the changes made to the component database that is easy to maintain through git. The two Python
scripts in [`scripts/`](scripts/) let you edit those tables in Excel or
LibreOffice Calc and then rebuild the database from your edited files:

| Script | What it does |
|---|---|
| [`scripts/sqlite_to_xlsx.py`](scripts/sqlite_to_xlsx.py) | Exports every table in `CERN.sqlite` to its own `.xlsx` file in `component_tables_xlsx/` |
| [`scripts/xlsx_to_sqlite.py`](scripts/xlsx_to_sqlite.py) | Rebuilds `CERN.sqlite` from those `.xlsx` files, backs up the old database and records what changed in `component_table_changelogs.md` |

### Requirements

- Python 3.9 or newer
- `openpyxl`: install it with `pip install openpyxl`

Run all the commands below from this folder (`work/Kicad_Libs`). Close KiCad
before you rebuild the database.

### Step 1: export the tables to Excel

```bash
python3 scripts/sqlite_to_xlsx.py
```

This creates `component_tables_xlsx/` with:

- one `<table name>.xlsx` per table (55 in total, for example `Resistors SMD.xlsx`),
  with column names in row 1
- `_schema.json`, which holds the original table definitions. Step 3 needs this
  file, so do not edit or delete it.

The script refuses to overwrite a folder that already contains files, so your
edits are not lost by running it again by accident. To start over from the
current database, add `--force`. **This throws away every edit in
`component_tables_xlsx/`.**

```bash
python3 scripts/sqlite_to_xlsx.py --force
```

### Step 2: edit the Excel files

Open the files in Excel or LibreOffice Calc. You can edit cells, add rows and
delete rows. Then save the files in `.xlsx` format.

| Do | Don't |
|---|---|
| Edit any cell, add rows, delete rows | Rename, reorder or delete the columns in row 1 |
| Add a new column at the **right-hand end** (it is created as text) | Rename the `.xlsx` files or the `component_tables_xlsx/` folder |
| Give each component a unique `Part Number Nocolon` (KiCad finds parts by this column) | Use formulas (only the last calculated value is stored) |
| Keep dates as text in the form `YYYY-MM-DD HH:MM:SS` | Save as `.xls`, `.ods` or `.csv` |
| Make `LibSymbol` / `LibFootprint` point to a symbol or footprint that exists, for example `Connectors:Connector 60 Male` | |

- An empty cell becomes an empty field (NULL), and completely empty rows are
  skipped.
- Text columns are formatted as Text, so part numbers such as `0402` or
  `1E-6` are not turned into numbers.
- New columns are stored in the database, but KiCad only shows them after you
  add a matching entry under `"fields"` in `CERN.kicad_dbl` (and in the
  `_Linux` / `_Windows` variants).

### Step 3: rebuild the database

```bash
python3 scripts/xlsx_to_sqlite.py
```

The script:

1. Reads every `.xlsx` file and checks its header row. If any file has a
   problem, it stops with a message and **leaves `CERN.sqlite` unchanged**.
2. Builds the new database in a temporary file.
3. Copies the current database to `temp/CERN.sqlite.bak-YYYYmmdd-HHMMSS`.
4. Adds a dated entry to the top of `component_table_changelogs.md`.
5. Replaces `CERN.sqlite` with the new database.

It prints the number of rows in each table, then something like this:

```text
Backup: .../temp/CERN.sqlite.bak-20261217-181859
Wrote .../CERN.sqlite
Changelog: .../component_table_changelogs.md  (added 1, deleted 0, changed 3)
```

Options:

| Option | Default | Purpose |
|---|---|---|
| `XLSX_DIR` (1st argument) | `component_tables_xlsx` | Folder with the edited `.xlsx` files |
| `OUT_DB` (2nd argument) | `CERN.sqlite` | Database to create or replace |
| `--backup-dir DIR` | `temp` | Folder for backups of the previous database |
| `--no-backup` | off | Don't back up the previous database |
| `--changelog FILE` | `component_table_changelogs.md` | Markdown changelog to update |

To try a rebuild without touching the real database, write it somewhere else:

```bash
python3 scripts/xlsx_to_sqlite.py component_tables_xlsx /tmp/test.sqlite --changelog /tmp/test_changelog.md
```

### The changelog

Each rebuild adds an entry to the top of `component_table_changelogs.md`, so
the newest is first. An entry contains:

- the date and time, the database, the Excel folder and the backup file
- the total number of components before and after
- a summary table with one line per changed Excel file: rows before and after,
  and how many rows were added, deleted and changed
- one section per changed table, with a block for each affected row:
  - **Added**: its Excel row number, its identifying fields and every filled field
  - **Deleted**: where it was in the previous version and all the values it had
  - **Changed**: its Excel row number and a table of each changed field
    (Field / Old value / New value)

Rows are matched by `Part Number`. Variants that share a part number (for
example the `[alt]` symbols) are told apart by comparing their other fields.
If you change a `Part Number`, the changelog shows a deletion plus an addition.

### Restoring a backup

Copy a backup over the database. Then run Step 1 with `--force` so that the
Excel files match it again:

```bash
cp temp/CERN.sqlite.bak-YYYYmmdd-HHMMSS CERN.sqlite
python3 scripts/sqlite_to_xlsx.py --force
```

Backups in `temp/` are never deleted automatically. Remove old ones yourself
when you no longer need them.
