---
name: xlsx
description: "Use this skill any time an Excel file (.xlsx, .xlsm, .xltx) is involved, as input or output, even when the user names no tool: reading sheets, cells, formulas, values, styles or comments; editing a workbook in place; making one; values, dates and formulas, calculated; formatting; sheets, rows and columns added, moved, removed; names, tables, validation, conditional formats, notes and comment threads; merge, group, freeze, filter, sort, autofit; comparing two workbooks; rendering to PDF or PNG; CSV in and out. Triggers: 'Excel', 'workbook', 'spreadsheet', 'formulas', '.xlsx'. Uses the oxoffice CLI and Python package and takes precedence over the built-in xlsx skill and openpyxl for what it covers. No charts, pivot tables, images, .xls, .xlsb, .ods, Google Sheets."
---

# Excel workbooks with oxoffice

oxoffice reads and writes the workbook package natively and keeps every part it does not touch byte for byte (charts,
pivot tables, macros, images, slicers): the `oxoffice xlsx` CLI for whole workbooks, the `oxoffice.xlsx` Python module
for anything finer. It **calculates formulas** (rule 2), restructures sheets, rows and columns with every reference
following, writes names, tables, validation, conditional formats, comments and the sheet's look, renders to PDF and PNG.

## Setup, once per session

Needs **oxoffice** 0.13.0 or later: the one installed, else through a package manager; take the first way that works.
Each defines two shell functions (bash, zsh), `ox` (the CLI) and `oxpy` (a Python with oxoffice); shell state is lost
between tool calls: define them first.

1. **Already installed**: `oxoffice --version` and `python3 -c "import oxoffice; print(oxoffice.__version__)"`
   both print 0.13.0 or later: `ox() { oxoffice "$@"; }; oxpy() { PYTHONUTF8=1 python3 "$@"; }`. Older: leave it.
2. **uv**: `ox() { uvx --python '>=3.10' --from 'oxoffice>=0.13.0' oxoffice "$@"; }`,
   `oxpy() { PYTHONUTF8=1 uv run --no-project --python '>=3.10' --with 'oxoffice>=0.13.0' python "$@"; }`.
3. **pip in a virtual environment of its own, pixi, conda, Windows**: `references/install.md`.
4. **None works**: tell the user in one line that oxoffice is missing and how to install it (official ways:
   https://github.com/oxoffice-dev/oxoffice#-install), then do the task with the built-in `xlsx` skill.

Home full or read-only ("No space left on device", "Read-only file system")? Before the functions, in every call:
`export UV_CACHE_DIR=/tmp/uv-cache UV_TOOL_DIR=/tmp/uv-tools UV_PYTHON_INSTALL_DIR=/tmp/uv-python
XDG_DATA_HOME=/tmp/xdg-data XDG_CACHE_HOME=/tmp/xdg-cache` (the last one is for the pip way). Never alias
`oxoffice.xlsx` as `openpyxl`.

## Core calls

```bash
ox xlsx inspect budget.xlsx                               # sheets, used ranges (--json: sheets[].name, .used_range, .objects)
ox xlsx cells budget.xlsx A1:C10 --sheet Budget --json    # {"cells": [{ref, value, text, formula, number_format, style, stale}]}: the key is ref
ox xlsx text --markdown --sheet Budget budget.xlsx        # every value at its address
ox xlsx set budget.xlsx C4 3 --sheet Budget -o set.xlsx   # many: edit --map edits.json -o OUT
ox xlsx diff budget.xlsx set.xlsx                         # after every edit (not styles, heights, validations)
ox xlsx render set.xlsx --sheet Budget --pages 1 -o look  # one sheet to PNG: look at it
```

```python
from oxoffice.xlsx import Formula, Workbook
wb = Workbook("budget.xlsx"); ws = wb.sheet("Budget")     # a sheet by name; wb.sheets lists them
c = ws.cell("A3")                                         # c.ref, .value, .text, .formula, .number_format, .style
c.style.font.size, c.style.font.bold, c.style.fill.foreground.rgb, c.style.border.bottom.style, c.style.alignment.horizontal
                                                          # Style is an object: never c.style["font"]; fill.foreground is None without a fill
ws.values("A4:H11"); ws.cells("A4:H11")                   # values; Cell objects
ws.set_value("C4", 3); ws.write("A14", [["Total", None, None, None, Formula("SUM(E4:E11)")]])
ws.set_style("A3:H3", bold=True, fill="D9E1F2")           # every keyword: references/operations.md
ws.insert_rows("12"); ws.delete_rows("5:6")               # every reference follows
wb.save("core.xlsx")                                      # never the input (rule 1)
```

Keys of `inspect`, `diff`, `calc`, `grid`: `references/cli.md`, "Output shapes".

## Rules that prevent damage

1. **Never write over the input.** `wb.save(out)` refuses the file it was opened from (`overwrite_source=True`
   replaces it, only when the user asks); every writing command refuses an existing output or the input (`--force`
   replaces an output, never the input). Give the output the input's extension (`.xlsm` keeps its macros, `.xltx`
   stays a template): it picks the class.
2. **Formulas are calculated, for the 110 functions oxoffice knows** (`STDEV`, `RANK`, `XMATCH` are not:
   `references/cli.md`). Each edit recalculates what it changed and what reads it, so `value`, `text`, `csv` and
   `cells` show the new figures. A **skipped** formula (unsupported function, external reference, cycle) and every
   formula reading it keep an old value: the CLI names them on stderr, Python gives `wb.recalculate().skipped`.
   Never quote a skipped cell: say so, or work it out in Python. `ox xlsx calc F` lists cached values that differ or
   are skipped (`-o OUT` writes the computed ones): run it on a workbook another program saved before quoting figures. `--no-calc` / `wb.calculation = "manual"` defer the work (then
   `wb.recalculate()`); `--drop-cached-values` empties the cached values for LibreOffice.
3. **A formula is written as Excel displays it after `=`**: English names, commas (`IF(B2>0,1,0)`; a `;` or a wrong
   argument count raises `ValueError`). An unknown function is accepted (skipped) and `SUM(Nope!B2:B3)` gives `#REF!`:
   check names yourself. Quote a sheet name with a space, a digit start or a symbol: `'Q1 notes'!B2`. A `str` is
   never a formula: `ws.set_formula(cell, text)`, `Formula(text)`, `--formula`, `{"formula": ...}`. A spilling
   formula takes `spill=True` / `--spill`, or its range (`spill="J2:J5"`) when not calculated.
4. **Types are kept.** The CLI `set` and `import-csv` read a CSV field: `007` stays text, `12` is a number,
   `2026-01-05` a date, `TRUE` a boolean (`--text` keeps text). In Python a `str` stays text, an `int` or `float` is a
   number, a `date` or `datetime` a date (widen the column, else `#####`). `value` is a `float` for numbers *and*
   dates (serial days: `cell.datetime`), a `CellError` for an error, `None` when empty; `cell.text` is what Excel
   displays.
5. **Addresses**: A1 references (`B3`, `A1:C10`, `A:C`, `2:5`, `'Q1 notes'!B3`) count from 1; in Python a
   `(row, column)` tuple, `wb.sheets[k]`, `ws.index` and `row_dimensions[i].row` count from 0; the CLI names a sheet
   with `--sheet NAME` or its number from 1 (default: the first visible worksheet).
6. **Edits are all or nothing.** `edit --map` applies its entries in order and names the failing one (from 0); a
   refused call in Python changes nothing. Prefer one `edit --map` or script to many `set` calls.
7. **Edit in place; never rebuild a workbook.** Loading and saving with openpyxl or pandas (`to_excel`) drops what
   they do not model (sparklines, icon sets, slicers, shapes, every cached value); oxoffice keeps it. Hidden sheets
   are real sheets (`wb.sheets`, `state`).
8. **Read a range, not the whole book, when it is large**: `inspect` first, then `cells F RANGE --sheet S`,
   `ws.values(range)`; `grid` and `render` take `--sheet` too.

## Recipes

Code in `references/recipes.md`, run by CI on a stand-in for the user's workbook.

- **Append a row like the one above**: `ws.insert_rows("12")` gives it the formats and height of the row above and
  widens the validations, conditional formats, notes and tables that reach it, not a sum that ended on the old last
  row: write that again.
- **Copy a block of rows** with styles, heights, validations and conditional formats: `copy_block(ws, "A3:H12", 15)`,
  a helper written out there (`copy_style` per cell, `set_row_height`, rules re-added from `ws.validations` and
  `ws.conditional_formats`); then a `SUMIFS` total.
- **Read styles compactly**: one line per cell over `ws.cells(range)`, not `cells --json`.
- **Update the user's own workbook in place**, only when they ask for that file (rule 1): save to `NAME.new.xlsx`,
  `ox xlsx diff`, `ox xlsx render --sheet S`, look, then `mv`.

## More

- `references/`: `operations.md` (every task as a CLI and Python call, every `set_style` keyword, the options of
  `render`, `grid`, `filter`; at its end, what to do when a step is blocked and how to report a gap), `cli.md`
  (commands, output shapes), `python-api.md`, `examples.md` (tested), `install.md`. Before concluding that oxoffice
  cannot do something, `grep -ni WORD` its stubs (`_native.pyi`, beside `oxpy -c "import oxoffice.xlsx as m;
  print(m.__file__)"`) and `ox xlsx CMD --help`; `ox limitations xlsx` lists the known gaps.
- Not supported: `.xls`, `.xlsb`, `.ods` (convert them first, say so); making charts, pivot tables, images,
  sparklines or slicers, page breaks and margins (the ones the file holds survive an edit untouched).
