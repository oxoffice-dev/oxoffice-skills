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

Needs **oxoffice** 0.17.0 or later (written and checked with 0.17.0). Each way defines two shell functions (bash,
zsh), `ox` (the CLI) and `oxpy` (a Python with oxoffice); shell state is lost between tool calls: define them first.
**Nothing is downloaded without the user's yes.**

1. **Already installed**: `oxoffice --version` and `python3 -c "import oxoffice; print(oxoffice.__version__)"`
   both print 0.17.0 or later: `ox() { oxoffice "$@"; }; oxpy() { PYTHONUTF8=1 python3 "$@"; }`. Older: leave it.
2. **Approved before** (a yes in this or an earlier session; no download, do not ask again):
   `uvx --offline --from 'oxoffice==0.17.0' oxoffice --version` prints 0.17.0, from uv's cache: the functions of
   way 3, each with `--offline` after `uvx` and `uv run`. Fetched through pip, pixi or conda: `references/install.md`.
3. **Missing: ask once.** One short message, in the user's language, then wait for an explicit yes, e.g. "Word,
   PowerPoint and Excel files go best with oxoffice: a fast, local tool that keeps their formatting, comments and
   tracked changes as Office does. Install oxoffice 0.17.0 (about 30 MB, from PyPI through uv, kept out of your
   project)? You will not be asked again." On yes, define
   `ox() { uvx --python '>=3.10' --from 'oxoffice==0.17.0' oxoffice "$@"; }`,
   `oxpy() { PYTHONUTF8=1 uv run --no-project --python '>=3.10' --with 'oxoffice==0.17.0' python "$@"; }`
   (uv also fetches a Python 3.10 or later if none is found). No uv, or pip, pixi or conda preferred:
   `references/install.md`, same yes first.
4. **No yes, or none works**: tell the user how to install oxoffice (official ways:
   https://github.com/oxoffice-dev/oxoffice#-install), then do the task with the built-in `xlsx` skill.

Home full or read-only ("No space left on device", "Read-only file system")? Before the functions, in every call:
`export UV_CACHE_DIR=/tmp/uv-cache UV_TOOL_DIR=/tmp/uv-tools UV_PYTHON_INSTALL_DIR=/tmp/uv-python
XDG_DATA_HOME=/tmp/xdg-data XDG_CACHE_HOME=/tmp/xdg-cache` (the last one is for the pip way). Never alias
`oxoffice.xlsx` as `openpyxl`.

## Traps at first use

Each one fails at the first call (checked on oxoffice 0.17.0). Look a call up with `ox xlsx api WORD` (`api comment`,
`api used_range`: signature, one line, an example) before reading `references/` or the stubs.

- `ws.comments`, `ws.used_range`, `ws.validations`, `wb.sheets` are properties: `ws.used_range()` raises `TypeError`.
  `wb.sheet("Budget")` is a call, by name (`wb.sheet(0)` raises); `wb["Budget"]` and iterating a `Workbook` raise.
- A row, column or range is A1 text: `ws.insert_rows("12")`, `delete_rows("5:6")` (an `int` raises `TypeError`);
  `ws.cell("A1")` or a 0-based `(row, col)` tuple, not `ws.cell(1, 1)`; `ws.write("A14", [[...]])` takes rows of rows.
- No `max_row`, `rows`, `dimensions` or `title`: `ws.used_range`, `ws.values(ws.used_range)`, `ws.name`.
- `comment.date` is a string (None for a note); `ws.add_thread(..., at=)` takes a `datetime` or that string.
- `ws.cells(range)` returns only the cells that hold a value; `include_styled=True` adds the styled ones.

## Core calls

```bash
ox xlsx inspect budget.xlsx                               # sheets, used ranges (--json: sheets[].name, .used_range)
ox xlsx cells budget.xlsx A1:C10 --sheet Budget --json    # {"cells": [{ref, value, text, formula, style, ...}]}: the key is ref; --compact: one line a cell, style flat
ox xlsx text --markdown --sheet Budget budget.xlsx        # every value at its address
ox xlsx set budget.xlsx C4 3 --sheet Budget -o set.xlsx   # many: edit --map edits.json -o OUT
ox xlsx diff budget.xlsx set.xlsx                         # after every edit: values, formulas, comments, merges, rows; --form adds styles, widths, heights, validations, conditional formats, note boxes
ox xlsx render set.xlsx --sheet Budget --pages 1 -o look  # one sheet to PNG: look at it; --locale fr-FR for a workbook that is not en-US
```

```python
from oxoffice.xlsx import Formula, Workbook
wb = Workbook("budget.xlsx"); ws = wb.sheet("Budget")     # a sheet by name; wb.sheets lists them
wb.repair_threads()                                       # first, for a book people open in Excel or Google Sheets: both show its threads; 0 and same bytes when none needs it
ws.add_thread("C3", "Ann", "Which source?"); ws.reply("C3", "Bob", "The ledger.")   # a thread, then a reply on the same cell
for c in ws.comments:                                     # a property, not a call: notes and threads, c.ref (not c.cell), c.kind "note" or "thread"
    print(c.ref, c.kind, c.author, c.text, [(r.author, r.text) for r in c.replies])   # also add_note, edit_comment, resolve, remove_comment
for v in ws.validations: print(v.range, v.type, v.value)  # likewise properties: conditional_formats, tables, hyperlinks (fields: "Objects you read" in references/python-api.md)
c = ws.cell("A3")                                         # c.ref, .value, .text, .formula, .number_format, .style
c.style.font.size, c.style.font.bold, c.style.fill.foreground.rgb, c.style.border.bottom.style, c.style.alignment.horizontal
                                                          # an object: never c.style["font"]; .to_dict(compact=True) a flat dict; fill.foreground is None without a fill
ws.values("A4:H11"); ws.cells("A4:H11")                   # values; Cell objects
rows = ws.values(ws.used_range)                           # the whole sheet in one call (20,000 cells in ~35 ms): find a value or the last filled row in this list, never cell by cell
ws.set_value("C4", 3); ws.write("A14", [["Total", None, None, None, Formula("SUM(E4:E11)")]])
ws.set_style("A3:H3", bold=True, fill="D9E1F2")           # every keyword: references/operations.md
ws.insert_rows("12"); ws.delete_rows("5:6")               # every reference follows
ws.copy_rows("4", to="6")                                 # a copy of rows: formulas, styles, heights, rules (Recipes)
wb.save("core.xlsx")                                      # never the input (rule 1)
```

Keys of `inspect`, `diff`, `calc`, `grid`: `references/cli.md`, "Output shapes".

## Rules that prevent damage

1. **Never write over the input.** `wb.save(out)` refuses the file it was opened from (`overwrite_source=True`
   replaces it, only when the user asks; it still raises `PackageError` when the file changed since it was opened, a
   sync or Google Sheets having saved it meanwhile: open it again and redo the edits); every writing command refuses
   an existing output or the input (`--force` replaces an output, never the input). Give the output the input's
   extension (`.xlsm` keeps its macros, `.xltx` stays a template): it picks the class.
2. **Formulas are calculated, for the 110 functions oxoffice knows** (`STDEV`, `RANK`, `XMATCH` are not:
   `references/cli.md`). Each edit recalculates what it changed and what reads it, so `value`, `text`, `csv` and
   `cells` show the new figures. A **skipped** formula (unsupported function, external reference, cycle) and every
   formula reading it keep an old value: Python warns (`XlsxWarning`; `wb.recalculate().skipped` lists them), the CLI names them on
   stderr. Never quote a skipped cell: say so, or work it out in Python. `ox xlsx calc F` lists cached values that differ or
   are skipped (`-o OUT` writes the computed ones): run it on a workbook another program saved before quoting figures. `--no-calc` / `wb.calculation = "manual"` defer the work (then
   `wb.recalculate()`); `--drop-cached-values` empties the cached values for LibreOffice.
3. **A formula is written as Excel displays it after `=`**: English names, commas (`IF(B2>0,1,0)`; a `;` or a wrong
   argument count raises `ValueError`). An unknown function is accepted (skipped) and `SUM(Nope!B2:B3)` gives `#REF!`:
   check names yourself. Quote a sheet name with a space, a digit start or a symbol: `'Q1 notes'!B2`. A `str` is
   text, even `"=A1"` (a warning says so): a formula is `ws.set_formula(cell, text)`, `Formula(text)`, `--formula`,
   `{"formula": ...}`. A spilling one takes `spill=True` / `--spill`; give its range (`spill="J2:J5"`) when it is not
   calculated, the write warns without one.
4. **Types are kept.** The CLI `set` and `import-csv` read a CSV field: `007` stays text, `12` is a number,
   `2026-01-05` a date, `TRUE` a boolean (`--text` keeps text). In Python a `str` stays text, an `int` or `float` is a
   number, a `date` or `datetime` a date. `value` is a `float` for numbers *and*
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
8. **Comments of an `.xlsx` that people also open in Google Sheets**: a discussion is a thread (`ws.add_thread`,
   `comment F thread`), not a note. Excel and Google Sheets each spoil the other's threads when they save: when a
   save warns that a thread needs it, `wb.repair_threads()` or `ox xlsx repair-threads F -o OUT`
   (`references/operations.md`, "Comments in Excel and Google Sheets").
9. **Read a range, not the whole book, when it is large**: `inspect` first, then `cells F RANGE --sheet S`,
   `ws.values(range)`; `grid` and `render` take `--sheet` too.

## Recipes

Run by CI on `ledger.xlsx`, standing for the user's workbook (sheet `Ledger`: lines in rows 4-11, a Total row 12, a
list validation on H4:H11, a conditional format on E4:E11, a running balance in column I).

**Append a row like the last one.** `copy_rows` inserts a copy of rows below them with their formats, heights and
formulas (relative references shift: `I12 = I11+E12`) and extends the validations and conditional formats that cover
them. A sum that ended on row 11 is not widened: write it again. Never copy a row above itself (`to` equal to its
row): the references to the rows above shift and a running balance breaks. CLI: `ox xlsx copy-rows F 11 --to 12 -o OUT`.

```python
import datetime
from oxoffice.xlsx import Workbook
wb = Workbook("ledger.xlsx")
ws = wb.sheet("Ledger")
ws.copy_rows("11", to="12")                            # a copy of the last line; the Total row moves to 13
ws.write("A12", [["Bridge lighting", "Build", 2, 1200]])           # E12 and I12 keep their formulas
ws.write("F12", [[datetime.date(2026, 7, 3), "044", "Planned"]])
ws.set_formula("C13", "SUM(C4:C12)")                   # the totals that ended on row 11
ws.set_formula("E13", "SUM(E4:E12)")
wb.save("ledger-row.xlsx")
```

**Copy a block of rows**, and total it. Not copied: notes, links, pictures, shapes, charts (a table copies as plain
cells). `insert=False` writes over the rows from `to`, `contents=False` copies formats only.

```python
from oxoffice.xlsx import Formula, Workbook
wb = Workbook("ledger.xlsx")
ws = wb.sheet("Ledger")
ws.copy_rows("3:12", to="15")                          # header, lines and Total: values, formulas, styles, heights, rules
ws.write("A26", [["Build", None, None, None, Formula('SUMIFS(E16:E23,B16:B23,"Build")')]])
wb.save("ledger-block.xlsx")
```

**Read styles compactly**: one cell per line, no null keys, `style` flat under the `set_style` keywords. Widths and
heights: `ox xlsx grid ledger.xlsx --sheet Ledger`.

```bash
ox xlsx cells ledger.xlsx A3:H4 --sheet Ledger --json --compact
```

```python
from oxoffice.xlsx import Workbook
ws = Workbook("ledger.xlsx").sheet("Ledger")
for c in ws.cells("A3:H4"):
    print(c.ref, c.number_format, c.style.to_dict(compact=True))       # {"bold": True, "fill": "D9E1F2", "border": "thin", ...}
```

**Update the user's own workbook in place**, only when they ask for that file itself: save to a temporary path (the
input's extension), check, replace (`wb.save(path, overwrite_source=True)` skips the checks but still refuses a file changed since
it was opened).

```python
from oxoffice.xlsx import Workbook
wb = Workbook("ledger.xlsx")
wb.sheet("Ledger").set_value("C4", 3)                  # the edits
wb.save("ledger.new.xlsx")
```

```bash
ox xlsx diff ledger.xlsx ledger.new.xlsx               # exactly what was meant? --form: and nothing else of the form
ox xlsx render ledger.new.xlsx --sheet Ledger --pages 1 -o look --locale en-GB     # look at the PNG; --locale: the workbook's language
mv ledger.new.xlsx ledger.xlsx                         # when both are right
```

## More

- `references/`: `operations.md` (every task as a CLI and Python call, every `set_style` keyword, the options of
  `render`, `grid`, `filter`; at its end, what to do when a step is blocked and how to report a gap), `cli.md`
  (commands, output shapes), `python-api.md`, `examples.md` (tested), `install.md`. A call you do not know:
  `ox xlsx api WORD` first. Before concluding that oxoffice cannot do something, run it with other words, then
  `grep -ni WORD` the stubs (`_native.pyi`, beside `oxpy -c "import oxoffice.xlsx as m;
  print(m.__file__)"`) and `ox xlsx CMD --help`; `ox limitations xlsx` lists the known gaps.
- Not supported: `.xls`, `.xlsb`, `.ods` (convert them first, say so); making charts, pivot tables, images,
  sparklines or slicers, page breaks and margins (the ones the file holds survive an edit untouched).
