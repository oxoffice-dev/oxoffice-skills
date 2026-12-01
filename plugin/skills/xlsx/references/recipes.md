# xlsx recipes

Four tasks that take more than one call, each as code. Every block runs on each push (`tests/README.md`), against the
fixture `ledger.xlsx`, which stands for the user's workbook: sheet `Ledger`, lines in rows 4-11, a Total row 12, a list
validation on H4:H11, a conditional format on E4:E11, a row height of 18 points. Blocks run in order in one folder;
the last one replaces `ledger.xlsx`. `ox` and `oxpy` are the shell functions of SKILL.md's Setup.

**Append a row like the one above.** `insert_rows` gives the new row the formats and height of the row above and
widens the validations, conditional formats, notes and tables that reach it; a sum that ended on the old last row is
not widened: write it again.

```python
import datetime
from oxoffice.xlsx import Formula, Workbook
wb = Workbook("ledger.xlsx")
ws = wb.sheet("Ledger")
ws.insert_rows("12")                                   # before the Total row, which moves to 13
ws.write("A12", [["Bridge lighting", "Build", 2, 1200, Formula("C12*D12"), datetime.date(2026, 7, 3), "044", "Planned"]])
ws.set_formula("C13", "SUM(C4:C12)")
ws.set_formula("E13", "SUM(E4:E12)")
wb.save("ledger-row.xlsx")
```

**Copy a block of rows** with styles, heights, validations and conditional formats, and total it. Merged cells and a
conditional format's borders are not copied (0.13.0 does not read the borders back).

```python
import re
from oxoffice.xlsx import Formula, Workbook

VAL = ("operator", "value", "value2", "allow_blank", "dropdown", "error_style", "error_title", "error_message")
CF = ("operator", "value", "value2", "formula", "text", "colors", "color", "thresholds", "threshold_type")
given = lambda o, keys: {k: getattr(o, k) for k in keys if getattr(o, k) is not None}

def copy_block(ws, block, to):                         # to: the first row of the copy
    first, last = map(int, re.findall(r"\d+", block))
    d = to - first
    down = lambda s: re.sub(r"(?<![\w$!.])(\$?[A-Z]{1,3})(\d+)(?![\w(])", lambda m: f"{m[1]}{int(m[2]) + d}", s)
    inside = lambda rng: all(first <= int(n) <= last for n in re.findall(r"\d+", rng))
    for c in ws.cells(block, include_styled=True):
        ws.copy_style(c.ref, down(c.ref))
        if c.formula:
            ws.set_formula(down(c.ref), down(c.formula))
        elif c.value is not None:
            ws.set_value(down(c.ref), c.value)
    for r in ws.row_dimensions:                        # r.row counts from 0
        if r.height and inside(str(r.row + 1)):
            ws.set_row_height(str(r.row + 1 + d), r.height)
    for v in [v for v in ws.validations if inside(v.range)]:
        ws.set_validation(down(v.range), v.type, **given(v, VAL))
    for c in [c for c in ws.conditional_formats if inside(c.range)]:
        ws.add_conditional_format(down(c.range), c.rule, **given(c, CF), **c.style)

wb = Workbook("ledger.xlsx")
ws = wb.sheet("Ledger")
copy_block(ws, "A3:H12", 15)                           # rows 3-12 to rows 15-24
ws.write("A26", [["Build", None, None, None, Formula('SUMIFS(E16:E23,B16:B23,"Build")')]])
wb.save("ledger-block.xlsx")
```

**Read styles compactly**, one line per cell (`--json` is about 40 fields a cell); widths and heights are
`ox xlsx grid ledger.xlsx --sheet Ledger`.

```python
from oxoffice.xlsx import Workbook
ws = Workbook("ledger.xlsx").sheet("Ledger")
for c in ws.cells("A3:H4", include_styled=True):
    s = c.style
    print(c.ref, c.number_format, s.font.name, s.font.size, "bold" if s.font.bold else "-",
          s.fill.foreground.rgb if s.fill.foreground else "-", s.border.bottom.style, s.alignment.horizontal)
```

**Update the user's own workbook in place**, only when they ask for that file itself: save to a temporary path (the
input's extension), check, replace (`wb.save(path, overwrite_source=True)` does it in one step, unchecked).

```python
from oxoffice.xlsx import Workbook
wb = Workbook("ledger.xlsx")
wb.sheet("Ledger").set_value("C4", 3)                  # the edits
wb.save("ledger.new.xlsx")
```

```bash
ox xlsx diff ledger.xlsx ledger.new.xlsx               # exactly what was meant? (not styles, heights, validations: read those)
ox xlsx render ledger.new.xlsx --sheet Ledger --pages 1 -o look      # look at the PNG
mv ledger.new.xlsx ledger.xlsx                         # when both are right
```

