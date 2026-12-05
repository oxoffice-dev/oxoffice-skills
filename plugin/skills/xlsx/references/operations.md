# xlsx: what to use for what

The whole table of operations of the xlsx skill: for each task the CLI, the Python and what to know. `oxoffice` below
is `ox`; Python runs with `oxpy`. Signatures: `cli.md`, `python-api.md`; tested examples: `examples.md`. Not
everything is listed: before concluding that oxoffice cannot do it, `grep -ni WORD` its stubs (`_native.pyi`, beside
`oxpy -c "import oxoffice.xlsx as m; print(m.__file__)"`) and `ox xlsx CMD --help`.

| Task | CLI | Python | Notes |
|---|---|---|---|
| Sheets, used ranges | `oxoffice xlsx inspect [--json] F` | `wb.sheets`, `wb.sheet("Name")`, `ws.name/index/state/kind/used_range`, `used_range_including_styled`, `wb.date1904` | `--json`: `sheets[]` with `name`, `sheet` (from 1), `used_range`, `state`, `objects` (`tables`, `validations`, `conditional_formats`, `hyperlinks`); `wb.sheet(name)` raises `KeyError` for no such sheet |
| Whole workbook as text | `oxoffice xlsx text [--sheet S] F`, `--markdown`, `--json` | `wb.to_markdown()` | Markdown keeps each value's address |
| One sheet as CSV | `oxoffice xlsx csv F --sheet S [--raw] [--delimiter tab] [--bom] -o OUT` | `ws.to_csv(raw=False, delimiter=",")` | displayed texts, or stored values with `--raw` (dates as serials) |
| Cells, formulas, styles | `oxoffice xlsx cells F RANGE [--sheet S] [--json [--compact]] [--styled]` | `ws.cell("B3")`, `ws.cells(range, include_styled=True)`, `ws.values(range, text=False)`, `cell.style.to_dict(compact=False)` | JSON key of the address: `ref` (also `cell.ref`); `value`, `text`, `formula`, `stored_formula`, `number_format`, `style`, `stale`, `datetime`; `--styled` adds empty styled cells; `cell.style` is an object (`.font.size`, `.font.bold`, `.fill.foreground.rgb`, `.border.bottom.style`, `.alignment.horizontal`, `.number_format`), not a dict: no `style["font"]`; `.fill.foreground` is `None` without a fill; `style.to_dict()` is the record `--json` prints; **`--compact`** (`to_dict(compact=True)`) prints one cell per line, without null keys, with `style` flat under the `set_style` keywords (`bold`, `font_size`, `fill`, `border` + `border_color`, `horizontal`..., so `ws.set_style(range, **record)` writes it back), plus the read-only `fill_pattern*`, `fill_gradient`, `underline_style`, `style_name` |
| Merged ranges, notes, threads | `oxoffice xlsx comments F [--sheet S] [--json]` | `ws.merged_ranges`, `ws.comments` | |
| Write notes, threads | `oxoffice xlsx comment F add\|thread\|reply\|edit\|resolve\|reopen\|remove CELL [TEXT] [--author A] [--at T] -o OUT`; map `comment`, `reply`, `edit_comment` | `ws.add_note(cell, author, text, width=, height=)`, `add_thread`, `reply`, `edit_comment`, `resolve`, `remove_comment`, `set_note_size` | a thread is dated by the clock unless `--at`/`at=`, in UTC (a `datetime` with a time zone is converted) |
| Threads after a save by Excel or Google Sheets | `oxoffice xlsx repair-threads F -o OUT [--json]` | `wb.repair_threads()` → how many it changed | see "Comments in Excel and Google Sheets" below |
| Hyperlinks, rich text | `cells --json` (`hyperlink`, `runs`); map `hyperlink`, `remove_hyperlink`, `rich_text` | `cell.hyperlink`, `ws.set_hyperlink(range, target, location=)`, `remove_hyperlink`; `cell.runs`, `ws.set_rich_text(cell, ["a ", ("b", {"bold": True})])` | `target` a URL or file, `location` a place (`Sheet2!A1`); `set_value` makes a rich cell plain |
| Grid lines, tab colour, page setup, print | `inspect --json F`; map `show_gridlines`, `tab_color`, `page_setup`, `print_area`, `print_titles`, `active_sheet` | `ws.show_gridlines = False`, `ws.tab_color = "1F77B4"`, `ws.set_page_setup(orientation=, fit_to_width=, fit_to_height=, odd_footer="&CPage &P")`, `ws.set_print_area("A1:H20")`, `ws.set_print_titles(rows="1:2")`, `wb.active_sheet = "Summary"`, `ws.page_setup` | paper is an id (1 Letter, 9 A4); scale or fit, not both; margins and breaks read only |
| Document properties | `inspect --json F` (`metadata`, `app_properties`, `custom_properties`); map `core_properties`, `app_properties`, `custom_property` | `wb.core_properties.title = "Q3"`, `wb.app_properties.company`, `wb.custom_properties.set(name, v)` | a save keeps `modified` and `last_modified_by`: set them |
| Calculate | `oxoffice xlsx calc F [-o OUT]`; `--no-calc` on writers | `wb.recalculate(everything=False, now=None)` → `computed`, `changed`, `skipped`, `cycles`; `wb.calculation` | rule 2 of SKILL.md; `cell.stale` and "Recalculation: asked on open" in `inspect` appear only while a formula is skipped or an edit is deferred, without them every value is current; `TODAY` and `NOW` read the clock (`--now`) |
| Sheets | `oxoffice xlsx sheet F add\|rename\|remove\|move\|hide\|show ARGS -o OUT` | `wb.add_sheet(name, at=)`, `rename_sheet`, `remove_sheet`, `move_sheet(name, to)`, `set_sheet_state` | references follow; a removed sheet leaves `#REF!` |
| Rows, columns | `oxoffice xlsx insert-rows\|delete-rows F 5:6 [--sheet S] -o OUT`, `insert-columns\|delete-columns F C:D`, `copy-rows F 5:9 --to 20 [--overwrite] [--formats-only] [--sheet S] -o OUT`; map `{"copy_rows": "5:9", "to": "20"}` | `ws.insert_rows("5:6")`, `delete_rows`, `insert_columns`, `delete_columns`, `ws.copy_rows("5:9", to="20", insert=True, contents=True)` | every reference, table, merge, note, filter follows; refused whole if it cannot be. `copy_rows` copies whole rows as a block, as Excel's Insert Copied Cells: values and formulas (relative references shift, absolute stay), cell styles, heights, merges inside the rows, and the validations and conditional formats that cover the rows grow over the copy; `insert=False` / `--overwrite` writes over the rows from `to`, `contents=False` / `--formats-only` copies formats only; not copied: notes, links, pictures, shapes, charts, a table (its cells copy as plain cells); `to` strictly inside the rows raises |
| Names, tables | `oxoffice xlsx names F`, `tables F` (`--json`); map `define_name`, `add_table`... | `wb.names`, `wb.define_name(name, refers_to, scope=)`; `ws.tables`, `ws.add_table(name, range, style=, totals_row=)` | the first row of a table is its header (plain text, unique) |
| Validation, conditional formats | map `validation` (`type`, `between`, `value`...), `conditional_format` (`rule`, `style`) | `ws.set_validation(range, type, ...)`, `ws.add_conditional_format(range, rule, ...)` | scales, bars take `thresholds`; `stop_if_true=True` (map key `stop_if_true`; not on scales, bars, icon sets) is Excel's "Stop If True" |
| Merge, hide, group, panes | `oxoffice xlsx merge\|unmerge F RANGE`, `rows\|columns F SPAN hide\|show\|group\|collapse\|level N\|autofit`, `panes F freeze B2\|split X Y\|remove` | `ws.merge(range)`, `hide_rows`, `group_rows`, `collapse_rows`, `freeze_panes("A2")`, `split_panes` | a merge keeps the top-left value and lists what it dropped |
| Filter, sort | `oxoffice xlsx filter F where COL --gt 100 [--and --lt 500]\|set A1:F20\|clear\|remove`, `sort F A1:F20 --header --by C:desc` |  `ws.set_filter(col, Compare(">", 100))`, `ws.sort(range, by=("C", "desc"), header=True)` | rows hide in the same call; `where` also takes `--values A,B [--blanks]`, `--equals`, `--not-equals`, `--ge`, `--le`, `--begins`, `--ends`, `--contains`, `--not-contains`, `--blanks-only`, `--non-blanks`, `--header TEXT` for the column, `--table`; sort moves formulas as copies |
| Widths, heights, autofit | `oxoffice xlsx grid F [--sheet S] [--json]`; `columns F A:C autofit`, `rows F 2:40 autofit` | `ws.set_column_width("A:C", 20)`, `set_row_height("1", 30)`, `ws.column_dimensions`, `row_dimensions`, `hidden_rows`; `ws.autofit_columns("A:C")`, `autofit_rows("2:40")` | characters / points; `grid` measures nothing and prints every sheet unless `--sheet` (repeatable); `row_dimensions[i].row` counts from 0, the CLI's JSON rows from 1 |
| Compare | `oxoffice xlsx diff OLD NEW [--sheet S] [--json] [--exit-code] [--align none] [--form]` | `diff(old, new, form=False)` (`from oxoffice.xlsx import diff`) | sees sheets, cell values and formulas, comments, merges, inserted and removed rows; `--form` (`form=True`) adds the form: cell styles as they look (a restyled block is one range), widths, heights, hidden and outlined columns and rows, validations, conditional formats, note boxes; columns are compared at their address, so an inserted column shows the ones after it as changed. `--json`: `cells[]` (`sheet`, `ref`, `kind` `value`\|`formula`\|`added`\|`removed`, `old`, `new`, `recalculated`), `rows[]` (`kind` `rows_inserted`\|`rows_removed`, `first`, `count`), `sheets[]`, `comments[]`, `merges[]`, `summary` |
| Render | `oxoffice xlsx convert F -t pdf\|png\|jpeg -o OUT`, `render F -o DIR [--sheet S] [--locale fr-FR] [--pages 1,3] [--dpi 150] [--format png\|jpeg\|tiff [--quality 90]] [--transparent] [--json]` | `wb.to_pdf(sheets=["Budget"])`, `wb.render_page_to_png(0, dpi=100, sheets=["Budget"])`, `render_all_pages`, `page_count(sheets=)` (`font_dir=`, `bundled_fonts_only=`, `date=`, `locale="fr-FR"` too) | `--sheet NAME\|N` (repeatable) prints only that sheet: without it every visible sheet is rendered, one image per page; `--font-dir D`, `--bundled-fonts-only` (same output on every machine), `--system-fonts`; `--locale fr-FR` (`locale=`; `en-US` by default, also `en-GB`, `de-DE`, `es-ES`, `it-IT`, `nl-NL`, `pt-PT`, `pt-BR`) draws the decimal and group separators, short dates and month and day names of a workbook in another language, while `text`, `csv`, `cells` and `cell.text` stay en-US; `--date 2026-11-28` is what `&D` prints in a header; a file without cached values (openpyxl) is calculated first; look at the PNG before saying a layout is right |
| Look a call up | `oxoffice xlsx api WORD...` (`api comment`, `api used_range`, `api Worksheet`) | `oxoffice.xlsx.api("comment")` | first, before grepping the references or the stubs: signature, one line, an example |
| One value or formula | `oxoffice xlsx set F CELL VALUE [--sheet S] [--text] [--formula [--stored] [--spill-range R]] -o OUT` | `ws.set_value(cell, v)`, `ws.set_formula(cell, f, stored=False, spill=False)` | `-o` required; `None` clears |
| Many edits in order | `oxoffice xlsx edit F --map edits.json -o OUT [--drop-cached-values]` | `ws.write("A40", [[...], [...]])` | entries: `cell` + `value` / `formula` / `date`; `range` + `style` / `clear`; `columns` + `width`; `rows` + `height`; `freeze`; `sheet` persists to the next entries |
| Styles, formats, clear | `{"range": "A1:G1", "style": {"bold": true, "fill": "FFFF00"}}`, `{"range": "A20:B30", "clear": "contents"}` (or `"formats"`, `"all"`), `{"copy_style": "Template!A1", "to": "B2:B9"}` | `ws.set_style(range, bold=, font_size=, fill=, border=, horizontal=, wrap_text=, reset=["fill"], number_format=...)` (every keyword: below), `ws.set_number_format(range, code)`, `ws.clear(range, contents=True, formats=False)`, `ws.copy_style("Template!A1", "B2:B9")`; from a range, `ws.copy_style("A5:H5", "A20:H22")` tiles it (the target the same shape or a whole multiple) | colours `RRGGBB`; only given parts change; one side `border_top="thin"` (`"none"` clears); `fill="none"`, `font_color="auto"`, `reset=[...]` put parts back; `A:C` styles the column |
| CSV into a sheet | `oxoffice xlsx import-csv F CSV --sheet S --at A1 [--text] -o OUT` | `ws.import_csv(text, at="A1", infer=True)`, a file as `ws.import_csv(Path("f.csv"))` | a `str` is the CSV text, never a path; an empty field clears its cell; `=x` stays text |
| New workbook | `oxoffice xlsx new [--sheet NAME]... -o OUT` | `Workbook()`, `Workbook(sheets=["Data", "Summary"])`, `wb.add_sheet(name)` | |
| Open, save, password | `OXOFFICE_PASSWORD=... oxoffice xlsx csv F`; `--encrypt -o OUT` writes a protected one (`OXOFFICE_NEW_PASSWORD` if new) | `Workbook(path)`, `Workbook.from_bytes(b)`, `wb.save(out)`, `wb.to_bytes()`; `Workbook.open_encrypted(path, pw)`, `wb.save_encrypted(out, pw)` | the user gives the password; never an argument |
| Errors | exit 1, message on stderr | `oxoffice.xlsx.XlsxError` (`PackageError`, `XmlError`), `ValueError`, `KeyError` for no such sheet | |

`oxoffice` above is `ox`; Python runs with `oxpy`. Signatures: `references/cli.md`, `references/python-api.md`; tested
examples: `references/examples.md`. Before concluding that oxoffice cannot do something, `grep -ni WORD` its stubs
(`_native.pyi`, beside `oxpy -c "import oxoffice.xlsx as m; print(m.__file__)"`) and `ox xlsx CMD --help`.

## Options the table does not repeat

- Every command that writes takes `-o OUT` (required), `--force` (replace an existing output, never the input),
  `--encrypt`, and `--drop-cached-values` (the new file holds no cached value, for LibreOffice to compute); the ones
  that edit cells also `--no-calc` (rule 2 of SKILL.md).
- `ws.set_style(range, *, ...)` takes every one of these keywords, `None` leaving a part as it is:
  `bold`, `italic`, `underline`, `strike`, `font_name`, `font_size`, `font_color`, `font_vertical_align`
  (`superscript`, `subscript`, `baseline`), `fill`, `number_format`, `border` and `border_color` (the four sides),
  `border_left`, `border_right`, `border_top`, `border_bottom`, `border_diagonal`, each with its colour
  `border_left_color`, `border_right_color`, `border_top_color`, `border_bottom_color`, `border_diagonal_color`,
  `border_diagonal_up`, `border_diagonal_down`, `horizontal`, `vertical`, `wrap_text`, `shrink_to_fit` (excludes
  `wrap_text`), `indent`, `text_rotation` (0 to 180, 255 vertical), `reading_order`, `locked`, `hidden` (the
  protection of the cell), and `reset=[...]`, a list of whole parts (`font`, `fill`, `border`, `alignment`,
  `protection`, `number_format`) put back before the other keys are written. Colours are `RRGGBB`.
- `ws.add_conditional_format` takes the same style keywords except font name and size, alignment and the diagonal
  (`references/python-api.md`); its `ConditionalFormat.style` reads back a dict of the parts the rule sets, borders
  included.
- The CLI JSON outputs (`inspect`, `cells`, `diff`, `calc`, `grid`, `comments`, `text`, `render`): their keys are in
  `cli.md`, "Output shapes".

## Comments in Excel and Google Sheets

oxoffice writes each thread in the form Excel reads and in the one Google Sheets reads, and reads both; each
application keeps only its own when it saves the `.xlsx` (what each one loses: `ox limitations xlsx`,
`xlsx-threads-google-sheets`).

- **Repair right after opening** a workbook that people also open in Excel or Google Sheets: `wb.repair_threads()`
  (CLI `ox xlsx repair-threads F -o OUT [--json]`), before the other edits. It returns how many threads it changed;
  a file that needs nothing gives 0 and saves the same bytes, so the call is safe every time. Every thread then
  shows in both with the authors, dates and replies the file still holds.
- **Calls that repair on their own**: `ws.reply`, `ws.edit_comment` and `ws.remove_reply` repair the thread they
  touch, and `ws.resolve` a thread that Google Sheets saved. The other threads of the workbook wait for
  `repair_threads`.
- **A discussion is a thread**, not a note: `ws.add_thread(cell, author, text)`, then `ws.reply(cell, author,
  text)`; Google Sheets shows the authors of both.
- **Resolving**: when the file must keep a thread, reply in Google Sheets instead of resolving it there, and
  resolve it with `ws.resolve(cell)` or in Excel (why, and what neither application gives back: the limitation).

## When oxoffice cannot do a step

`ox limitations xlsx` (`oxoffice.limitations("xlsx")`; `ox limitations --json`: under `.limitations`) lists what this
build cannot do yet, each with its workaround and issue. When a step is blocked: search the stubs, `--help` and the
limitations, and say so in one line; use the workaround, or do **that step only** with the built-in `xlsx` skill
(openpyxl) on a copy of the file oxoffice saved, re-read the result with oxoffice, and report the gap unless it is
listed. openpyxl drops what it does not model (rule 7 of SKILL.md) and **every cached value** (`ox xlsx calc F -o
OUT` writes them back): tell the user first when the workbook holds any of these (`unzip -l` the two files shows
which parts went).

## Reporting a bug or a missing feature

When oxoffice fails, refuses, loses data, shows a wrong value, or lacks an API you needed, and the limitations do not
list it: reduce it to a **neutral reproduction**, a short script that builds its own input and prints the wrong
result next to the expected one, never the user's workbook, figures, names or paths. Ask the user, then write it as
`oxoffice-findings/YYYY-MM-DD-<slug>.md` in the working folder (what, expected, observed, the script, `ox
--version`: a later version may be the cause), or give it in the reply. Do not open issues yourself.
