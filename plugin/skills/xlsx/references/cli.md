# oxoffice xlsx CLI reference

`ox xlsx <command>`, with `ox` from SKILL.md's Setup (here written `oxoffice xlsx`). Exit codes: 0 success; 1 error,
with the message on stderr; 2 bad command line; 3 `render` or `convert` with `--strict` when the render left something out, after writing; 101 an internal panic (report it). Sheets are named, or numbered from
1 (`--sheet NAME|N`); without `--sheet` a command takes the first visible worksheet, except `text` and `comments`,
which take every sheet. A cell or range may carry its sheet (`'Q1 notes'!B3`, `Budget!A1:C10`) or take `--sheet`.
Ranges: `B3`, `A1:C10`, `A:C` (whole columns, clipped to the used range), `2:5`.

**Outputs.**

| Commands | An existing output |
|---|---|
| every writing command (`new`, `set`, `edit`, `import-csv`, `comment`, `sheet`, `repair-threads`, `insert-rows`, `copy-rows` and the other row and column commands, `merge`, `unmerge`, `rows`, `columns`, `outline`, `panes`, `filter`, `sort`; `-o` required), `calc -o`, `csv` (`-o` optional: stdout without it), `convert` | refused, exit 1, "output already exists ... (pass --force to replace it)"; `--force` replaces an existing output, never the input ("output is the input file") |

Every writing command saves the extension it is given as the workbook class (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`)
and does not check it against the input: write `.xlsx` for a `.xlsx` input. `--json` prints what was done
(`operation`, `output`, `sheet`, `cell` or `edits`, `schema`). Every writing command calculates the formulas it
changed and those that read them (an edit map once, at its end): `--no-calc` (on `set`, `edit`, `import-csv`) keeps
the old cached values. `--drop-cached-values` goes with every writing command (not `new`): it empties the cached
value of every formula so that LibreOffice computes them on open (a function LibreOffice lacks, such as `LAMBDA`,
then shows an error).

## Reading

| Command | Output |
|---|---|
| `oxoffice xlsx inspect [--json] F` | the file, its class, date system, whether a recalculation is asked, and each sheet: position, name, kind (`worksheet`, `chartsheet`, `dialogsheet`, `macrosheet`), state (hidden ones listed), used range. `--json` adds `active_sheet`, `metadata` (the core properties), `app_properties`, `custom_properties`, and for each sheet `used_range_including_styled`, `show_gridlines`, `tab_color`, page setup (margins, paper, orientation, scale, fit, header and footer, breaks, print area and titles) and `objects` (`hyperlinks`, tables, validations, conditional formats) |
| `oxoffice xlsx text [--sheet S]... F` | the cached values (rule 2 of SKILL.md: those of a skipped formula may be old; `calc F` lists them); per sheet `# NAME` then its rows, tab-separated, the texts Excel displays (empty rows left out: no addresses; use `--markdown` or `cells` when addresses matter) |
| `oxoffice xlsx text --markdown [--sheet S]... F` | `## NAME` and one table per sheet, headed by the column letters, each row led by its number: every value keeps its address. `\|` is escaped, line breaks are `<br>`, chart and dialog sheets are headed without a table |
| `oxoffice xlsx text --json [--sheet S]... F` | `{"date1904", "recalculation_needed", "schema", "sheets": [{"sheet" (from 1), "name", "kind", "state", "used_range", "merged", "comments", "cells": [{"ref", "text", "type" (`text`, `number`, `boolean`, `error`), "value" (a number, a date as its serial), "formula" and `"stale"` when it is a formula}]}]}`; only cells that hold something |
| `oxoffice xlsx csv [--sheet S] [--raw] [--delimiter C\|tab] [--bom] [-o OUT] F` | one sheet from A1 to the end of its used range: CRLF line ends, RFC 4180 quoting; the displayed texts, or `--raw` the stored values (shortest number, dates as serials, `TRUE` / `FALSE`, error codes) |
| `oxoffice xlsx cells [--sheet S] [--json [--compact]] [--styled] F RANGE` | the cells that hold something, `REF<TAB>text<TAB>=formula`; `--styled` adds the cells the sheet writes with a style and no value (a bordered empty body; whole rows and columns are then clipped to `used_range_including_styled`; a styled row or column is not a cell: `grid` lists it). `--json`: `{"name", "sheet", "range", "merged", "cells": [...]}`, each cell with `ref`, `type`, `value`, `text`, `formula` (as Excel displays it), `stored_formula` (`_xlfn.XLOOKUP(...)`), `formula_kind` (`shared`, `array`, `data_table`, null), `array_range`, `stale`, `number_format` and the resolved `style` (`font`, `fill`, `border`, `alignment`, `protection`, colours as `rgb` with their source), `hyperlink` (`range`, `target`, `location`, `tooltip`, `display`, or null) and, on a rich text cell only, `runs` (`text`, `font`, `family`, `charset`, `scheme`). `--compact` (with `--json`): one cell per line, no key that is null, `style` one flat object of the parts that differ from the default, under the `set_style` keywords (see Output shapes) |
| `oxoffice xlsx comments [--sheet S]... [--json] F` | notes and comment threads: `Sheet!REF (note\|thread) Author: text`, replies indented. `--json`: per sheet `comments` with `ref`, `kind`, `author`, `date` (threads only), `text`, `resolved`, `replies` |
| `oxoffice xlsx grid [--sheet S]... [--json] F` | per sheet the default column width and row height, each column run's width (characters), each row's height (points) and outline level, and the hidden rows, each hidden `by filter` (what `SUBTOTAL` 1 to 11 leave out) or `by manual`. What the file stores: nothing is measured |
| `oxoffice xlsx names [--json] F`, `tables [--json] F` | defined names with their scope and formula; tables with sheet, range and columns |
| `oxoffice xlsx diff [--sheet S]... [--align auto\|none] [--form] [--json] [--exit-code] OLD NEW` | what changed: sheets (added, removed, renamed, moved, state), cells (added, removed, value, formula; `recalculated` when only a producer's cached value differs), comments (added, removed, text, replies, resolved), merged ranges, inserted and deleted rows (aligned, so the cells below are not all changes); `--form` adds the form, one line a change (`B3:C7  style changed  bold false -> true`): cell styles as they look, widths, heights, hidden and outlined columns and rows, the default sizes, validations, conditional formats, note boxes, columns compared at their address. Exit 0; with `--exit-code` 1 when they differ; 2 on an error. At most 100,000 changes are listed, the summary counts all |
| `oxoffice xlsx api WORD... [--all] [--json]` | the Python names that match all the words, each with signature and one line (`api comment`, `api used_range`, `api Worksheet`); look a call up here before reading the references |

A file that is not a workbook is refused with its way out (`.xls`, `.xlsb`, `.ods`, a Word or PowerPoint file).

**Passwords.** A password-protected workbook is opened by every command that reads one when `OXOFFICE_PASSWORD` is
set (without it: an error naming the variable; a wrong one: `invalid password`; Python: `Workbook.open_encrypted`).
`--encrypt` (a global flag, before or after the command) protects the workbook the command writes, with the password
in `OXOFFICE_NEW_PASSWORD`, else `OXOFFICE_PASSWORD`; a CSV, PDF or image output refuses it. There is no password
argument, so it never reaches the shell history: the user gives it, set it in the environment of that one command
(`OXOFFICE_PASSWORD=... oxoffice xlsx set F A1 5 --encrypt -o OUT`).

## Writing

```bash
oxoffice xlsx new [--sheet NAME]... -o OUT [--force] [--json]      # Sheet1 when no --sheet
oxoffice xlsx set F CELL VALUE [--sheet S] [--text | --formula [--stored] [--spill | --spill-range J2:J5]] [--no-calc] -o OUT
oxoffice xlsx import-csv F CSV [--sheet S] [--at A1] [--text] [--no-calc] -o OUT
oxoffice xlsx edit F --map edits.json -o OUT [--no-calc] [--drop-cached-values] [--json]
```

`new` makes Calibri 11 under the Office 2013-2022 theme, the same bytes every time; a `.xltx`, `.xlsm` or `.xltm`
extension makes a template or a macro-enabled workbook.

`set` writes one cell. `VALUE` is read as a CSV field: a number (no leading zero, at most 15 significant digits),
`TRUE` / `FALSE`, a date `YYYY-MM-DD` with a time or not, an empty text clears the cell, any other text as it is;
`--text` keeps it text whatever it looks like (`007`); `--formula` makes it a formula as Excel displays it (an
`=` is accepted), `--stored` as the file stores it. `--spill` writes a dynamic array formula over the range its calculated result fills
(`SEQUENCE(B1)`, `TEXTSPLIT(A1,",")`, `MAP(A2:A9,LAMBDA(x,x*2))`, `GROUPBY(...)`: Google Sheets spills them too). A formula that is not calculated
(`--no-calc`, a function or argument outside the supported ones) takes the range its text gives (`SORT(A2:A10)`, `UNIQUE(A2:A10)`),
else it is stored on its cell alone (Excel spills it, Google Sheets shows its first value); `--spill-range J2:J5` names
the range from the cell, other cells empty, which Google Sheets spills too. A value that starts with `-` and is not a number goes last, after `--`
(`set F A1 --formula -o OUT -- -A1*2`). A formula Excel would repair (`=1+`, a `;` separator) is refused with the
reason; the check is syntax and argument counts, not function or sheet names (`SUM(Nope!B2)` is written and reads `#REF!`), and a
sheet name with a space is quoted: `'Q1 notes'!B2`.

`import-csv` writes the rectangle the CSV covers from `--at`, an empty field clearing its cell. UTF-8, a byte order
mark skipped. Fields are typed strictly (number, boolean, date, else text; a leading `=` stays text: a CSV holds no
formula); `--text` keeps every field text.

`edit` applies a JSON array of edits in order, all or nothing; a refusal names the entry, counted from 0, and writes
nothing. Each entry does one thing:

| Entry | Does |
|---|---|
| `{"cell": "B2", "value": 3}` | a number, a string, `true`, `false`, or `null` (clears the content); a string is never a formula |
| `{"cell": "D2", "formula": "B2*C2"}` | a formula; `"stored": true` for the stored form, `"spill": true` or `"spill": "J2:J5"` for a spilling one |
| `{"cell": "E2", "date": "2026-01-05"}` | a date, a date and time (`2026-01-05 14:30:00`) or a time |
| `{"cell": "B3", "rich_text": ["plain ", {"text": "bold", "bold": true, "font_color": "C00000"}]}` | rich text, each run a string or an object with `text` and the parts of a font (`bold`, `italic`, `underline`, `strike`, `vertical_align`, `font_name`, `font_size`, `font_color`, `family`, `charset`, `scheme`); a part left out is not set; a `value` over it makes the cell plain |
| `{"range": "A1:F1", "style": {"bold": true, "fill": "FFFF00"}}` | changes the parts given: `bold`, `italic`, `underline`, `strike`, `font_name`, `font_size`, `font_color` (`auto`), `fill` (`none`), `border` (`thin`, `medium`, `thick`, `double`, `none`: the four sides), `border_color`, one side `border_left`, `border_right`, `border_top`, `border_bottom` and `border_diagonal` (with `_color`; `border_diagonal_up`, `border_diagonal_down`), `horizontal`, `vertical`, `wrap_text`, `shrink_to_fit`, `indent` (0 to 250), `text_rotation` (0 to 180, or 255 for vertical text), `reading_order` (0, 1, 2), `number_format`, `font_vertical_align` (`superscript`, `subscript`, `baseline`), `locked`, `hidden`, `reset` (a list of `font`, `fill`, `border`, `alignment`, `protection`, `number_format`: whole parts back to the workbook's first cell format, before the other keys are written) |
| `{"range": "C2:C8", "number_format": "0.00"}` | a number format code (`yyyy-mm-dd`, `#,##0.00`, `0%`) |
| `{"range": "A20:B30", "clear": "contents"}` | `contents`, `formats` or `all` |
| `{"copy_style": "Template!A1", "to": "B2:B10"}` | gives the cells of `to` (a range, `C:E`, `2:5`) the whole style of one cell, of this sheet or of another (`Template!A1`, `'My Sheet'!A1`): the same record, no value touched, merges and conditional formats not copied; a cell of another workbook is refused. `copy_style` may be a range (`"A5:H5"`): `to` is then a range of the same shape or a whole multiple of it, and the pattern tiles |
| `{"copy_rows": "5:9", "to": "20"}` (`"insert": false`, `"contents": false`) | copies whole rows as a block, as `oxoffice xlsx copy-rows` below |
| `{"add_sheet": "Summary"}` | a sheet after the others; it becomes the sheet of the entries after it |
| `{"columns": "A:C", "width": 20}` | widths in characters (above 0, at most 255) |
| `{"rows": "2:5", "height": 30}` | heights in points (at most 409.5) |
| `{"freeze": "B2"}` or `{"freeze": null}` | freezes the rows above and the columns left of a cell, or removes the panes |

An entry names its sheet with `"sheet"` (a name, or a number from 1) and otherwise takes the sheet of the entry
before it, the first entry the first visible worksheet: put `"sheet"` on the first entry of each sheet. A style of a
range of cells writes at most 1,000,000 of them, of whole rows at most 100,000 rows.

What Excel would repair is refused with a plain message: a value under a merged range other than its first cell, a
cell of an array formula written alone, a table header that would no longer name its column, a cell of a pivot
table, a sheet name Excel rejects.

### More edit entries

The same map takes the entries below. Each acts on the sheet of the entry.

| Entry | Does |
|---|---|
| `{"rename_sheet": {"from": "Old", "to": "New"}}`, `{"remove_sheet": "Old"}`, `{"move_sheet": "Old", "to": 1}`, `{"sheet_state": "Old", "state": "hidden"}`, `{"add_sheet": "S", "at": 2}` | sheets; state `visible`, `hidden` or `veryHidden`; every reference follows |
| `{"insert_rows": "5:6"}`, `{"delete_rows": "5"}`, `{"insert_columns": "C:D"}`, `{"delete_columns": "C"}` | rows and columns |
| `{"merge": "A1:C2", "across": false}`, `{"unmerge": "A1:C2"}` | merges |
| `{"rows": "3:5", "hidden": true}`, `{"rows": "3:8", "group": true}`, `{"columns": "B:D", "collapse": true}`, `"level": 2`, `"reset": true`, `"autofit": true` | hide, group, collapse (`false` ungroups, expands), outline level, back to automatic, fit to the content |
| `{"panes": "split", "x": 120, "y": 40}`, `{"panes": null}` | a split view (points); `freeze` as above |
| `{"define_name": "Rate", "refers_to": "Budget!$B$15", "scope": "Budget"}`, `{"remove_name": "Rate"}`, `{"rename_name": "Rate", "to": "Tax"}` | defined names (a workbook name without `scope`); formulas follow a rename |
| `{"add_table": "Costs", "range": "A3:H11", "style": "TableStyleMedium2", "totals_row": true}`, `{"resize_table": "Costs", "range": "A3:H20"}`, `{"rename_table": "Costs", "to": "Spend"}`, `{"rename_table_column": "Costs", "from": "Qty", "to": "Units"}`, `{"table_style": "Costs", "style": null}`, `{"set_totals_row": "Costs", "on": false}`, `{"remove_table": "Costs"}` | tables: the first row of the range holds the column names (plain text, unique); the totals row goes under the range (`Total`, then a `SUBTOTAL`), so that row must be free; `remove_table` keeps the cells |
| `{"validation": "H4:H11", "type": "list", "value": "Open,Done"}`, `{"validation": "C4:C11", "type": "whole", "between": [0, 500], "error_message": "..."}`, `{"remove_validation": "C4:C11"}` | data validation; `type`: `whole`, `decimal`, `list` (`"a,b,c"` or `"=$D$1:$D$5"`), `date`, `time`, `textLength`, `custom`; `operator`, `value`, `value2`, `allow_blank`, `dropdown`, `error_style`, `input_title`, `input_message`, `error_title`, `error_message` |
| `{"conditional_format": "E4:E11", "rule": "cellIs", "operator": "greaterThan", "value": "10000", "style": {"bold": true, "fill": "FFC7CE"}}`, `{"remove_conditional_format": "E4:E11", "priority": 2}` | `rule`: `cellIs`, `expression` (`formula`), `containsText`, `notContainsText`, `beginsWith`, `endsWith` (`text`), `duplicateValues`, `uniqueValues`, `top10` (`rank`, `percent`, `bottom`), `aboveAverage` (`below`), `colorScale` (`colors`), `dataBar` (`color`), `iconSet` (`icons`); scales, bars and icon sets take `thresholds` of `threshold_type` (`num`, `percent`, `percentile`, `formula`): one per colour, two for a bar (`["min", 0, "max"]`, `[0, 1]`); a style has no font name, size, alignment or diagonal; a border takes one side with its colour (`border_bottom`, `border_bottom_color`); `"stop_if_true": true` is Excel's "Stop If True" (refused on a scale, a bar or an icon set) |
| `{"comment": "B2", "text": "Check", "author": "Ann"}` (a note; `"thread": true`, `"at": "2026-11-23 09:10"` for a thread; `"width"`, `"height"` in points size its box), `{"reply": "B2", "text": "...", "author": "Bob"}`, `{"edit_comment": "B2", "text": "..."}`, `{"resolve": "B2", "resolved": false}`, `{"remove_comment": "B2"}`, `{"remove_reply": "B2", "index": 0}` | notes and threads |
| `{"hyperlink": "B2", "target": "mailto:ann@example.org", "tooltip": "Write to Ann"}`, `{"hyperlink": "B2:C2", "location": "Sheet2!A1", "display": "Totals"}`, `{"remove_hyperlink": "B2"}` | links: `target` is an address outside the workbook, as the file stores it (no scheme added), `location` a place of the workbook (`Sheet2!A1`, a name), both a place of another file; a link on exactly the same cells is replaced; the cells' text and look stay |
| `{"show_gridlines": false}`, `{"tab_color": "1F77B4"}` (`null` removes it), `{"page_setup": {"paper_size": 9, "orientation": "landscape", "scale": 80}}`, `{"page_setup": {"fit_to_width": 1, "fit_to_height": 0}}` | the sheet's look and print setup: `paper_size` is an id (1 Letter, 9 A4), `orientation` `portrait`, `landscape` or `default`, `scale` 10 to 400 or a fit to that many pages across and down (0: as many as it takes), never both; margins and breaks stay read only |
| `{"page_setup": {"odd_header": "&CReport", "odd_footer": "&RPage &P of &N"}}` | headers and footers: `odd_header`, `odd_footer`, `even_header`, `even_footer`, `first_header`, `first_footer` (Excel's `&L` `&C` `&R` sections and codes as given, at most 255 characters, `""` removes one) and the flags `different_odd_even`, `different_first`, `scale_with_doc`, `align_with_margins`; the even and first texts print only with their flag |
| `{"print_area": "A1:B10"}` (or a list of ranges, `null` clears it), `{"print_titles": {"rows": "1:2", "columns": "A:B"}}` (`null` clears them), `{"active_sheet": "Summary"}` | what prints, what repeats on every page (what is not given is cleared), and the tab the workbook opens on (a name or a number from 1, a visible sheet). `define_name` refuses the built-in `_xlnm.*` names: use these |
| `{"core_properties": {"title": "Q3", "author": "Ada", "keywords": null}}`, `{"app_properties": {"company": "Acme", "manager": "Ada"}}`, `{"custom_property": "Project", "value": "Falcon"}` or `{"custom_property": "Due", "date": "2026-12-01"}`, `{"remove_custom_property": "Project"}` | document properties, the workbook's own (no `sheet`): a field set to `null` is removed; core fields `title`, `creator` (or `author`), `subject`, `description`, `keywords`, `last_modified_by`, `category`, `content_status`, `identifier`, `language`, `revision`, `version`, and the dates `created`, `modified`, `last_printed` (UTC); a custom value is a string, a number or a boolean; a save never changes `modified` or `last_modified_by`; the custom properties of a Strict workbook read as none and refuse an edit (save it as Transitional) |
| `{"autofilter": "A1:F20"}`, `{"filter": "C", "gt": 100, "and_lt": 500}`, `{"filter": "C", "values": ["a", "b"]}`, `{"filter": "C", "clear": true}`, `{"filter": null}` | filters (`eq`, `ne`, `gt`, `ge`, `lt`, `le`, `begins`, `ends`, `contains`, `not_contains`, the second with `and_` or `or_`; `blanks_only`, `non_blanks`); `"table"` for a table's |
| `{"sort": "A1:F20", "by": [{"column": "C", "descending": true}, {"header": "Name"}], "header": true}`, `{"sort": true, "table": "Costs", "by": [...], "header": true}` | sort; `"filter": true` for the sheet's filter |

## Calculating

`oxoffice xlsx calc F [--all] [--now T] [--exit-code] [--json] [-o OUT]` recomputes every formula (`--all` also lists
the volatile ones: `TODAY`, `NOW`, `RAND`) and prints how many were checked, differ and were skipped, each skipped one
with its reason and the circular references; with `-o` it writes the computed values. A number is the same when the computed one, rounded to the digits the cache is written with (10 at least), is the
cache (`1.666666667` for 5/3 is no difference, `--exit-code` stays 0). `--now 2026-11-28T10:00:00` sets the clock. `--json`: `checked`, `computed`, `differences`, `skipped`, `cycles`.

The 110 supported functions: **math** `ABS CEILING FLOOR INT MOD POWER PRODUCT RAND ROUND ROUNDDOWN ROUNDUP SQRT
TRUNC`; **aggregates** `SUM SUMIF SUMIFS SUMPRODUCT SUBTOTAL AVERAGE AVERAGEIF COUNT COUNTA COUNTBLANK COUNTIF
COUNTIFS MAX MAXIFS MIN MINIFS MEDIAN`; **logic** `IF IFS IFERROR IFNA AND OR NOT SWITCH TRUE FALSE`; **text** `CONCAT CONCATENATE TEXTJOIN
LEFT RIGHT MID LEN LOWER UPPER TRIM SUBSTITUTE FIND SEARCH TEXT VALUE`; **lookup** `VLOOKUP HLOOKUP XLOOKUP INDEX
MATCH CHOOSE ROW COLUMN OFFSET INDIRECT`; **dates** `DATE DAY MONTH YEAR TODAY NOW EDATE EOMONTH WEEKDAY WORKDAY WORKDAY.INTL NETWORKDAYS NETWORKDAYS.INTL`;
**information** `ISBLANK ISERROR ISERR ISNA ISNUMBER ISTEXT ISNONTEXT ISLOGICAL ISREF ISFORMULA FORMULATEXT N NA`; **dynamic arrays** `SORT SORTBY FILTER UNIQUE
SEQUENCE TRANSPOSE LET EXPAND TEXTSPLIT LAMBDA ISOMITTED MAP BYROW BYCOL REDUCE SCAN MAKEARRAY GROUPBY PIVOTBY`.
Any other (`STDEV`, `RANK`, `LARGE`, financial and engineering functions, `XMATCH`, `DATEDIF`, `RANDARRAY`, `VSTACK`) is skipped:
it keeps its old value, and so does every formula that reads it. So is an argument not supported: `EXPAND` with a size
read from a blank cell, `GROUPBY` and `PIVOTBY` with subtotals, generated field headers, an array of functions,
`field_relationship` 1, `relative_to`, `PIVOTBY` with its headers shown or with several value columns or column
fields, a function outside the supported ones inside a `LAMBDA`, a formula whose result is a lambda.

## Sheets, rows, columns

```bash
oxoffice xlsx sheet F add NAME --at 2 -o OUT              # at a position from 1; after the others without --at
oxoffice xlsx sheet F rename OLD NEW -o OUT               # also remove NAME, show NAME
oxoffice xlsx sheet F move NAME --to 3 -o OUT
oxoffice xlsx sheet F hide NAME --very -o OUT             # --very: not even listed by Excel's Unhide
oxoffice xlsx insert-rows F 5:6 [--sheet S] -o OUT        # also delete-rows
oxoffice xlsx copy-rows F 5:9 --to 20 [--sheet S] [--overwrite] [--formats-only] [--json] -o OUT
oxoffice xlsx insert-columns F C:D [--sheet S] -o OUT
oxoffice xlsx delete-columns F C:D [--sheet S] -o OUT     # references to them become #REF!
oxoffice xlsx merge F A1:D1 [--across] [--sheet S] -o OUT     # also unmerge F RANGE
oxoffice xlsx rows F 3:8 group -o OUT                         # also hide show ungroup collapse expand reset level N height H autofit; columns: width W
oxoffice xlsx columns F A:C autofit [--min W] [--max W] [--rows 2:100] -o OUT
oxoffice xlsx outline F --summary-below false --summary-right false -o OUT
oxoffice xlsx panes F freeze B2 -o OUT                        # also split X Y (points), remove
```

Everything that holds a reference follows a sheet, row or column change: formulas (shared and array ones included),
names, tables, merges, validations, conditional formats, links, notes, the filter, panes, breaks, charts (a removed
sheet's references become `#REF!`). A change that cannot be made whole (the last sheet, rows through an array
formula, a table's header cut, content pushed off the sheet) is refused and writes nothing. New rows take the
formats of the row above. `merge` keeps the top-left value and lists on stderr the cells that lost one. `autofit`
measures the text with the render's fonts (a font it lacks gives an estimate) and prints the widths in characters
of the Mac's 6-pixel digit; `grid` and the widths written (`columns F A width 10`) use the digit of the workbook's Normal font (exact for Calibri, Cambria, Arial, Times New Roman and Courier New, an estimate for another; 7 pixels for Calibri 11), so an Arial 12 workbook stores and reads back the width it was given.

## Filter, sort, notes

```bash
oxoffice xlsx filter F set A1:F20 -o OUT                       # the first row is the header; --table T for a table's
oxoffice xlsx filter F show                                    # the range, each column's criterion, the rows it hides
oxoffice xlsx filter F clear C -o OUT                          # without COL: every column
oxoffice xlsx filter F reapply -o OUT                          # --table T; the rows that pass show, the others hide
oxoffice xlsx filter F remove -o OUT                           # --table T; the filter goes, its rows show
oxoffice xlsx filter F where C --gt 100 --and --lt 500 -o OUT  # --header TEXT instead of C; --values a,b [--blanks]; --equals --not-equals --ge --le --begins --ends --contains --or
oxoffice xlsx sort F A1:F20 --header --by C:desc --by name=Region -o OUT     # or --table T, --filter instead of a range; --case-sensitive
oxoffice xlsx comment F add B2 "Checked" --author Ann -o OUT   # also thread, reply, edit, resolve, reopen, remove; --at "2026-11-23 09:10"; --width 300 --height 150 (points)
oxoffice xlsx repair-threads F -o OUT [--json]                 # after a save by Excel or Google Sheets: threads both show
```

A filter hides the rows that do not pass in the same call; editing a cell does not change them until `filter F
reapply`. A sort and `filter where` calculate first when the values are not known current; they refuse only a formula with an unknown function, or a workbook in manual calculation. A sort key is fine after any edit. A sort moves the cells of a
row with their formulas written as if copied, notes and styles; a range is sorted exactly as given. `comment add` is
a note, `thread` a threaded comment (dated by the clock unless `--at`), `edit` changes a note's text or a thread's
first comment, `remove` a note or a whole thread. `--at` is UTC. `repair-threads` changes no comment's text, author
or date; a workbook with nothing to repair is written all the same, with `"repaired": 0`.

## Rendering

```bash
oxoffice xlsx convert F -t pdf [-o OUT.pdf] [--sheet S]... [--locale fr-FR] [--date 2026-11-28] [--font-dir D] [--bundled-fonts-only] [--system-fonts]
oxoffice xlsx convert F -t png [-o OUT.png] [--sheet S]... [--pages 1,3-5] [--dpi 150] [--transparent]      # also jpeg [--quality 90], tiff
oxoffice xlsx render F -o DIR [--sheet S]... [--locale fr-FR] [--pages 1,3-5] [--format png|jpeg|tiff] [--quality 90] [--dpi 150] [--transparent] [--font-dir D] [--bundled-fonts-only] [--system-fonts] [--date 2026-11-28] [--json]
                                                                                              # one file per page: DIR/NAME_page1.png
```

`--sheet NAME|N` (repeatable) prints only that sheet, on `convert` and `render` alike: without it every visible sheet
is rendered, one image per page. `--locale` (en-US by default; en-GB, fr-FR, de-DE, es-ES, it-IT, nl-NL, pt-PT, pt-BR) draws the numbers and
dates as a machine set to that language shows them: decimal and group separators, short dates, month and day names;
`text`, `csv`, `cells` and `cell.text` stay en-US. `--json` lists `outputs` (`path`, `pages`, `bytes`), `format`, `dpi`.

Every visible sheet prints, one after the other, as Excel's own export does: its print area, else its used range, on
its own paper and margins, at its page setup's scale or fit to pages, with automatic page breaks. A multi-page image writes `OUT_001.png`,
`OUT_002.png`. `--date` is what `&D` and `&T` of a header or footer print (never the clock), and what `TODAY` and `NOW` read below.
A workbook that asks Excel to calculate on open, or whose formulas hold no cached value (openpyxl wrote it), is calculated
first on a copy, never the file: its values show, the conditional formats a formula decides apply (`expression`, `cellIs` with a formula,
the rules only the x14 extension holds, but a data bar only the extension holds and a custom icon set are left out with a
diagnostic), and a chart whose references carry no cache is drawn from its cells. A file that
caches every value is drawn with them, volatile ones included (`calc` gives current ones). A chart's title is drawn, the
one it holds or the one Excel makes up; rows without a height are fitted, also under a custom default height (Google Sheets
writes one); notes print after the sheet's pages when its page setup says `cell_comments` `atEnd` (read only), and
`asDisplayed` draws none and says how many; a colour emoji is a missing glyph, named in a diagnostic, and the PDF is still
written. Right-to-left text of a cell is shaped (joined letters, visual order) and a sheet set right to left is mirrored, column A on the right. Diagnostics (an approximated feature, a formula drawn with a stale value) go to stderr. The render is oxoffice's, not Excel's: look at the PNG.

## Output shapes

What an agent parses. Every `--json` carries `"schema": 1`; keys are listed, values are as the name says. Checked
against the release by `tests/check_outputs.py`.

- `cells --json F RANGE`: `{"name", "sheet" (from 1), "range", "merged": [ranges], "cells": [...]}`. A cell is
  `{"ref", "type", "value", "text", "formula", "stored_formula", "formula_kind", "array_range", "stale",
  "number_format", "hyperlink", "style"}`: **the address is `ref`**, not `address`. `style` is
  `{"font": {"name", "size", "bold", "italic", "strike", "underline", "vertical_align", "color"}, "fill": {"type",
  "pattern", "foreground", "background"}, "border": {"left", "right", "top", "bottom", "diagonal": {"style",
  "color"}, "diagonal_up", "diagonal_down"}, "alignment": {"horizontal", "vertical", "wrap_text", "shrink_to_fit",
  "indent", "text_rotation", "reading_order"}, "number_format", "protection": {"locked", "hidden"}, "style_name", "font_size_inherited"}`;
  a colour is `{"rgb", "source", "index", "tint"}` or null. `font_size_inherited` is true when the cell's font writes
  no size and takes the workbook's first font's (Google Sheets writes such fonts): `font.size` reads the same either way.
  `cells --json --compact` prints `{"cells": [one object per line], "merged", "name", "range", "schema", "sheet"}`
  where a cell holds only the keys that say something (`ref`, `type`, `value`, `text`, `style`, `formula`...) and
  `style` is flat, under the `set_style` keywords, only the parts that differ from the default: `font_name`,
  `font_size`, `bold`, `italic`, `underline`, `strike`, `font_color`, `fill` (`RRGGBB`), `number_format`,
  `horizontal`, `vertical`, `indent`, `wrap_text`, `border` with `border_color` (four alike sides) or `border_left`...
  `border_bottom` with `border_<side>_color`, `locked`, `hidden`; what `set_style` cannot write is under its own
  key: `fill_pattern` (with `fill_pattern_color`, `fill_pattern_background`), `fill_gradient`, `underline_style`,
  `style_name`. `ws.set_style(range, **record)` writes the compact record back without those keys; Python
  `cell.style.to_dict(compact=True)` gives it, `to_dict()` the nested record. In Python the same is `cell.style.font.size`,
  `.font.bold`, `.fill.foreground.rgb` (`foreground` is `None` without a fill), `.border.bottom.style`,
  `.alignment.horizontal`, `.number_format`, `.font_size_inherited`: `Style` is an object, `style["font"]` raises `TypeError`.
- `text --json F`: `{"sheets": [{"sheet", "name", "kind", "state", "used_range", "merged", "comments", "cells":
  [{"ref", "text", "type", "value", "formula", "stale"}]}], "date1904", "recalculation_needed"}`.
- `inspect --json F`: `{"file", "class", "date1904", "active_sheet", "recalculation_needed", "metadata",
  "app_properties", "custom_properties", "names", "sheets": [{"sheet" (from 1), "name", "kind", "state",
  "used_range", "used_range_including_styled", "show_gridlines", "tab_color", "page_setup", "objects":
  {"tables", "validations", "conditional_formats", "hyperlinks"}}]}`. A validation lists `range`, `type`,
  `operator`, `value`, `value2`, the allow and show flags and the messages; a conditional format `range`, `rule`,
  `priority`, the rule's parameters and `style` (the parts it sets).
- `diff --json OLD NEW`: `{"sheets": [{"sheet", "kind", "old", "new"}], "cells": [{"sheet", "ref", "kind", "old",
  "new", "recalculated", "old_formula", "new_formula"}], "rows": [{"sheet", "kind", "first", "count"}], "comments":
  [{"sheet", "ref", "kind", "old", "new", "author", "date"}], "merges": [{"sheet", "range", "kind"}], "summary":
  {"sheets", "cells", "comments", "merges", "rows", "recalculated", "truncated"}}`; with `--form` also `"form": [{"sheet",
  "part", "kind", "ref", "changes": {key: [old, new]}}]` and `summary.form` (`part` `format`, `column`, `row`, `style`,
  `validation`, `conditional_format` or `note`; `kind` `changed`, `added` or `removed`). A cell `kind` is `value`,
  `formula`, `added` or `removed`; a row `kind` is `rows_inserted` or `rows_removed` (`first` from 1); a sheet
  `kind` is `added`, `removed`, `renamed`, `moved` or `state`. Empty lists and a zero summary mean no
  difference; `--exit-code` gives exit 1 then.
- `calc --json F`: `{"checked", "computed", "differences": [{"sheet", "cell", "formula", "cached", "computed"}], "skipped": [{"sheet", "cell", "reason"}],
  "cycles", "output"}`.
- `grid --json F`: `{"sheets": [{"sheet", "name", "format": {"default_column_width", "stored_default_column_width", "default_row_height", ...},
  "columns": [{"first", "last" (letters), "width", "stored_width", "hidden", "outline_level", ...}], "rows":
  [{"row" (from 1), "last", "height", "hidden", "hidden_by", "outline_level", ...}], "panes": {"type", "top_left",
  "rows", "columns"}}]}`. Only rows that set a height, a state or a level are listed.
- `comments --json F`: `{"sheets": [{"sheet", "name", "comments": [{"ref", "kind", "author", "date", "text",
  "resolved", "replies"}]}]}`. `repair-threads --json`: `{"operation", "output", "repaired"}`. `tables --json F`: `{"tables": [{"name", "sheet", "range", "style", "header_row",
  "totals_row", "columns": [{"name", "formula", "total"}]}]}`. `names --json F`: `{"names": [{"name", "refers_to",
  "scope", "hidden", "comment"}]}`.

## Known limits

`oxoffice limitations xlsx` lists them with their workarounds (`oxoffice limitations --json`: the same as data, under
`.limitations`). Today: a spilling formula that is not calculated and whose text gives no size shows one value in
Google Sheets (give the range).
