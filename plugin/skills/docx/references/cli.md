# oxoffice docx CLI reference

`ox docx <command>`, with `ox` from SKILL.md's Setup (here written `oxoffice docx`). Every command takes
one file (two for `diff` and `compare`). Exit codes: 0 success; 1 error, with the message on stderr; 2 bad
command line; 3 `render` or `convert` with `--strict` when the render left something out (a picture it could not draw), after writing; 101 an internal panic (report it).

**Outputs.**

| Commands | An existing output |
|---|---|
| `replace`, `comment add/reply/resolve/move/remove`, `revision accept/reject`, `compare`, `toc rebuild`, `font embed/remove/settings`, `sign` (`-o` required) | refused, exit 1, "output already exists": they never overwrite anything, the input included |
| `render` (into `-o DIR`, default the current folder), `convert` (`-o` optional for pdf/md/html and for Markdown or HTML input: default, the input name with the new extension) | refused the same way; `--force` replaces an existing output, never the input. Render into a new, empty folder each time |

**JSON.** `--json` output carries `"schema": 1`. The editing commands that take `--json` print an operation
record: `output`, `scope` and the result (`comment_id`, `main_story_revisions`, `pairs` and `total_count` for
`replace`, `diagnostics`, ...). `validate --json` gives `file`, `valid`, `errors` and `warnings`; `convert --json` and
`render --json` give `file`, `format`, `dpi` (raster) and `outputs` (`path`, `bytes`, the one-based `pages`).
`oxoffice limitations --json` prints `{"schema": 1, "limitations": [...]}`.

**Passwords.** A password-protected file is opened by every command that reads one when `OXOFFICE_PASSWORD` is set
(without it: an error naming the variable; a wrong one: `invalid password`). `--encrypt` (a global flag, before or after
the command) protects the document the command writes, with the password in `OXOFFICE_NEW_PASSWORD`, else
`OXOFFICE_PASSWORD`; a PDF, image or text output refuses it. There is no password argument, so it never reaches the
shell history: the user gives it, set it in the environment of that one command
(`OXOFFICE_PASSWORD=... oxoffice docx replace F -p A -v B --encrypt -o OUT`).

## Reading

| Command | Output |
|---|---|
| `oxoffice docx text F` | plain text, accepted view of tracked changes (insertions in, deletions out; a paragraph or a table row that a tracked deletion removes prints no line): the body first, one line per paragraph, a table row on one line, then every other story (text boxes, headers, footers, footnotes, endnotes, comments), each part under a line such as `--- header (/word/header1.xml) ---`, a part without text left out. A story part that cannot be read is left out with a warning on stderr (exit 0): `validate` names it |
| `oxoffice docx text --json F` | `{"paragraphs": [...], "revision_view": "accepted", "scope": "all-supported-stories", "stories": [...]}`: `paragraphs` holds the body and its tables, as if tracked changes were accepted (a paragraph that a tracked deletion removes is left out, the others keep their `body_index`). Each paragraph: `body_index` (top-level block), `path` (list of `{kind, index}` from the block down to the paragraph, through tables and content controls; `[]` for a top-level paragraph), `style` (style id), `numbering` (`{num_id, level}` or null), `text`, `runs` (`index`, `text`, `formatting`: `bold`, `italic`, `underline`, `strike`, `size_points`, `font`, `color`, `highlight`, `language`, `style`, or null; the text inside smart tags, inline custom XML and simple fields is in `text`, not in `runs`). `stories` lists every other story: `kind` (`text_box`, `header`, `footer`, `footnote`, `endnote`, `comment`), `part_name`, `owner_index`, `items` (`index_path`, `kind`, `style`, `text`). When a story part cannot be read, `scope` is `main` and `stories` is empty |
| `oxoffice docx text F [--range A-B] [--section HEADING] [--grep TEXT [-i] [--context N]] [--numbered] [--json]` | a part of the body instead of all of it (the other stories are left out); the filters combine; body indexes as the rest of the CLI (a table or a content-control block is one); `--numbered` prefixes `[104 Heading1] `. Read a section, not the file |
| `oxoffice docx text --outline F [--json]` | the headings alone: body index, level, style, page (it lays the document out); also takes `--range`, `--section`, `--grep` |
| `oxoffice docx api WORD... [--all] [--json]` | the Python names that match all the words, each with signature and one line (`api bookmark range`, `api Paragraph`); look a call up here before reading the references |
| `oxoffice docx count F TEXT [--json]` | occurrences of a literal, case-sensitive text by story kind (`body`, `header`, `footer`, `footnote`, `endnote`, `comment`), the `total` and the total `outside comments`: what `replace` can reach; a count above what `replace` replaces names text out of its reach, such as a match across the edge of a content control |
| `oxoffice docx inspect [--json] F` | `paragraphs` and `tables` counts, `content_elements`, `styles_used`, `metadata` (title, author, subject, keywords), `word_count`, `character_count` (spaces included), `page_count` (oxoffice's pagination), `pictures` of every story (`relationship_id`, `name`, `description` (the alt text), `title`, `decorative`, `anchored`, `width_emu`, `height_emu`, `content_type`, `story`); content controls: `doc.content_controls()` |
| `oxoffice docx fields list F [--json]` | one line per field of every story: number, simple or complex, where it begins (story, paragraph path, run) and ends when it spans paragraphs, instruction, stored result; `--json` adds `anchor` as `comment list` does; nested fields follow their holder |
| `oxoffice docx layout --json F [--find TEXT \| --body-index N [--path I,J]]` | `--find`: only the paragraphs and tables whose text contains TEXT (those inside a TOC block too), each with `text` and its pages: the page of a text without listing the file; `--body-index N`: that item, a control's paragraphs and tables with it; `--path I,J` with it: one paragraph or table inside the control (the `path` indexes of `text --json`). `body_items`: for each top-level block, `body_index`, `path`, `text` (with a filter), `kind`, `fragments` (`physical_page`, `displayed_page`, `x`, `y`, `width`, `height` in points); a paragraph that a tracked deletion removes has none |
| `oxoffice docx comment list [--json] F` | `comments`: `id`, `author`, `initials`, `date`, `text`, `parent_id`, `resolved`, in package order; with `--json` also `anchor_text` (the accepted-view text the comment covers, paragraphs joined with a newline; null for a reply), `anchor` (`start` and `end`, each with `story_kind`, `part_name`, `owner_index`, `item_kind`, `index_path`, `direct_body_index` and `run_index`, end exclusive; null for a reply), `anchor_issue` (null, or why the anchor could not be read; the comment is still listed) |
| `oxoffice docx revision list [--json] F` | `revisions`: `id`, `kind` (`insertion`, `deletion`, `paragraph-property-change`, `run-property-change`, `section-property-change`, ...: hyphens, where Python's `r.kind` has underscores), `author`, `timestamp`, `text` (the inserted, deleted or reformatted text), `story` (`kind`, `part_name`, `owner_index`): every supported story. The JSON of every command spells its values with hyphens, Python with underscores |
| `oxoffice docx diff A B [--json] [--exit-code] [--form]` | paragraphs that differ in every story, `-` and `+` lines, each labelled with its body position or its story (`[4]`, `[header default, section 1, paragraph 1]`), with the paragraph and table counts of each file. `--json`: `differences` (`change`, `story`, `location_a`, `location_b`, `text_a`, `text_b`) with `added`, `removed`, `changed` counts. Exit 0 whether or not they differ, unless `--exit-code`: 1 when they differ, as `diff` does |
| `oxoffice docx validate F [--json]` | the stored package, a subset of the WordprocessingML schema and the references, not a full schema validation. Package: every XML part (docProps included) must be well-formed XML 1.0 (a control character such as U+0001 is named with its line and column, and opening such a file fails, here and in Python, with `XmlError: OPC package error: /word/document.xml holds U+0001 at line L, column C`: delete the character from that part's bytes with Python's `zipfile`, every other entry copied as it is, then validate again; a truncated header fails, naming the part), a header or footer relationship must point at a header or footer part, and a ZIP that stores one entry name twice is refused at open (`duplicate OPC part name: word/document.xml`). Schema subset, in the body, header, footer, note and comment parts: the order and the allowed children of `w:body`, `w:p` and `w:r`, text where only elements may stand, the `w:jc` and `w:color` values, the `w:id` and `w:author` a tracked change requires, `wp:extent` and `a:ext` sizes, the children `m:rad` requires, deleted text in `w:t` instead of `w:delText`; elements of other namespaces (`mc:`, `w14:`...) are not checked. References: an `r:` id that names no relationship of its part, a footnote or endnote reference to no note, every paragraph, character or table style id used by the stories must be defined, and a comment with no range and no reference anywhere (`invalid comment ownership: comment N is an orphan root with no source range or reference`). Each error names the part and the byte offset; exit 1, on stdout. Warnings (bookmarks sharing an id, which open; empty paragraphs, a paragraph holding only a picture not counted; missing title or author) keep exit 0. What oxoffice writes itself (equations, notes, a Word table of contents with `w14:paraId` inside a block content control) validates |

## Output shapes

What an agent parses. Every `--json` carries `"schema": 1`; keys are listed. Checked against the release by
`examples.md`.

- `text --json F`: `{"paragraphs": [...], "stories": [...], "revision_view", "scope"}`. A paragraph is `{"text",
  "style", "body_index", "path", "numbering", "runs"}`: `path` is empty in the body and a list of `{"index",
  "kind"}` steps in a table cell (`row`, `cell`, then `paragraph`) or a content control (`paragraph`); a run is `{"index", "text", "formatting"}` (`formatting`:
  `bold`, `italic`, `color`, `size_points`...). A story is `{"kind", "owner_index", "part_name", "items": [{"text",
  "style", "kind", "index_path"}]}`.
- `inspect --json F`: `{"file", "paragraphs", "tables", "content_elements", "word_count", "character_count",
  "page_count", "styles_used", "metadata", "pictures", "diagnostics"}`.
- `diff --json A B`: `{"file_a", "file_b", "changed", "added", "removed", "scope", "revision_view",
  "not_compared", "differences": [{"change", "story", "location_a", "location_b", "text_a", "text_b"}]}`. `change`
  is `changed`, `added` or `removed`; a body location is the paragraph number as a string, a story's is
  `header default, section 1, paragraph 1`; the missing side is `null`. It compares paragraph text only, not
  formatting, unless `--form`: then, where the text did not change, run formatting, style, numbering, alignment, indentation and spacing, in `form` and `form_changes`. No difference: an empty `differences`, and with `--exit-code` exit 0.
- `replace --json`: `{"operation", "mode", "output", "pairs": [{"index", "placeholder", "value", "expected",
  "count"}], "total_count"}`; a wrong count is exit 1 with the message on stderr and no output file. In Python
  `doc.replace_all([...])` returns the counts of its pairs as a tuple, `(2, 1)`.
- `count --json F TEXT`: `{"text", "counts": {"body": 1, "header": 1}, "total", "outside_comments"}`.
- `validate --json F`: `{"file", "valid", "errors", "warnings"}`.
- `comment list --json F`: `{"comments": [{"id", "parent_id", "author", "initials", "date", "text", "resolved",
  "anchor_text", "anchor", ...}], "scope"}`.

## Editing

```bash
oxoffice docx replace F -p OLD -v NEW --expect N -o OUT
oxoffice docx replace F --map pairs.json -o OUT [--json]          # [{"placeholder": "{{name}}", "value": "Ada", "expect": 2}, ...]
oxoffice docx replace F --regex -p '(\d{4})-(\d{2})-(\d{2})' -v '$3/$2/$1' --expect N -o OUT
oxoffice docx replace F -p OLD -v NEW --expect N --track-author NAME [--track-timestamp T | --track-undated] -o OUT
```
Literal, run-aware (a match may cross runs; the new text takes the first matched run's formatting). Reaches
the body, its tables, content controls, tracked insertions, simple fields, smart tags and text boxes, headers
and footers with their tables, footnotes and endnotes, counting a header or footer text once per variant part
(default, first page, even) and a Word text box once. A match that crosses the edge of a content control, an
insertion, a simple field or a smart tag is not replaced. Always pass `--expect N`: nothing is written unless
exactly N matches were replaced (without it, any count is written). Occurrences it cannot reach are not in N,
and a literal `replace` refuses, writing nothing, when a paragraph that held the text (outside the comments) still
holds it after the replacement: the error names the pair, how many are left and where. `--allow-unreached`
publishes with the reachable occurrences replaced (not with `--regex`, which is not checked).
`--track-author NAME` writes the replacements as tracked changes by NAME, as Word's tracked Replace All
(each whole match deleted, its value inserted), dated now, at `--track-timestamp` (RFC 3339) or undated with
`--track-undated`; a match in a text box, or an edit tracked changes cannot record, is refused and nothing is
written.
`--map` applies the pairs in order (a later pair sees what an earlier one wrote), all or nothing: a pair whose
`expect` is not met stops with an error naming it ("pair 0: expected 3 replacement(s) of ..., found 2")
and writes nothing. A pair without `expect` writes whatever it finds, nothing included: give every pair its
`expect`. `--json` gives `pairs` (each with its `count` and `expected`) and `total_count`. `--regex` reads the
placeholder as a regular expression and `$1` in the value as its first group.

```bash
oxoffice docx fields update F -o OUT [--now 2026-10-10T09:00:00] [--json]
oxoffice docx fill F --tag client=Acme --tag due=2026-10-31 -o OUT [--json]
oxoffice docx fill F --values values.json [--date-names-fallback LANG] -o OUT [--json]
oxoffice docx meta get [--json] F
oxoffice docx meta set F [--title T] [--author A] [--subject S] [--keywords K] [--description D] [--category C] [--custom NAME=TYPE:VALUE] [--remove-custom NAME] -o OUT [--json]
oxoffice docx images extract F DIR [--json]
```
`fields update` recomputes DATE, TIME (at `--now`, exactly `YYYY-MM-DDTHH:MM:SS`; without it they are left
unresolved), SEQ, REF, FILENAME and the others, then the page fields from oxoffice's pagination
(`update_all_fields`; `--json` lists each field's `evaluations`). `fill` sets body content controls by tag
(`--tag` repeatable), or with `--values` a flat JSON object whose keys are content-control tags or aliases and
legacy form field names (`{"client": "Acme", "Status": "Final", "Signer": "Jane Doe", "Agree": true, "Tier": 1}`): a
control takes a string (`"true"` ticks a check box), a legacy text field a string, a legacy check box `true` /
`false`, a legacy drop-down the index of its entry; `--json` lists each key's `target_kind` and `count`. A key that
names no field or several, or a value of the wrong kind, exits 1 and writes nothing; a control takes its value as Word
does: the placeholder flag goes, a date control takes `2026-10-31`, or `2026-10-31T14:30` when its format shows a time, gets `w:fullDate` and shows the date in its own format and language (names exist for en, fr, de, es, it, pt and nl; a control in another language whose format shows names is refused with "unsupported date format", unless `--date-names-fallback LANG` names one of those languages whose names it takes: short names need `en`, AM/PM `en-US`, and a control in a shipped language keeps its own; limitation id docx-date-control-names), a drop-down takes one of its items (value or display
text). `meta set` writes the core properties it is given and custom
properties (`--custom` repeatable, `TYPE` one of `str`, `int`, `float`, `bool`, `filetime`
(`2026-10-31T00:00:00Z`), `empty`: `Client=str:Acme`, `Count=int:4`); `meta get --json` prints them all
(`core`, `custom` with `name`, `type`, `value`). `images extract` writes each picture part once into `DIR`
(`image-000001.png`...) and lists every picture (`pictures`: `relationship_id`, `description`,
`content_type`, `width_emu`, `height_emu`, `story`, `file`); an existing file is refused, exit 1: extract into
a new folder.

```bash
oxoffice docx comment add F --start-paragraph P --start-run S --end-paragraph Q --end-run E --author A [--initials I] --text T [--date RFC3339 | --undated] -o OUT [--json]
oxoffice docx comment add F --anchor TEXT [--occurrence K] [--tables-only] --author A --text T [--date RFC3339 | --undated] -o OUT   # K from 0
oxoffice docx comment reply F --id ID --author A [--initials I] --text T [--date RFC3339 | --undated] -o OUT [--json]
oxoffice docx comment resolve F --id ID -o OUT [--json]
oxoffice docx comment move F ID --text TEXT [--occurrence K] -o OUT [--json]   # a thread root onto TEXT
oxoffice docx comment remove F --id ID -o OUT [--json]   # removes the comment and its replies
```
`comment move` moves the whole thread, keeping its ids and resolved states: each reply with its own range moves
with the root. A reply id (move its root), a reply whose anchor is incomplete, an unknown id or a text not found
exits 1 and writes nothing. `comment list --json` gives each thread's `anchor_text` first.
`P` and `Q` are **body indices** (`body_index` of `text --json`, counting tables); runs are zero-based run
boundaries, half-open: `--start-run 1 --end-run 2` covers run 1. Runs are counted as `text --json` lists them,
those inside an inline content control or a tracked insertion included. Prefer `--anchor TEXT` (with
`--occurrence N`, zero-based over the main story, and `--tables-only` to count table cells only): it splits the
runs around the text and refuses, writing nothing, an anchor it would place elsewhere. A comment or a reply is
dated now, in UTC, unless `--date 2026-09-29T12:00:00Z` names another time or `--undated` writes none. Comment
ids stay stable across saves.

```bash
oxoffice docx revision accept F -o OUT [--id ID] [--author NAME] [--start-date RFC3339] [--end-date RFC3339] [--json]
oxoffice docx revision reject F -o OUT [same selectors] [--json]
```
Without a selector, every revision of every supported story (body, headers, footers, notes). Dates are
inclusive. The `--json` record's `resolved` count covers every story: the way to count revisions outside
the body.

```bash
oxoffice docx compare ORIGINAL EDITED --author NAME --timestamp 2026-09-27T12:00:00Z -o OUT [--granularity run|word|character]
      [--ignore-comments] [--ignore-formatting] [--ignore-whitespace] [--ignore-fields] [--ignore-story KIND] [--json]
```
Writes ORIGINAL with EDITED's differences as tracked changes by NAME at the timestamp, in every supported
story. JSON record: `main_story_revisions`, `diagnostics`, `scope`, `output`. The default granularity is
`run`: one changed word shows as its whole run deleted and re-inserted. Pass `--granularity word` for a
redline a person reads: each changed stretch shows as one deletion then one insertion, short unchanged
words inside it folded in, in runs of whole words. Paragraphs merged, split, added or removed, in the body, a
table cell or a content control, show as whole paragraphs deleted or inserted, marks included. A comment added or removed on the edited side replaces the paragraph it anchors on
(deleted and reinserted), a reply or a resolved state adds one insertion: accepting gives EDITED's comments,
rejecting ORIGINAL's. `--ignore-comments` keeps the original's comments, drops the edited file's, and
compares the text only. A pair whose edited side had its TOC rebuilt compares, and the rebuilt TOC entries show as
revisions next to the edit. A paragraph shown whole as deleted or inserted (added, removed, merged, split or moved)
carries its simple fields, in a link or nested in another field too, in Word's complex form, and its links as
`HYPERLINK` fields; footnotes and endnotes added, removed or moved show with their reference. A paragraph whose
bookmarks differ (a heading that gains a `_Toc` bookmark from a TOC rebuilt in one version only, a `_Ref` one from a
cross-reference added in Word) is deleted and inserted whole, a bookmark both files hold written once; it still
exits 1 when such a bookmark starts or ends inside its text, sits in a link or a control, or the paragraph holds a
complex field or a comment range both files hold (limitation id docx-compare-bookmark-change: compare before
`toc rebuild`, then rebuild the TOC of the accepted result). A block content control added, removed or moved whole
(Word's own TOC sits in one) shows its paragraphs and tables as revisions; oxoffice resolves it to either version,
but in Word, Accept All or Reject All of a plain one (not a TOC) leaves an empty control (id
docx-compare-block-control-in-word): resolve such a redline with `revision accept` / `reject`. Check the exit code and read the redline before presenting it. A chart whose data changed shows as the old chart deleted and the
new one inserted; accepting gives the edited chart, rejecting the original. `--ignore-story KIND` (repeatable:
`header`, `footer`, `comment`, `text_box`, `footnote`, `endnote`) keeps that story of ORIGINAL.
ORIGINAL may already hold tracked changes, such as a first reviewer's redline: a paragraph, table or
content control holding a revision stays as it is when EDITED has it unchanged, and an edit that touches one
exits 1 naming it (`body/paragraph[0]`): track a second reviewer's edits on a copy of the redline. The count
and `main_story_revisions` give the revisions this comparison created only.

```bash
oxoffice docx toc rebuild F -o OUT [--json]
```
Rebuilds existing TOC fields from the headings and oxoffice's pagination (prints `Entries: N`). The entry of a numbered heading gets a left stop after its
number, so its title stays on the left when the TOC style has only the page-number stop.

## Fonts

```bash
oxoffice docx font list F [--json]
oxoffice docx font embed F --font FONT.ttf --name 'Example Sans' | --index N [--kind regular|bold|italic|bold-italic] --license-authorized \
      --license-identity 'OFL-1.1: Example Sans' [--font-key GUID] [--subsetted] -o OUT [--json]
oxoffice docx font remove F --name 'Example Sans' | --index N [--kind bold] -o OUT [--json]
oxoffice docx font settings F [--json]
oxoffice docx font settings F --embed-true-type-fonts true|false|none [--embed-system-fonts true|false|none] [--save-subset-fonts true|false|none] -o OUT [--json]
```

`--font` is required for embedding. Python uses `bold_italic`, the CLI uses
`bold-italic`. Removing without `--kind` removes the whole record and its faces.
Settings reads require no output. Mutations require an output and at least one
explicit setting. `none` removes the setting, preserving its distinction from
`false`. Embedding requires explicit caller authorization and a nonempty exact
licence identity, check permission from the actual font source first. Invalid
inputs and existing outputs refuse without changing the input or publishing a
partial output.

`font list --json` returns `schema: 1` and `fonts`, it does not include settings.
Each record has `index`, `name`, `alternate_name`, `family`, `pitch` and `faces`. A name several records carry
(LibreOffice writes `Symbol` twice) is refused by `--name`; `--index N`, the record's `index`, addresses one of them.
Each face has `kind`, `format` (`odttf`), `part_name`, `stored_len`,
`decoded_len`, `font_key` and `subsetted`. Read the three flags separately
with `font settings --json`.

Own deterministic rendering uses supported enabled embedded faces before bundled
fallback. Explicit caller `--font-dir` faces take precedence. Word can display
only one embedded face per font name and may synthesize bold. The API and own
renderer retain all four face kinds. Verify the delivered file in Word.

## Signatures

```bash
openssl req -x509 -newkey rsa:2048 -nodes -keyout key.pem -out cert.pem -days 365 -subj "/CN=Signer"   # a test pair
oxoffice docx sign F.docx --key key.pem --cert cert.pem -o SIGNED.docx [--json]
oxoffice docx verify-signatures [--json] F.docx
```
`sign` writes a package signature over every part and relationship (`_xmlsignatures/sig1.xml`), with a PKCS#8 RSA
key and an X.509 certificate, DER or one unencrypted PEM block each; it refuses an existing output, a package
already signed and one with external relationships. `verify-signatures` prints `status` (`valid`, `invalid`,
`partial`, `unsigned`) and `signatures` (`signer` with `subject`, `issuer`, `serial_number`;
`cryptographically_valid`, `coverage_complete`, `covered_parts`, `issues` with `kind` such as `changed_reference`);
exit 0 only when at least one signature is valid and complete and none is invalid or partial, 1 otherwise (an
unsigned file included). It checks the file as it is on disk, as opened, without writing it back first. Certificate trust (the chain, revocation) is not checked: say so when you report a
signature as valid. Sign last: any later edit, by oxoffice or by an application, invalidates it. In Python:
`doc.sign(key_bytes, cert_bytes)` then `save`, `doc.verify_signatures()` (`references/python-api.md`).

## Bibliography

```bash
oxoffice docx bibliography sources [--json] F            # tag, kind, GUID, title; --json: each source whole
oxoffice docx bibliography add-source F --source SRC.json -o OUT [--json]       # prints the GUIDs
oxoffice docx bibliography replace-source F --source SRC.json -o OUT [--json]   # by tag, keeps the GUID
oxoffice docx bibliography remove-source F TAG -o OUT [--json]                  # a source no citation names
oxoffice docx bibliography style [--json] F
oxoffice docx bibliography set-style F --style apa6 [--locale 1033] [--locale-filter N] [--tag TAG]... -o OUT [--json]
oxoffice docx bibliography cite F --after TEXT [--occurrence N] --source 'TAG[,pages=P][,volume=V][,prefix=F][,suffix=S][,no-author][,no-year][,no-title]'... [--locale N] -o OUT [--json]
oxoffice docx bibliography cite F --paragraph BODY_INDEX --run RUN --sources CITE.json -o OUT
oxoffice docx bibliography insert F --index BODY_INDEX --style apa6 [--locale N] -o OUT [--json]   # the item count: at the end
oxoffice docx bibliography update F --default-locale 1033 -o OUT [--json]       # rebuilds every citation and bibliography
```
A source JSON is the `source` object `sources --json` prints, or an array of them: `tag`, `kind`
(`book`, `journal_article`, `internet_site`, ... 17 kinds), `guid` (empty: derived from the content), `locale`,
`contributors` (`[{"role": "author", "people": [{"last": "Curie", "first": "Marie"}]}]`, or `"corporate": "NASA"`),
`fields` (`[["title", "..."], ["year", "1903"], ["city", "Paris"], ["publisher", "..."]]`); an unknown key is
refused. Styles: `apa6`, `chicago`, `gb7714`, `gost-name`, `gost-title`, `harvard-anglia`, `ieee`,
`iso690-author-date`, `iso690-numeric`, `mla7`, `sist02`, `turabian`. Locales are Windows LCIDs (1033 en-US).
A tag holding a comma is refused by `--source` (use `--sources CITE.json`). `insert` and `cite` write the fields;
`update` writes their results, in `--default-locale` for a field or source that names no locale (without it, such a field is refused). It covers every source kind in APA 6th and a one-author book in the 11 other
styles; anything else fails the whole update, naming the style, kind and locale, and nothing is written: then
leave the fields to Word (Update Field). Only APA 6th in en-US is checked against Word.

## Rendering and conversion

```bash
oxoffice docx convert F --to pdf -o NEW.pdf [--font-dir DIR] [--revision-view accepted|tracked] [--revision-style plain|legal] [--force]
oxoffice docx convert form.docx --to pdf --fillable-forms -o FORM.pdf
oxoffice docx convert F --to png|jpeg|tiff -o OUT.png [--dpi 150] [--pages 1,3-5] [--quality 90] [--transparent] [--revision-view tracked] [--revision-style legal] [--font-dir DIR]
oxoffice docx convert F --to md|html -o NEW.md                                     # convert and render take --json (see JSON above)
oxoffice docx convert notes.md|page.html [--to docx] [--template brand.dotx] -o NEW.docx
oxoffice docx render F -o NEW_DIR [--dpi 150] [--pages 1,3-5 | --page 0] [--format png|jpeg|tiff] [--quality 90] [--transparent] [--revision-view tracked] [--revision-style legal] [--font-dir DIR] [--force] [--strict]
                   [--around TEXT [-i] | --body-index N | --changed-from OTHER.docx] [--max-pages 6] [--contact-sheet [--columns N] [--max-size 1600]]
oxoffice docx layout --json F [--font-dir DIR] [--find TEXT | --body-index N [--path I,J]]
```
`render` of a long document: `--around TEXT` or `--body-index N` draws only the pages that hold it, `--changed-from OLD.docx` only the pages that differ from the earlier version (by position), `--contact-sheet` one PNG of numbered thumbnails (alone: every page; with `--pages` or the three above: those). A picture the render left out is a note in `--json` `diagnostics`; `--strict` turns it into exit 3.
`--fillable-forms` (Python `to_pdf(fillable_forms=True)`, PDF and the accepted view only) turns content controls and legacy form fields into PDF form fields with their values: in the body, tables, notes, headers and footers (one field, a widget on each page), text boxes (floating or inline, nested, with vertical text, holding a table) and empty controls too; a control left static says why on stderr (Python: `to_pdf_with_diagnostics`): stacked upright text, a box turned by other than a right angle, a signature control of a repeating header or footer (limitation id docx-pdf-forms-outside-body); so does a field whose text the typing font (Liberation Sans) cannot type (Chinese, Arabic...). Text in a box with vertical text (`vert`, `vert270`) is drawn turned about the box, as Word does.
Images from `convert`: one page goes to `OUT.png`, several to `OUT_001.png`, `OUT_002.png`... (tiff: one
multi-page file). `render` writes `NEW_DIR/<name>_page<N>.png` with N one-based; `--pages` is one-based,
`--page` zero-based. `--font-dir DIR` (`convert` to PDF or images, `render`, `layout`) puts the fonts of a folder (`.ttf`, `.otf`, `.ttc`) before every other font, an embedded face included (a file also counts as the family its file name gives, `Aileron.ttf`), a variable font drawn at the weight a run asks for (a bold run without a bold face gets a synthetic bold); a missing folder is an error, and Markdown and HTML refuse the flag. Without it, oxoffice uses its bundled
metric-compatible families (Liberation for Arial, Times New Roman, Courier New; Carlito for Calibri; Caladea
for Cambria), also for a font it does not bundle, the same way in `convert`, `render`, `layout` and Python.
A character none of those fonts draws (most Chinese, Japanese and Korean text) takes a system font that has it,
named in a diagnostic, or stays an empty box when the machine has none; `--bundled-fonts-only` (Python
`bundled_fonts_only=True`) never takes a system font, for the same output on every machine.
`--system-fonts` (Python `system_fonts=True`) looks the font families up in the system fonts first; the two
flags exclude each other. Markdown and HTML hold the body, then text boxes,
headers, footers, footnotes and endnotes, one section per part, a chart as a table of its cached data, and leave
comments out.
An input named `.md` / `.markdown` is read as Markdown (CommonMark with GitHub tables), one named `.html` /
`.htm` as HTML, and written as DOCX unless `--to` names another format (a DOCX input needs `--to`). Headings
get Heading N, lists numbering, tables a header row, links and images (HTML: data URIs; Markdown: files next
to the input) are kept, block quotes get Quote and code HTML Preformatted. `--template` (Markdown input) gives
the styles, numbering, headers and footers of a DOCX or DOTX. What the import drops or approximates is a
`<location>: <message>` line on stderr (`bytes 0..23` for Markdown, `html/body/p[1]/a[2]` for HTML), exit 0:
read them.
`--quality` sets the JPEG quality (1 to 100), `--transparent` leaves unpainted PNG pixels transparent, and
`--force` replaces an existing output, never the input.
Tracked changes: every output shows the accepted view by default (insertions in, deletions out, no marks).
`--revision-view tracked` renders a PDF or images with deletions struck through, insertions underlined and a
change bar, which is how to show a redline; Markdown and HTML refuse it. `--revision-style legal` (only with
`--revision-view tracked`) colours it as legal comparison tools do: insertions blue with a double underline,
deletions red and struck through, moved text green, the change bar in the colour of the change.
