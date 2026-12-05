# oxoffice pptx CLI reference

`ox pptx <command>`, with `ox` from SKILL.md's Setup (here written `oxoffice pptx`). Exit codes: 0
success; 1 error, with the message on stderr; 2 bad command line; 3 `render` or `convert` with `--strict` when the render left something out (a picture it could not draw), after writing; 101 an internal panic (report it). Slide
numbers on the command line are one-based.

**Outputs.**

| Commands | An existing output |
|---|---|
| `replace`, `comment add/reply/resolve/remove/convert`, `slide add/duplicate/remove/move/hide/show/import`, `notes set`, `meta set`, `font embed/remove/settings`, `sign` (`-o` required) | refused, exit 1, "output already exists", the input included |
| `render` (into `-o DIR`), `convert`, `thumbnail`, `footer` | refused the same way; `--force` replaces an existing output, never the input. Render into a new, empty folder each time |

**Passwords.** A password-protected deck is opened by every command that reads one when `OXOFFICE_PASSWORD` is set
(without it: an error naming the variable; a wrong one: `invalid password`). `--encrypt` (a global flag, before or
after the command) protects the deck the command writes, with the password in `OXOFFICE_NEW_PASSWORD`, else
`OXOFFICE_PASSWORD`; a PDF, image or text output refuses it. There is no password argument, so it never reaches the
shell history: the user gives it, set it in the environment of that one command
(`OXOFFICE_PASSWORD=... oxoffice pptx replace F -p A -v B --encrypt -o OUT`).

## Reading

| Command | Output |
|---|---|
| `oxoffice pptx text [--notes] F` | slide text in presentation order; `--notes` adds the speaker notes after each slide |
| `oxoffice pptx text --json F` | `{"slides": [{"slide", "id", "notes", "paragraphs": [{"shape_id", "path", "level", "text", "runs": [{"index", "text", "formatting": {"bold", "italic", "underline", "color", "font", "size_points"}}]}]}]}`; `path` goes through groups, tables and paragraphs |
| `oxoffice pptx outline [--json] [--notes] F` | each slide's title and the paragraph tree of its other shapes |
| `oxoffice pptx shapes [--slide N] [--json] F` | every shape of each slide in z-order, a group's members indented under it: `<id> <kind> "<name>" [at L,T size WxH] ["text..."]`; `--json`: per slide, `shapes` with `path` (z-order index in the slide, then in each group), `depth`, `id`, `name`, `kind`, `position`, `size`, `text` |
| `oxoffice pptx inspect [--json] F` | layouts count, metadata (title, creator, dates), `slide_details` with, per slide, `shape_details`: every shape (id, name, kind, geometry, autofit, children for groups) |
| `oxoffice pptx comment list [--json] F` | `comments`: one flat list in slide order, threads and replies, each with `slide` (one-based), `id` (GUID), `parent_id`, `author`, `initials`, `date`, `text`, `resolved`, `status` |
| `oxoffice pptx diff A B [--json]` | slide text differences (longest common subsequence); prints nothing when the text is identical. `--json`: the record of `docx diff --json` (`changed`, `added`, `removed`, `differences` with `change`, `story: "slide"`, `location_a`/`text_a`, `location_b`/`text_b`) |
| `oxoffice pptx api WORD... [--all] [--json]` | the Python names that match all the words, each with signature and one line (`api shape picture`, `api Slide`); look a call up here before reading the references |
| `oxoffice pptx validate F [--json]` | the stored package first: every XML part well-formed XML 1.0, a slide, layout, master or notes part with its own content type, the child order of `presentation.xml`, known shape tree children, `p:cNvPr` with `id` and `name`, as many `a:tc` per table row as `a:gridCol` (a spanned cell followed by its `hMerge` cells, as PowerPoint and LibreOffice write them); then the deck as oxoffice reads it (a shape id two shapes share...). One sentence per issue (exit 1, on stdout). A ZIP that stores one entry name twice is refused at open (`duplicate OPC part name: ...`), here and in Python, and so is a part holding a character XML 1.0 forbids (`XmlError: ... holds U+0001 at line L, column C`): delete it from that part's bytes with Python's `zipfile`, every other entry copied as it is. `--json`: `file`, `valid`, `errors`, `warnings` (always empty for a deck) |
| `oxoffice pptx meta get [--json] F` | core properties (`title`, `author`, `subject`, `keywords`, `description`, `category`, dates, `revision`...) |
| `oxoffice pptx fit [--json] [--font-dir DIR] F` | every text owner (slides, layouts, masters, notes, table cells), one line each with `overflow` and `needed_scale` (the "shrink text on overflow" scale that fits it, in hundred-thousandths: 92500 is 92.5 %); `--json`: `overflow` (true when one overflows) and `frames`, each with `owner_kind` (`slide`, `notes-slide`, `layout`, `master`...), `slide` (one-based, null for a layout or master), `shape_id`, `name`, `cell`, `overflow`, `needed_scale`, and `reason: "cannot-assess"` for a frame oxoffice cannot measure (the text line says `cannot assess: <cause>`). The report covers the whole deck in every case; a text line names the frame by its part, child path, shape name, table cell and, for a layout or master frame, the slide it is measured on. A table cell taller than its stored row is an overflow only when the grown table leaves the slide, as rendering grows the row. Exit 0 when every frame was assessed and fits, 1 when one overflows or cannot be assessed, 2 when the file cannot be read |

## Editing

```bash
oxoffice pptx replace F -p OLD -v NEW --expect N -o OUT [--json]
oxoffice pptx replace F --map pairs.json -o OUT [--json]   # [{"placeholder": "{{name}}", "value": "Ada", "expect": 2}, ...]
```
Literal replacement in slide text, groups, tables and speaker notes, keeping run formatting. With
`--expect N` nothing is written unless exactly N replacements were made: always pass it. `--map` applies
the pairs in order, all or nothing (the error names the failing pair); a pair
without `expect` must find at least one ("pair N: no replacements found"), `"expect": 0` allows none.
`--json` prints each pair's `count` and the `total_count`.

```bash
oxoffice pptx footer F [--slide-number] [--footer T] [--date off|auto|TEXT] [--date-format datetime1] [--date-cache TEXT] [--skip-title] -o OUT [--json]
oxoffice pptx slide add F --layout NAME|NUMBER [--at N] -o OUT [--json]
oxoffice pptx slide duplicate/remove/hide/show F N -o OUT [--json]
oxoffice pptx slide move F N --to M -o OUT [--json]
oxoffice pptx notes set F N --text T | --from-file PATH -o OUT [--json]
oxoffice pptx meta set F [--title T] [--author A] [--subject S] [--keywords K] [--description D] [--category C] -o OUT [--json]
```
`footer` is PowerPoint's Header and Footer dialog with Apply to All: every flag is opt-in (Python's
`set_header_footer` shows the slide number by default), `--date auto` writes a date field PowerPoint fills
(empty until then; `--date-cache TEXT` gives its text), `--skip-title` leaves title slides without them; `--json`
prints the number of slides, not their fields (read them with Python's `slide.header_footer`). Slide numbers are one-based; `slide add --layout` takes a
layout name or its one-based number (an unknown one lists them), `duplicate` inserts the copy after the slide,
`move N --to M` gives the final position. A `slide` edit that changes nothing still writes the output and
reports `"changed": false`. `notes set` replaces that slide's notes (one paragraph per line), creating them; the
text is written as given, a final newline included (an empty last paragraph).

```bash
oxoffice pptx slide import DEST SOURCE [--slides 1,3-5] [--at N] [--keep-source-formatting] -o OUT [--json]
```
Copies the slides of SOURCE (all, or the one-based `--slides` selection, in the order given) into DEST, appended
or from the one-based position `--at`, and writes OUT. Charts, embedded objects, comments and notes travel with
them; a slide jump whose target is not imported stops working and is reported as a diagnostic line (and in
`diagnostics` of the `--json` record, which also gives the `selected_slides` and the `inserted_slides` they
became): read it. `--keep-source-formatting` keeps the source layout, master and theme of each slide (otherwise
the copy takes DEST's layout of the same name). Sections: Python's `import_slides(..., keep_sections=True)`.

```bash
oxoffice pptx comment add F --slide N --author NAME [--initials I] --text T --date 2026-09-27T12:00:00Z -o OUT [--json]
oxoffice pptx comment reply F --id ID --author NAME --text T --date RFC3339 -o OUT [--json]
oxoffice pptx comment resolve F --id ID -o OUT [--json]
oxoffice pptx comment remove F --id ID -o OUT [--json]   # a thread with its replies, or one reply
oxoffice pptx comment convert --classic F -o OUT [--json]     # every comment, for Google Slides; prints what each one lost
oxoffice pptx check --target google-slides F [--json]         # what Google Slides drops or shows differently
```
Comments are anchored on the slide (Python's `slide.add_comment(..., shape_id=)` anchors one on a shape). The
author is reused by name or added to the author list. Ids are the GUIDs shown by `comment list --json`.
With `--json`, each prints an operation record: `action`, `comment_id` (and `parent_id` for a reply), `slide`,
`output`, `"schema": 1`.

## Fonts

```bash
oxoffice pptx font list F [--json]
oxoffice pptx font embed F --font FONT.ttf --name 'Example Sans' [--kind regular|bold|italic|bold-italic] --license-authorized \
      --license-identity 'OFL-1.1: Example Sans' -o OUT [--json]
oxoffice pptx font remove F --name 'Example Sans' [--kind bold] -o OUT [--json]
oxoffice pptx font settings F [--json]
oxoffice pptx font settings F --embed-true-type-fonts true|false|none [--save-subset-fonts true|false|none] -o OUT [--json]
```

`--font` is required for embedding. Python uses `bold_italic`, the CLI uses
`bold-italic`. Removing without `--kind` removes the whole record and its faces;
removing the last face with `--kind` leaves an empty record. A name (or kind) that is not
embedded exits 1 and writes nothing (`oxoffice docx font remove` prints `Removed: false` and exits 0).
Settings reads require no output. Mutations require an output and at least one
explicit setting. `none` removes the setting, preserving its distinction from
`false`. Embedding requires explicit caller authorization and a nonempty exact
licence identity, check permission from the actual font source first. Invalid
inputs and existing outputs refuse without changing the input or publishing a
partial output.

`font list --json` returns `schema: 1` and `fonts`, it does not include settings.
Each record has `name`, `panose`, `pitch_family`, `charset` and `faces`.
Each face has `kind`, `relationship_id`, `part_name`, `format`, `stored_len`
and `decoded_len` (null when undecoded). CLI format `compressed-eot` differs
from Python `compressed_eot`. Unsupported embedded payloads are preserved,
not decoded for rendering. Read the two flags with `font settings --json`.

oxoffice's own rendering uses supported enabled embedded faces before bundled
fallback. Explicit caller `--font-dir` faces take precedence. Native PowerPoint
checks retain uncompressed EOT and use genuine regular and bold faces. Verify
font retention after resaving in the receiving application.

## Signatures

```bash
openssl req -x509 -newkey rsa:2048 -nodes -keyout key.pem -out cert.pem -days 365 -subj "/CN=Signer"   # a test pair
oxoffice pptx sign F.pptx --key key.pem --cert cert.pem -o SIGNED.pptx [--json]
oxoffice pptx verify-signatures [--json] F.pptx
```
`sign` writes a package signature over every part and relationship (`_xmlsignatures/sig1.xml`), with a PKCS#8 RSA
key and an X.509 certificate, DER or one unencrypted PEM block each; it refuses an existing output, a package
already signed and one with external relationships. `verify-signatures` prints `status` (`valid`, `invalid`,
`partial`, `unsigned`) and `signatures` (`signer` with `subject`, `issuer`, `serial_number`;
`cryptographically_valid`, `coverage_complete`, `covered_parts`, `issues` with `kind` such as `changed_reference`);
exit 0 only when at least one signature is valid and complete and none is invalid or partial, 1 otherwise (an
unsigned file included). Certificate trust (the chain, revocation) is not checked: say so when you report a
signature as valid. Sign last: any later edit, by oxoffice or by an application, invalidates it. In Python:
`prs.sign(key_bytes, cert_bytes)` then `save`, `prs.verify_signatures()` (`references/python-api.md`).

## Rendering

`render --changed-from OLD.pptx` draws only the slides that differ from the earlier deck (by position); `--contact-sheet` writes one PNG of numbered thumbnails (every slide, or the chosen ones). A picture the render left out is a note in `--json` `diagnostics`; `--strict` turns it into exit 3 (`convert` too).

```bash
oxoffice pptx convert F --to pdf -o NEW.pdf [--force] [--font-dir DIR] [--bundled-fonts-only]
oxoffice pptx convert F --to md|html -o NEW.md [--notes] [--skip-hidden] [--embed-images=false] [--force]
oxoffice pptx convert F --to png|jpeg|tiff -o OUT.png [--slides 1,3-5] [--dpi 150] [--quality 90] [--transparent] [--bundled-fonts-only]
oxoffice pptx render F -o NEW_DIR [--slide N] [--dpi 150] [--format png|jpeg|tiff] [--quality 90] [--transparent] [--force] [--font-dir DIR] [--bundled-fonts-only] [--strict]
                   [--changed-from OLD.pptx] [--max-slides 6] [--contact-sheet [--columns N] [--max-size 1600]]
oxoffice pptx thumbnail F -o NEW.png [--force] [--font-dir DIR] [--bundled-fonts-only]     # slide 1, 320 pixels wide
# convert, render and thumbnail take --json: file, format, dpi (raster) and outputs (path, bytes, slides, assets)
```
`convert` to images writes `OUT.png` for one slide, `OUT_001.png`, `OUT_002.png`... for several; `render`
writes `NEW_DIR/<name>_slide<N>.png`. `--quality` sets the JPEG quality (1 to 100), `--transparent` leaves unpainted PNG
pixels transparent. `--font-dir DIR` adds the fonts of a folder (.ttf, .otf, .ttc) before the bundled ones, to
every output; a missing folder is an error. What the deck's embedded fonts, `--font-dir` and the bundled fonts lack
(most Chinese, Japanese and Korean text) is drawn with a system font that has it, named on stderr, or as empty
boxes when the machine has none (`oxoffice limitations pptx --json`, id pptx-pdf-cjk); `--bundled-fonts-only`
never takes a system font, for the same output on every machine.
`--to md` writes CommonMark with GitHub tables, one section per slide headed by its title (an anchor before
each), the rest in the order `outline` prints: paragraphs as list items nested by level with their bold, italic,
strikethrough and external links, tables with the first row as header, pictures as images with their alt text.
`--to html` writes the same as one HTML document, a `section` per slide. Pictures are embedded as data URIs;
`--embed-images=false` writes them as files next to the output instead. `--notes` adds the speaker notes (a
"Notes" heading and a block quote, an `aside`), `--skip-hidden` leaves hidden slides out; the three are refused
for PDF and images. The Markdown keeps whitespace exact with plain spaces (`&#32;` only for a space at either
end of a run or next to another space), escapes only what could start Markdown syntax, and writes emphasis as
`<strong>` / `<em>`; a chart becomes a table of its cached data, in Markdown and HTML. To read a deck, `text` or
`outline` is plainer.
