# oxoffice.docx Python API

`import oxoffice.docx` with the oxoffice Python (`$O/python`). The surface borrows python-docx's shapes (`paragraphs`,
`runs`, `font`, `paragraph_format`, `tables`) but not all its names (next section), and has document-level
methods for everything python-docx lacks (comments, revisions, comparison, layout, rendering). Exact signatures
are in the type stubs, `oxoffice/docx/_native.pyi` in the installed package (`$O/python -c "import oxoffice.docx, os;
print(os.path.dirname(oxoffice.docx.__file__))"` prints its folder).

**Lengths are EMU integers: build every one with `oxoffice.docx.Pt(12)`, `oxoffice.docx.Inches(1)`, `oxoffice.docx.Cm(2)`,
`oxoffice.docx.Mm(5)`, `oxoffice.docx.Twips(1440)` or `oxoffice.docx.Emu(n)`.** A bare int is taken as EMU, so one that would store 0 raises
`ValueError` naming the unit: `font.size = 12`, `space_after = 6`, `character_spacing = 2`. One that does not is
stored as EMU without a word: `update_section(0, margin_top=1440)` sets a margin of 2 twips (write
`oxoffice.docx.Twips(1440)`). A float or a bool raises `TypeError`; `0` and `None` are taken. `line_spacing = 2` (or `2.0`) is a multiple of the
line, a length is exact. Each length has `.pt`,
`.inches`, `.cm`, `.mm`, `.emu`, `.twips`, and widths, margins and sizes read back as `oxoffice.docx.Length`, the int
subclass they share. Colours: an `oxoffice.docx.RGBColor(r, g, b)` (or `RGBColor.from_string("7B1E3A")`), a hex string
with or without `#`, or an `(r, g, b)` triple; they read back as an `RGBColor` (a tuple whose `str()` is the
hex); a wrong type raises `TypeError`, a malformed value `ValueError`. Errors: `oxoffice.docx.DocxError` (base),
`XmlError`, `PackageError`, `LayoutError`, `StaleElementError`, `ReplacementCountError` (an `expect` count not
met); lookups by text raise `ValueError`, refused options `ValueError` or `DocxError`. `XmlError` is also a
`ValueError`: text or a value holding a character XML cannot carry (U+0001 to U+0008, U+000B, U+000C, U+000E to
U+001F, U+FFFE, U+FFFF) is refused with it where it is set (`add_paragraph`, `run.text`, styles, links...), never at the
save; opening a file that holds one raises it too.

## python-docx names

These python-docx calls work as they do there: `doc.add_heading(text, level)` (level 0 is Title), `add_paragraph(text="",
style=None)` (a style the document has: a new one lacks List Bullet and List Number, below), `add_table(rows, cols, style=None)`, `doc.add_page_break()`, `p.insert_paragraph_before(text, style=None)`
(an insert: it retires every `Run`), `run.bold` / `italic` / `underline`, `run.add_break(WD_BREAK.PAGE)`,
`font.highlight_color = WD_COLOR_INDEX.YELLOW` (`oxoffice.docx.enum.text`), `font.color.type == MSO_COLOR_TYPE.RGB`
(`oxoffice.docx.enum.dml`), `doc.custom_properties["k"] = v` (and `del`, `in`, `[k].value`, iteration), `WD_SECTION` and `WD_ORIENT` (alias
`WD_ORIENTATION`, `oxoffice.docx.enum.section`), and a binary stream for `Document(f)`, `save(f)` and `add_picture(f)`. These
need a rewrite; the ones marked "raises" fail with an error that names the oxoffice way:

| python-docx | oxoffice |
|---|---|
| `add_paragraph(text, style="List Bullet")`, `style="List Number"` (raises `KeyError` on a new document) | `doc.add_bullet_list_item(text)`, `doc.add_numbered_list_item(text)`, or a template that has those styles |
| `table.add_column(w)`, `table.columns` (raise) | `t.insert_column(i, before=False)` then `t.set_column_width(i + 1, w)`; `len(t.rows[0].cells)` |
| `doc.sections[i].header`, `section.left_margin = x`, `doc.add_section(WD_SECTION.NEW_PAGE)` (raise) | `doc.section(i).header`, `doc.section(i).left_margin = x` (or `update_section`), `doc.insert_section(i)` |
| a new header's `paragraphs[0]` | `doc.section(i).header.add_paragraph(text)`: a new header holds no paragraph |
| `doc.styles["Normal"]` (raises), and changing it | `next(s for s in doc.styles if s.name == "Normal")` (a snapshot); `doc.set_style("Normal", font_size=oxoffice.docx.Pt(11))` |
| `tab_stops[i].alignment = ...` (raises) | `del tab_stops[i]`, then `add_tab_stop(position, alignment, leader)` |
| `add_picture` with a width alone (raises) | both sizes, `add_picture(image, filename, w, h)` (a picture's `width` and `height` in `doc.pictures()`, or `struct.unpack(">II", data[16:24])` for a PNG's pixels, give the ratio), or neither (the image's own size) |
| `paragraph._p`, `run._r` (raise) | `paragraph.xml` and `replace_xml(xml)` ("Raw XML") |
| `paragraph.element`, `run.element`, `table.element`, `cell.element`, and the `.element` of `doc.section(i)` (a `SectionHandle`; `doc.sections[i]` has none) | a handle on the same object, for python-docx code that reads `.element`; it is no XML element: read and write the XML with `xml` and `replace_xml(xml)` ("Raw XML") |

## Three index spaces

| Space | Used by | Counts |
|---|---|---|
| body index | `find_content_index(handle or text)`, `find_content_indices(text)`, `insert_paragraph`, `insert_table`, `remove_content`, `remove_content_range`, `pop_content`, `insert_content`, `clone_content` and `move_content` destinations, `insert_document(at=)`, `split_run(i, ...)`, `RunPosition.body_index`, `LayoutFragment.body_index`, `StoryItem.direct_body_index`, `oxoffice docx text --json` `body_index`, `oxoffice docx comment add --start-paragraph` | top-level children of the body: paragraphs, tables, content-control blocks (the TOC is one block). A bookmark start between blocks (Google Docs writes a heading's `_Toc` start before the heading) goes with the block after it, but takes a body index of its own: inserting at the block's index lands at the first start's index, before the starts, so the heading keeps its bookmark; moving or removing the block takes the starts whose bookmark ends inside it, and `remove_content_range` counts them in what it returns |
| flow index | `doc.paragraphs[i]` | every paragraph outside tables, those inside content-control blocks (TOC entries) included, and the cell paragraphs of a table inside such a block |
| story path | `doc.story_items`, `StoryItem.index_path`, `Hyperlink.index_path`, `set_story_text(item, ...)`, `ContentLocation(story, kind, index_path)` | per story (body, table cell, text box, header, footer, footnote, ...): like the body index plus items for pictures, content controls and fields |

- `find_content_index(handle)` raises `ValueError` for a paragraph that is not a direct child of the body
  (a TOC entry, a paragraph in a content-control block or a table cell).
- `find_content_indices(text)` returns every top-level block whose text contains `text`, the TOC block
  included for any heading (never delete by it); it does not search tables. `find_content_index(text)`
  returns the first, or raises `ValueError`.
- The body holds `1 + max(it.direct_body_index for it in doc.story_items if it.direct_body_index is not None)`
  blocks; `len(doc.paragraphs) + len(doc.tables)` counts them only in a body without content-control blocks.
- Run indices of `RunPosition` and `split_run` count the runs `Paragraph.runs` lists, those inside an inline
  content control or a tracked insertion included. `Paragraph.runs` does not hold the text of a simple
  field, a smart tag or a custom XML element, which `Paragraph.text` holds: a character offset in `p.text`
  is not a run offset. `p.find_text(text, occurrence=0)` searches the runs' own text (not a field's result, a smart
  tag or custom XML, and not across a tab or a break) and gives a `TextSpan` (`paragraph`, `start`, `end`, in run
  text), or None when the text is not there, and
  `doc.isolate_span(span)` splits the runs so that it is whole runs, `(first, last)` with `last` excluded; a tab or
  a break right before the text stays out of the span. `doc.add_comment_on_text` finds a text and anchors on it.

## Handles

Every handle is checked: `Paragraph`, `Run`, `Table`, `Row`, `Cell`, `StoryItem`, `doc.section(i)` and the
`HeaderFooter` and `FootnoteEndnote` reached from them raise `StaleElementError` once an edit has retired
them, and the message names the call that did (`First invalidated by Document.add_paragraph`). What each edit
retires:

| Edit | Retires |
|---|---|
| formatting setters (font, paragraph format, style, alignment, numbering, cell width and shading, table style, borders), the document defaults (`set_default_paragraph_format`), `run.add_tab()`, `run.add_break()`, `add_bookmark`, `add_style`, `set_style`, page setup (`update_section`, `doc.section(i).margin_top = ...`), properties, saving, rendering, reading | nothing |
| `Run.text = ...` | story items |
| `replace_xml` on a paragraph, run, table or cell | the handles inside that element (its own handle stays valid) |
| an edit of one paragraph: `paragraph.text = ...`, `paragraph.replace_text`, `paragraph.add_run`, `add_hyperlink`, `split_run`, `run.add_field`, `run.add_picture`, `run.remove()` | the runs of that paragraph and story items |
| an edit of one cell: `cell.add_paragraph`, `cell.add_table`, `cell.add_picture`, `cell.replace_text` | what that cell holds and story items |
| blocks: `add_paragraph`, `add_table`, `insert_paragraph`, `insert_table`, `add_bullet_list_item`, `add_numbered_list_item`, `doc.add_picture`, `add_chart`, `insert_html`, `remove_content`, `remove_content_range`, `pop_content`, `move_content`, `clone_content`; `cell.text = ...`, `add_footnote`, `add_endnote`, a header's or footer's `add_paragraph` (which also retires the `HeaderFooter` handles) | every `Run` handle and story items, and what was removed; paragraphs, tables, rows, cells and `doc.section(i)` stay valid |
| rows, columns, merges: `table.add_row()`, `remove_row(i)`, `clone_row`, `insert_column`, `delete_column`, `set_cell_grid_span`, `cell.merge`, `cell.split` | the same, and that table's rows and cells (the `Table` stays valid) |
| `set_header`, `set_footer` | `doc.section(i)` and the `HeaderFooter` handles |
| everything else: replacements in the whole document (`try_replace_text`, `replace_all`, `replace_all_regex`, `replace_text_at`), comments, `add_heading_hyperlink`, `insert_document`, `set_story_text`, accepting or rejecting revisions, the font table (`embed_font`, `set_font`, `remove_font`, `remove_embedded_font`, their `_at` twins, the embedding flags) | take every handle as retired |

This is for paragraphs and tables directly in the body, with no tracked changes being recorded: inside a content
control, a nested table, a header or a note, or under `doc.track_changes`, an edit may retire more.

Re-navigate from `doc` after an edit (`doc.paragraphs[i].runs[j]`, `doc.tables[t].cell(r, c)`,
`doc.section(i).header`, `doc.story_items`): `doc.paragraphs[2].runs[0].font.bold = True` always works, a run
held across an append does not. When in doubt, re-fetch: a retired handle always raises, it never points at
the wrong element. A note's handle cannot be fetched again: finish with
it before the next edit, or remove the note later by its `id` (`doc.remove_footnote(id)`).

Collect a table's cells once, then edit them: `cell.text = ...` keeps rows and cells valid. Walking handles is
linear on this build: `doc.paragraphs`, and `table.rows`, `row.cells` and `cell.paragraphs` of the body's tables,
resolve without rescanning the document (400 paragraphs and 1,000 cells in 40 tables: under 0.1 s); the first
handle after an edit pays one pass over the document, and a cell of a nested table still reads its story again
(about 15 ms each). Re-walk only after an edit that retires them.

A setter reached through a cell's paragraph or run (`alignment`, `style`, `paragraph_format`, `runs[k].font.*`) and a
cell property setter (`width`, `vertical_alignment`, `shading`, `set_border`, `set_margins`) edit the cell in place: they
cost the same in any row, whatever the body around the table and the size of `styles.xml`, so a table fills cell by
cell in a time linear in its cells. `cell.text` costs the same whatever the body (Edit costs, below). In a cell inside
a content control, a paragraph or run setter still costs a time that grows with the cell's place and the body: for bulk
formatting of such tables, write each table's cell properties with one `table.replace_xml(xml)` (its `table.xml` edited
as a string).

## Edit costs

An edit of a paragraph, a block or a table directly in the body costs the same in a long document as in a short one.
In a document of 1000 paragraphs that oxoffice wrote, after a first edit that reads the document once (about 30 ms):
under 1 ms a call to add, insert, move, copy or remove a block, set `p.text` or `run.text`, replace in one paragraph or
add a picture, and about 3 ms for a row or `cell.replace_text`. What still grows with the document
(`oxoffice limitations docx --json`, id docx-edit-cost-grows):

- A call that searches the whole document (`try_replace_text`, `replace_all`, `add_comment_on_text`): 5 to 25 ms each at
  1000 paragraphs. Make many replacements in one call: `doc.replace_all([(old, new, n), ...])`, or
  `oxoffice docx replace F --map pairs.json -o OUT` (one call, every pair with its count).
- `run.text`, `run.bold`, `p.text` and `p.add_run` inside a table cell: milliseconds in most documents, up to seconds in a
  long one where an element of the body declares its own XML namespace. Set the whole cell with `cell.text`, or write
  its XML with `cell.replace_xml`.
- A table inside another table or a content control: write the outer table once with `table.replace_xml(xml)`.
- The form operations (`validate_form`, `fill_form`, `reset_form`, `protect_form`) check the whole document on each
  call, so pass every rule and assignment in one call (legacy form fields are written in place, content controls
  too).

## Document

| Member | Notes |
|---|---|
| `Document()`, `Document(path or stream)`, `Document.open(path or stream)`, `Document.from_bytes(b)`, `doc.to_bytes()`, `doc.save(path or stream)` | a stream is a binary file object (a `BytesIO`, `open(f, "rb")`). A new document has Word's usual styles (Normal, Title, Subtitle, Heading 1 to 9, No Spacing, Quote, List Paragraph, Caption, Table Grid). `save` writes the package class its extension names (a .dotx saved as .docx becomes a document), and any other extension too, but `save("x.pdf")` raises `ValueError`: convert with `to_pdf()`. `save` refuses the file the document was opened from, however it is spelled or linked; `save(path, overwrite_source=True)` replaces it. Writing is atomic and keeps the file's mode |
| `Document.open_encrypted(path, password)`, `Document.from_encrypted_bytes(data, password)`, `doc.save_encrypted(path, password, *, overwrite_source=False)`, `doc.to_encrypted_bytes(password)` | password-protected files, as `Workbook` and `Presentation` have them: `Document(path)` raises for a protected file, a wrong password raises, and a document opened with a password is saved plain by `save` (use `save_encrypted` to keep it protected). `save_encrypted` refuses the file the document was opened from as `save` does (`overwrite_source=True` replaces it, only when the user asks). Take the password from the user or an environment variable, never from a literal in a script that is kept |
| `Document.from_markdown(text, *, template=None, images=())`, `Document.open_markdown(path, *, template=None, images=())` → `(Document, diagnostics)` | CommonMark with GitHub tables and strikethrough: headings get Heading N, lists numbering, tables a header row, links hyperlinks, images inline pictures scaled to the text column, block quotes Quote, code HTML Preformatted. Images come from `images=[(name, data, content_type), ...]` only (`[("pic.png", data, "image/png")]` for `![x](pic.png)`), not from the disk: `oxoffice docx convert` reads the files next to the input. `template` is a `Document` or a path whose styles, numbering, headers and footers the new one takes. Each `HtmlDiagnostic` (`location` such as `"bytes 0..23"`, `message`) names what was dropped or approximated |
| `Document.from_html(html, *, images=())`, `Document.open_html(path, *, images=())` → `(Document, diagnostics)`, `doc.insert_html(html, *, after=paragraph, images=())` → diagnostics | HTML the same way: safe links and data-URI images kept (a `javascript:` link loses its target), `insert_html` after a body `Paragraph` (required: `doc.paragraphs[-1]` for the end). Each `HtmlDiagnostic` has `location` (`html/body/p[1]/a[2]`), `message` and the CSS `property` it is about, or None. Both importers keep a space before or after an underlined, struck, bold or italic span outside it, collapse spaces on both sides of a span edge into one (`a <s>b </s> c` reads `a b c`), and keep `&nbsp;` |
| `paragraphs`, `tables`, `sections`, `styles`, `stories`, `story_items`, `header_footer_variants`, `hyperlinks`, `comments`, `revisions`, `bookmarks`, `fonts` | read-only collections (sections and styles are tuples of snapshots; `revisions` covers every story, `r.story.kind`) |
| `pictures()`, `content_controls()` | methods, each a tuple (below) |
| `core_properties` → `CoreProperties` | `title`, `author`, `subject`, `keywords`, `category`, `comments`, `last_modified_by`, `content_status`, `language`, `identifier`, `version` (strings), `created`, `modified`, `last_printed` (`datetime` or None), `revision` (int): read and set |
| `add_style(name, style_type="paragraph", *, style_id=None, based_on=None, next_style=None, font_name=, font_size=, bold=, italic=, color=, space_before=, space_after=, left_indent=, right_indent=, first_line_indent=, underline=, alignment=, line_spacing=, keep_with_next=, keep_together=, page_break_before=, shading=, borders=, tab_stops=)` → `Style` | as python-docx's `styles.add_style`: unless given, the id keeps the letters, digits and hyphens of the name (`"Note box"` → `Notebox`). `based_on` and `next_style` take an id or a name. Lengths and `font_size` in EMU (`oxoffice.docx.Pt(11)`); `line_spacing` a number of lines (`1.15`, `2`) or a length; `borders` maps an edge to `(style, eighths of a point, colour)`, `tab_stops` lists `(position, WD_TAB_ALIGNMENT, WD_TAB_LEADER or None)`. `KeyError` for an unknown base, `ValueError` for a duplicate or for paragraph keywords on a character style |
| `set_style(style, *, based_on=, ...)` → `Style`, the keywords of `add_style` | changes an existing style, chosen by id or name; what it is not given keeps its value (None is not given, but `line_spacing=None` clears the spacing); `borders` sets the edges it names (the others stay), `tab_stops` replaces the whole set. It cannot remove a theme font or a theme colour the style already has, which Word keeps using over `font_name` / `color`. `KeyError` for an unknown style, and on any error the document is left unchanged |
| `remove_style(style)` → bool, `set_default_style(style)`, `default_font_name`, `default_font_size` (get and set) | the default font writes `w:docDefaults`; styles that set their own font, such as headings, keep it |
| `default_paragraph_format` → `DefaultParagraphFormat` (`space_before`, `space_after`, `line_spacing`, each None when unset), `set_default_paragraph_format(*, space_before=, space_after=, line_spacing=)` | the spacing every paragraph inherits unless its style or itself sets one (`w:pPrDefault`; a new document: 8 pt after, 1.08 lines). `space_before` and `space_after` take lengths (`oxoffice.docx.Pt(6)`); `line_spacing` a number of lines (`1.15`, the rule of Word's own default) or a length, which writes an exact pitch; a bool raises `TypeError`. Reading gives a float for a multiple, which writes back unchanged. An omitted keyword keeps its value, None clears it. The format is a snapshot: read it again after setting. Retires no handle |
| `add_bullet_list_item(text, level=0)`, `add_numbered_list_item(text, level=0, *, restart=False)` → `Paragraph`, `restart_numbering(paragraph, *, start=1)` → `num_id` | append to the document's plain bullet or decimal list, continuing the last body paragraph on it; `restart=True` starts a new count at 1 (Word's Restart at 1), and the items added after it continue that count. `restart_numbering` moves that paragraph and the rest of its list (the later items at its level or deeper, up to the next item above it) to a new instance counting from `start`, and returns its `num_id`; a paragraph numbered through its style (Word's `List Number`, a numbered heading) gets its own numbering and keeps its style. A paragraph that shows no number (no list, a bullet) raises |
| `add_numbering_definition([oxoffice.docx.ListLevel(format="decimal", text="%1.", start=1, left_indent=, hanging_indent=, font=), ...])` → definition id, `ListLevel.checklist(checked=False)`, `add_numbering_instance(definition_id, *, start=None, level=0)` → `num_id`, `link_style_to_numbering(style, num_id, level)` | a custom list: define its levels once, make an instance (`start` writes a `w:startOverride`), then `paragraph.numbering = (num_id, level)` or link a style to it. The ids returned keep naming the same definition and instance after any later edit (a note, a picture...), and a save numbers them by first use in the body. `checklist` gives a ballot-box level; `font="Symbol"` sets the font of a level's number or bullet |
| `add_paragraph(text="", style=None)`, `insert_paragraph(bi, text, style=None)`, `add_heading(text="", level=1)`, `add_page_break()` → `Paragraph`, `add_table(rows, cols, style=None)`, `insert_table(bi, rows, cols)` → `Table` | append or insert at body index `bi`; `style` an id or a name (`KeyError` when the document lacks it); `add_heading` uses Title for level 0, Heading N otherwise. The four refuse, changing nothing, when the namespaces the document keeps could not be saved |
| `add_picture(image, filename=None, width=None, height=None, *, after=None, options=None)` → `Picture` | a picture in a new paragraph at the end of the body, or after a `StoryItem` or `Picture`. `image`: bytes, a path or a binary stream. Both sizes or neither (the image's own size); one alone raises `DocxError`. `options=oxoffice.docx.PictureOptions(description=, title=, decorative=False, name=, crop=(left, top, right, bottom), placement="inline", horizontal_relative_from="page", vertical_relative_from="page", horizontal_offset=, vertical_offset=, horizontal_alignment=, vertical_alignment=, distances=, relative_height=)`: `description` is the alt text, `decorative=True` marks it decorative, `crop` in fractions, `placement` `inline` / `square` / `tight` / `top_and_bottom` / `behind` / `in_front`, alignments such as `"right"` or `"top"`, offsets in EMU, `relative_from` such as `"margin"` or `"paragraph"` (`ValueError` for an unknown one) |
| `pictures()` → tuple of `Picture` (`relationship_id`, `name`, `description`, `title`, `decorative`, `anchored`, `width`, `height`, `content_type`, `bytes`, `media_part_name`, `external_url`, `story`, `occurrence`, `location`), `set_picture_size(picture, width, height)`, `set_picture_sizes_for_relationship(rid, width, height)` → count | every picture of the body, table cells, headers and footers (`story.kind`); a `Picture` resizes that picture only, a relationship id every picture showing it |
| `clone_content(handle, bi)` | copies a block to body index `bi`, with its formatting, fields and bookmarks (a copied bookmark is renamed, `MailMerge1`...); comment anchors are not copied |
| `move_content(source, destination)`, `pop_content(bi)` → `ContentFragment`, `insert_content(bi, fragment)`, `remove_content(bi)`, `remove_content_range(start, end)` → count | `destination` of `move_content` is counted before the move (moving the 2nd of ABCDE to 3 gives ACBDE). Removing content never leaves a comment without an anchor: a comment it covers whole goes with its replies; a removal that would cut a comment in part, and `pop_content` of content that carries a comment, raise `DocxError` and change nothing. Move the thread first, or use `move_content`, which keeps it on the moved block. `remove_content_range` removes body indices `start` to `end` (excluded) in one edit, with the same comment rule: use it for more than a few blocks, since each `remove_content` call costs a pass over the document (removing 95 blocks of a 140-block document: 0.36 s block by block, 0.05 s as a range; 100 of 1,100 blocks: 4 s and 1 s). `DocxError` for a reversed range or one outside the body, 0 for an empty range. Removing a picture also removes its image part once nothing else uses it (`pop_content` keeps it, for the fragment) |
| `set_story_text(item, text)` | replaces a paragraph's text, keeping the first run's formatting (any story); a `\t` or `\n` in `text` is written as a tab or a line break |
| `split_run(body_index or paragraph, run_index, character_offset)` | splits one run in two at a character offset; body paragraphs only |
| `update_section(i, *, margin_top=, orientation=, page_width=, ...)` → `Section`, `section(i)` → `SectionHandle`, live | `doc.sections` are snapshots; write the page setup with `update_section` or on `doc.section(i)` (`margin_top`, `top_margin`, `left_margin`, `right_margin`, `bottom_margin` (EMU, read and write), `page_width`, `orientation = "landscape"`, `gutter`, `header_distance`, `different_first_page_header_footer`...). Switching the orientation swaps width and height |
| `insert_section(i)`, `remove_section(i)` | `insert_section` adds a section break at section index `i` (an empty paragraph carries it: `len(doc.sections)` after the last one's content); a new section copies the previous one's page size, margins and columns; `remove_section` removes that break, the paragraphs stay |
| `create_section_story(i, kind, variant)` → `Story`, `unlink_section_story(i, kind, variant)` → `Story`, `link_section_story(i, kind, variant, story)` → `Story` | the lower-level header and footer calls: `kind` `"header"` / `"footer"`, `variant` `"default"` / `"first"` / `"even"`; fill a story with `insert_content(story, fragment)` |
| `try_replace_text(old, new, *, expect=None)` → int, `replace_all([(old, new, expect), ...], *, allow_unreached=False)` → counts, `replace_all_regex([(pattern, repl), ...])` → int, `replace_all_regex_expected([(pattern, repl, expect), ...])` → counts | literal and regex replacement across runs, in the body, its tables, content controls, tracked insertions, simple fields, smart tags and text boxes (a Word text box once), headers and footers with their tables (once per variant part), footnotes and endnotes. A match across the edge of a content control, an insertion or a simple field is not replaced, nor chart labels (the counts match `oxoffice docx text`): rename a category in the chart's data. With `expect=N`, a different count raises `ReplacementCountError` and changes nothing (`replace_all`: the pairs in order, a later one sees what an earlier one wrote, all or nothing; it also raises `UnreachedTextError` when a pair's text is still in a paragraph after its replacement, outside the comments, unless `allow_unreached=True`) |
| `replace_all([(old, new), (old, new, expect), ...], *, allow_unreached=False)` → tuple of counts | several literal replacements in one call, in order, all or nothing: a pair whose `expect` is not met raises `ReplacementCountError` (naming the pair), and a pair whose text is still in a paragraph after its replacement, outside the comments, raises `UnreachedTextError` unless `allow_unreached=True`; either way nothing changes |
| `replace_text_at(item, old, new, *, expect=None)` → int | the same replacement in one `StoryItem` only (`doc.story_items`): a body paragraph or table, a table cell's paragraph, a header, footer or footnote paragraph. A Word text box: both its copies (DrawingML and the VML fallback) are edited and counted once; copies that differ raise `DocxError`, nothing changed. For one body paragraph or cell, `Paragraph.replace_text` and `Cell.replace_text` |
| `bookmarks` → tuple of `Bookmark` (`id`, `name`, `text`, `range`, `direct_range`, `issue`), `add_bookmark(name, range)` → id | `add_bookmark` takes a body `RunRange` and refuses a name that differs from an existing one only by case (Word matches bookmark names in any case, and so do REF and the other fields); `direct_range` gives it back that way (None for a bookmark in a table cell or a content-control block), `range` counts paragraphs through tables; `issue` describes a broken marker, None otherwise |
| `set_header(text)`, `set_footer(text)`, `add_hyperlink_to_story(story, text, url)` | `set_header` / `set_footer` replace the default story's content (fields included); a comment anchored only in the replaced header or footer goes with it, replies included |
| `add_footnote(reference, text="")`, `add_endnote(reference, text="")` → `FootnoteEndnote` (`id`, `paragraphs`, `tables`, `add_paragraph(text)`, `add_table(r, c)`, `delete()`), `remove_footnote(id)`, `remove_endnote(id)`, `set_note_policy(family, *, format=None, start=None, restart="continuous", placement=None)` | `reference` is a body paragraph or its last run: the reference ends it. `family` `"footnote"` / `"endnote"`, `format` `decimal`, `upperRoman`, `lowerRoman`, `upperLetter`, `lowerLetter`, `chicago` (`*`, `†`, `‡`, `§`, then doubled), or None for the family's default, as in Word: footnotes 1, 2, 3, endnotes i, ii, iii (a PDF draws them so when the file sets no format); `doc.section(i).set_note_policy` for one section. The reference takes Word's `FootnoteReference` / `EndnoteReference` style; as in Word, the note's number is followed by a space run, so its text reads back with a leading space (`note.paragraphs[0].text == " text"`), and a new notes part gets Word's separator notes. `remove_footnote(id)` removes a note by the `id` its handle had, after any later edit |
| `set_page_color("FDF6E3")`, `set_text_watermark(text)`, `set_image_watermark(data, filename, width, height)`, `doc.section(i).set_page_border(edge, *, style="single", width=8, space=0, color="000000")`, `doc.section(i).remove_watermark()` | page colour: six hex digits, no `#`, writes `w:background` and turns on its display (no getter); watermarks are VML shapes in the headers (Google Docs drops them), `doc.section(i).set_text_watermark(text, width=, height=, font_size=, rotation=, color=, opacity=)` for one section; a page border per edge `top`, `left`, `bottom`, `right`, `width` in eighths of a point |
| `text()`, `text_report()` → `TextReport` (`text`, `scope`, `diagnostics`: `TextDiagnostic`), `to_markdown()`, `to_html()` (str), `to_odt()` → `OdtExportResult`, `to_rtf()` → `RtfExportResult`, `to_epub()` → `EpubExportResult` (each `bytes`, `diagnostics`) | `text()` is what `oxoffice docx text` prints (body, then the other stories), Markdown and HTML what `convert` writes (a chart as a table of its cached data). What a format cannot hold is a diagnostic of the result (`OdtDiagnostic` and `EpubDiagnostic`: `path`, `message`; `RtfDiagnostic`: `offset`, `destination`, `message`): read them. RTF and ODT keep equations (Word and LibreOffice read them back as equations), RTF also paragraph styles and each section's page size, orientation, margins and columns |
| `word_count()`, `character_count(*, include_spaces=True)`, `page_count(*, font_dir=None)` | body and tables, as Word counts them; pages from oxoffice's layout |
| `validate()` → `ValidationReport` (`is_valid`, `findings`: `ValidationFinding` `severity` `"error"` / `"warning"`, `message`), `oxoffice.docx.validate_file(path)`, `oxoffice.docx.validate_bytes(data)` | the checks of `oxoffice docx validate`, on the document as it would be saved now, or on a file that may not even open (a truncated part is an error naming it); a header or footer relationship that points at another kind of part is an error |
| `part_names()` → tuple of str, `part_xml(name)` → str | every entry `to_bytes()` would write now (absolute names, sorted), `/[Content_Types].xml`, `/_rels/.rels` and every `.rels` part included, and one entry's XML as a save would write it now, edits included: `doc.part_xml("word/styles.xml")`, `doc.part_xml("word/_rels/document.xml.rels")` to resolve a relationship id, instead of unzipping. Read-only: write through an API or an element's `replace_xml` ("Raw XML"). The leading slash is optional; `DocxError` for a missing or a binary part, and both raise, as `to_bytes()` would, when the package cannot be saved as it stands |
| `sign(private_key, certificate)` → report, `verify_signatures()` → tuple of reports | a package signature over every part and relationship, written by the next `save`: `private_key` and `certificate` are the bytes of a PKCS#8 RSA key and an X.509 certificate (DER or one unencrypted PEM block each). A report is a dict: `signature_part`, `signer` (`subject`, `issuer`, `serial_number`), `cryptographically_valid`, `coverage_complete`, `covered_parts`, `covered_relationships`, `issues` (`kind` such as `changed_reference`, `details`); `verify_signatures()` checks the document as it is now (an empty tuple when unsigned), so any edit after signing shows. A signed package or one with external relationships raises `PackageError`. Certificate trust is not checked (`references/cli.md`, Signatures) |
| `render_template(data)` → tag count | `{{ path.to.value }}` tags (across runs, first run's format) and `{% for x in path %}` / `{% if path %}` blocks, each marker alone in its paragraph, closed by `{% endfor %}` / `{% endif %}`. Values render as JSON writes them: pass formatted strings. A missing path raises `DocxError` naming the tag, nothing changed |
| `insert_document(other, *, at, policy=None)`, `import_fragment(destination, fragment, *, policy=None)`, `DocumentFragment.from_range(document, start, end)` | the body of another document before body index `at` (`len(doc.paragraphs) + len(doc.tables)` for the end of a plain body), with its styles, lists, pictures, links, footnotes, endnotes and comments; or the body items of `other` from `start` up to `end` excluded, both `ContentLocation(story, "paragraph", [i])` on `other`'s body story (`next(s for s in other.stories if s.kind == "body")`), imported at a `ContentLocation` of `doc` (`ContentLocation.end(story)` for the end of a story, `ContentLocation.control_end(story, control_index)` for the end of a block content control's content; `is_end` tells whether a location is one). `insert_document` without a policy gives the text the target's formatting, as Word's Insert > Text from File: a style the target defines under the same id and type keeps the target's definition, `other`'s document defaults are not written onto its text, and each inserted list is numbered on its own (it restarts at 1, as each chapter's list does in Word). A policy, and `import_fragment` without one (`reuse_equivalent()`), keep the source's named styles: identical styles are reused, a different one comes in under a new id (`Heading1Merge1`), and a list reuses an equivalent numbering of the target, so it continues it (`.with_numbering_reuse(False)` restarts it). Only `insert_document` with a policy also brings the source's default paragraph style and document defaults, in `NormalMerge1`; with `import_fragment`, text that names no style takes the target's default paragraph style and document defaults (a body font kept in the source's defaults is lost); `policy=oxoffice.docx.FragmentConflictPolicy.rename_all()` renames every style; `.with_related_part_reuse(bool)`, `.with_style_reuse(False)`, `.with_destination_formatting(True)` (the target's formatting)... Headers, footers and page setup of `other` are not copied. Each inserted picture keeps its own bytes, even when the target holds the same pictures; a style id that the styles part defines twice maps to its first definition, no `Merge1` copy; a new `oxoffice.docx.Document()` goes into a document from Word, Google Docs or python-docx |
| `custom_properties` → `CustomProperties` (`get(name)` → `CustomProperty` or None, `set(name, value)`, `delete(name)` → bool, `items()` → `(name, CustomProperty)` pairs, iteration and `len` in file order), `app_properties` → `AppProperties`, `settings` → `Settings` | custom properties: `value` str, int, float, bool or `oxoffice.docx.CustomFileTime("2026-10-31T00:00:00Z")` for a date; `CustomProperty` has `name`, `pid`, `fmtid` (the property's id and format GUID), `type` (`lpwstr`, `i4`, `r8`, `bool`, `filetime`...) and `value`; `custom_properties[name] = value`, `del custom_properties[name]` and `name in custom_properties` work as on a dict, `custom_properties[name]` gives the `CustomProperty` (`KeyError` when absent): `{n: p.value for n, p in doc.custom_properties.items()}` lists them; Google Docs drops them. App properties: `company`, `manager`, `template`, `application` (get and set), `pages`, `words`, `characters`, `characters_with_spaces`, `lines`, `paragraphs`, `application_version`, `presentation_format`, `slides`, `hidden_slides`, `multimedia_clips`, `total_time`, `scale_crop`, `links_up_to_date`, `shared_document`, `hyperlinks_changed` (read-only; the last ones are None in a Word file, they matter for a deck). Settings: `track_revisions`, `odd_and_even_pages_header_footer` (get and set) |
| `content_controls()` → tuple of `ContentControl` (`tag`, `alias`, `id`, `type`, `text`), `set_content_control_value_by_tag(tag, value, *, date_names_fallback=None)`, `set_content_control_value_by_alias(alias, value, *, date_names_fallback=None)` → count, `fill_content_control_tags([(tag, value), ...], *, date_names_fallback=None)` → counts | body controls; `type` such as `plain_text`, `rich_text`, `dropdown_list`, `combo_box`, `date`, `checkbox` (`"true"` / `"false"` ticks a box). An unknown tag or alias raises `KeyError`. As Word does, the placeholder flag goes, a date control takes `YYYY-MM-DD`, or `YYYY-MM-DDTHH:MM[:SS]` when its format shows a time (a time it cannot show raises), gets `w:fullDate` and shows the date in its format (Word's patterns; full month and day names (`MMMM`, `dddd`) in English, French, German, Spanish, Italian, Portuguese or Dutch, short ones (`MMM`, `ddd`) in English, AM/PM in US English, after the control's language; others raise `ValueError` unless `date_names_fallback="fr"` (any of those seven languages, or a tag such as `"de-AT"`; another raises `ValueError`) names the language whose names the control takes: short names need `"en"`, AM/PM `"en-US"`, a control in a shipped language keeps its own names; the keyword is also on `bind_content_controls`, `fill_form`, `reset_form`, `validate_form` and `protect_form`; `oxoffice limitations docx --json`, id docx-date-control-names), and a drop-down takes one of its items, by value or display text, and shows the display text (another value raises `ValueError` naming the items) |
| `insert_content_control(destination, placement, kind, tag=None, alias=None, lock=None, appearance=None, placeholder=None)`, `set_content_control_type(location, oxoffice.docx.ContentControlTypePayload.checkbox())`, `set_content_control_tag`, `set_content_control_alias`, `set_content_control_lock`, `set_content_control_appearance`, `set_content_control_placeholder(location, value)`, `remove_content_control(location)`, `unwrap_content_control(location)`, `move_content_control(source, destination)`, `clone_content_control(source, destination)`, `repeat_content_control(location)`, `add_custom_xml_store(item_xml, schema_uris=())` → item id, `set_content_control_binding(location, store_item_id, xpath, prefix_mappings=None)` | authoring content controls (recipe: Form fields). Every location is a `ContentLocation(item.story, item.kind, item.index_path)` built from a `doc.story_items` item, again after each edit (an edit makes the earlier ones stale), or `ContentLocation.end(story)`. `insert_content_control` writes an empty control before the destination: `placement` `block`, `row`, `cell`, `paragraph` or `inline`, `kind` `rich_text` or `plain_text` (another kind raises `DocxError`). `set_content_control_type` then makes it another type: `ContentControlTypePayload.rich_text()`, `plain_text()`, `date(format)`, `checkbox()`, `combo_box(items)`, `drop_down_list(items)` (items `(display text, value)` pairs), `picture(relationship_id)`, `group()`, `repeating_section()`, `repeating_section_item()`. Lock `unlocked`, `sdtLocked`, `contentLocked` or `sdtContentLocked`, appearance `boundingBox`, `tags` or `hidden`; None clears a field. `unwrap` keeps the content, `remove` drops it; `move` keeps the id within one story, `clone` gives a new one; `repeat` adds an item to a repeating section. The value still goes through the setters above. A refusal raises `DocxError` and changes nothing; the CLI has no command for it |
| `bind_content_controls({key: value, ...})` → count, `legacy_form_fields()` → tuple of `LegacyFormField` (`name`, `type` `"text"` / `"checkbox"` / `"dropdown"`, `value`, `default_value` (None when unset), `choices`, `enabled`, `calculate_on_exit`, `source_part`, `ordinal`), `set_legacy_form_field_value(name, value, *, source_part=None, ordinal=None)` → `LegacyFormField` | `bind_content_controls` sets body controls by tag or alias in one call, as `oxoffice docx fill --values` does (0 when no key matches: check the count). Legacy fields are Word's older form fields (`FORMTEXT`, `FORMCHECKBOX`, `FORMDROPDOWN`): a text field takes a str, a check box a bool, a drop-down the index of one of its `choices`; an unknown name raises `ValueError`, an index out of range `XmlError`; `source_part` and `ordinal` pick one of several fields sharing a name |
| `run.add_legacy_form_field(definition)`, `insert_legacy_form_field(StoryRunPosition(item=, run_index=), definition)`; definitions `oxoffice.docx.LegacyFormFieldDefinition.text_input(*, value="", default=None, input_type="regular", max_length=None, format=None, name=None)`, `.checkbox(*, checked=False, default=False, size_half_points=None, name=None)`, `.drop_down_list(choices, *, selected_index=0, default_index=0, name=None)` | a new legacy field after the run, or before run `run_index` of a story paragraph (headers and footers included). `value`, `checked` and `selected_index` are its current value, `default` and `default_index` its default (`w:default`, read back as `default_value`); each also takes `enabled`, `calculate_on_exit`, `help_text` and `status_text` (`("text", "...")` or `("autoText", name)`). `input_type` `number`, `date`, `currentDate`, `currentTime`, `calculated` as in Word's Text Form Field Options. An invalid definition raises before anything changes |
| `validate_form(rules)` → tuple of `FormValidationIssue` (`target`, `source_part`, `ordinal`, `message`), `fill_form(rules, assignments)` → counts, `reset_form(rules)` → counts, `protect_form(rules, protection)` | a Word form: body content controls by tag and legacy fields of every story, checked against rules you pass each time (the file stores none). `oxoffice.docx.FormFieldRule(target=, reset=, required=False)`; targets `FormFieldTarget.content_control_tag(tag)` (every control with that tag) or `FormFieldTarget.legacy(f.source_part, f.ordinal)` for an `f` of `legacy_form_fields()`; values `FormFieldValue.text(s)` (a text field, a date control as `YYYY-MM-DD` or, when its format shows a time, `YYYY-MM-DDTHH:MM[:SS]`, a combo box or drop-down control: one of its items, by value or display text), `.checked(b)` (check boxes), `.selected_index(i)` (a legacy drop-down); resets `FormResetValue.value(v)` or `.placeholder(text)` (content controls only). `validate_form` changes nothing and lists each empty required field (`"required value is empty"`) and each value its control does not accept (`"current form value is invalid"`). `fill_form` takes `FormFieldAssignment(target=, value=)`s for targets the rules name, `reset_form` writes each rule's reset; both return, per assignment or rule, the number of fields reached, and neither checks `required`: `validate_form` after. `protect_form` refuses an invalid form, else writes the protection (mode `"forms"` only, below). All or nothing: an unknown target, a target no rule names or a value of the wrong kind raises `DocxError` (a date or an item that does not fit `XmlError`) and changes nothing. Each call checks the whole document, about 0.1 s at 25 paragraphs and seconds at 1000: one call for every field |
| `document_protection` → `DocumentProtection` or None, `set_document_protection(oxoffice.docx.DocumentProtection(mode=, enforcement=None, formatting=None, ...))`, `remove_document_protection()` → the removed one or None, `add_story_permission_range(range, *, editor=None, group=None)` → id | Word's Restrict Editing (`w:documentProtection`): `mode` `"readOnly"`, `"comments"`, `"trackedChanges"` or `"forms"`, and `enforcement=True` to enforce it (None writes it unenforced). oxoffice derives no password: `hash`, `salt`, `spin_count` and the algorithm fields (`provider_type`, `algorithm_class`, `algorithm_type`, `algorithm_sid`, all None without a password) are written as given, and without them the protection has no password. `add_story_permission_range` lets one `editor` (an account such as `"user@example.com"`) or one `group` (`"everyone"`) edit a `StoryRunRange` of a protected document (`w:permStart` / `w:permEnd`) |
| `set_mail_merge_package(oxoffice.docx.MailMergePackageOptions(source, *, settings=None, mappings=(), recipients=()))`, `mail_merge_package()` → options or None, `remove_mail_merge_package()` → bool, `prepare_mail_merge_data(*, policy="offline", external_records=None)` → `MailMergePreparedData` (`records`: dicts, `diagnostics`: `MailMergePackageDiagnostic` `kind`, `message`) | Word's mail-merge setup, without merging. `source`: `MailMergePackageSource.embedded(columns, records)` (rows of strings, stored offline as a custom XML table that oxoffice reads back, not a data source Word is known to read) or `.external(uri)` (a file or a connection, stored as a declaration: oxoffice opens nothing, Word connects when the user merges). `oxoffice.docx.MailMergeSettings(main_document_type="formLetters", data_type="textFile", query=, destination=, ...)` is Word's `w:mailMerge`; `MailMergeSettings` also reads and takes `link_to_query`, `connect_string`, `do_not_suppress_blank_lines`, `address_field_name`, `mail_subject`, `mail_as_attachment`, `view_merged_data`, `active_record`, `check_errors`; `MailMergeFieldMapping(column, source_name, mapped_name, *, language=None, dynamic_address=None)` maps a column to one of Word's address roles (`FirstName`, `LastName`, `EmailAddress`, `Address1`, ...; another raises `DocxError`); `MailMergeRecipient(column, unique_tag, active=True)` includes or leaves out a recipient. `prepare_mail_merge_data()` gives the embedded records as dicts; with mappings or recipients it gives none and an `unsupported_source` diagnostic, for an external source `external_source_blocked` (`policy="caller_supplied", external_records=rows` passes rows you read yourself). To merge with oxoffice: per record, a copy of the document and `update_fields(merge_fields=record)` fills its `MERGEFIELD`s |
| `set_hyperlink_url(hyperlink, url)`, `remove_hyperlink(hyperlink)` | `hyperlink` from `doc.hyperlinks`. Removal keeps the text. After a removal or an added link, the older entries of that story raise `DocxError`: re-fetch `doc.hyperlinks` |
| `image_data(rid)`, `replace_image(rid, bytes)`, `replace_image_for_story(story, rid, bytes)` | the relationship id is the `r:embed` of the picture (`Picture.relationship_id`). `replace_image` keeps the old extent |
| `add_comment(RunRange or StoryRunRange, *, author, text, initials=None, date=None, undated=False)` → id | `RunRange(start=RunPosition(body_index=, run_index=), end=...)`, end exclusive, body paragraphs; `StoryRunRange(start=StoryRunPosition(item=, run_index=), end=...)` for a table cell or another story's paragraph item, or `StoryRunPosition(paragraph=p, run_index=)` from a `Paragraph` handle. Dated now, in UTC, unless `date` gives an RFC 3339 time or `undated=True` writes none (both together raise `ValueError`). Ids stay stable across saves |
| `add_comment_on_text(anchor, *, author, text, occurrence=0, tables_only=False, initials=None, date=None, undated=False)` → id | anchors on exactly `anchor`, splitting runs with their format kept, table cells included: `occurrence` counts from 0 over the main story in document order, body and table cells together, or over the table cells only (nested tables included) with `tables_only=True`. The anchor is read back on a staged copy before anything changes; an occurrence out of range or an anchor oxoffice would place elsewhere raises `DocxError`. Dated as `add_comment` |
| `reply_to(parent_id, *, author, text, date=None, initials=None, undated=False)` → id, `resolve_comment(id, *, resolved=True)`, `remove_comment(id)` (`Comment.durable_id` and `date_utc` are strings, None when the file lacks them) | a reply gets its own range over its parent's text and its own reference mark, as Word gives it; `initials` are written on the reply. A comment oxoffice writes opens with Word's annotation mark run (`w:annotationRef`, CommentReference style, in a CommentText paragraph; both styles are added when missing): in the comment's story item, `item.paragraph.runs[0]` is that empty run |
| `move_comment_to_text(id, anchor, *, occurrence=0)`, `move_comment(id, range)` | moves a thread onto exactly `anchor` (occurrences counted as `add_comment_on_text` does) or onto a `StoryRunRange` (a `Comment.anchor` read back works), keeping its id, author, date, text and resolved flag, with its replies: each reply with its own range moves with the root (`move_comment` onto the root's own range gathers replies an older move left behind). An emptied Google `goog_rdk` wrapper goes. A reply id (move its root), a reply whose anchor is incomplete (a reference without a range, a start alone), an unknown id or a text not found raises `DocxError` |
| `accept_all()`, `reject_all()`, `accept_revision_id(id)`, `reject_revision_id(id)`, `accept_revisions_by_author(a)`, `reject_revisions_by_author(a)`, `accept_revisions_in_date_range(*, start, end)`, `reject_revisions_in_date_range(*, start, end)` | every supported story; dates as RFC 3339 strings |
| `track_changes(author, *, timestamp=None, undated=False)` → `TrackedChanges`, also a context manager (`with doc.track_changes("Reviewer"):`), `tracked_changes` (`revision_ids`: the ids of the revisions it wrote, in order; `stop()` ends it, as leaving the `with` does) | until it ends, the edits Word records as revisions are written as tracked changes by `author`: text and replacements in any story, run, paragraph, table, row, cell and section properties, paragraphs, tables and rows added or removed, pictures, fields and links, notes, `move_content`; edits Word records no revision for (styles, settings, comments, bookmarks...) run as usual; any other edit raises `DocxError` and changes nothing. `timestamp` is RFC 3339, the time of the call when absent |
| `compare(edited, author, timestamp, *, granularity="run", ignore_comments=False, ignore_formatting=False, ignore_whitespace=False, ignore_fields=False, ignored_stories=None)` → diagnostics (`ComparisonDiagnostic`: `location`, `message`) | turns `doc` into the redline of `doc` → `edited`; `granularity="word"` marks only the changed words (one deletion then one insertion per changed stretch, whole words in runs; the same text split into other runs is no change; paragraphs merged, split, added or removed, table cells included, become whole tracked paragraphs; the edited side first takes the original's bookmark ids and `_Toc` names, so versions whose TOC bookmarks Word renamed or renumbered compare), `ignore_comments=True` keeps `doc`'s comments and compares the rest, `ignored_stories=["header", "footer"]` keeps those stories of `doc`. A whole tracked paragraph carries its simple fields (`Run.add_field`, the `PAGEREF`s `rebuild_toc` writes), in a link or nested in another field too, in Word's complex form, and its links as `HYPERLINK` fields. Footnotes and endnotes added, removed or moved show with their reference. A paragraph whose bookmarks differ (a heading that gains a `_Toc` bookmark from a TOC rebuilt in one version only, a `_Ref` one from a cross-reference added in Word) is deleted and inserted whole, a bookmark both hold written once; it still raises `DocxError` when such a bookmark starts or ends inside its text, sits in a link or a control, or the paragraph holds a complex field or a comment range both hold (`oxoffice limitations docx --json`, id docx-compare-bookmark-change): compare before rebuilding a TOC, then rebuild the TOC of the accepted result. A block content control added, removed or moved whole (Word's TOC sits in one) shows its paragraphs and tables as revisions; oxoffice resolves it to either version, but Word's Accept All or Reject All of a plain one (not a TOC) leaves an empty control (id docx-compare-block-control-in-word): resolve such a redline with oxoffice. A chart whose data changed shows as the old chart deleted and the new one inserted: accepting gives the edited chart, rejecting the original (both chart parts stay in the package). `doc` may already hold tracked changes (an earlier redline): a paragraph, table or content control holding a revision stays as it is when `edited` has it unchanged, and an edit that touches one raises `DocxError` naming it (`body/paragraph[0]`) |
| `rebuild_toc()` → `TocRebuildReport` (`entry_count`, `bookmark_count`, `diagnostics`, `diagnostic_count`) | the entry of a numbered heading gets a left stop after its number; `\o "1-N"` bounds the entries, `\u` adding the paragraphs whose outline level lies within it |
| `insert_toc(bi, max_level=3)` | inserts a TOC field (`TOC \o "1-N" \h`) at body index `bi`, before or after the headings (with none yet, an empty paragraph after it ends the field); `rebuild_toc()` then fills it with entries linked to the headings, their page numbers and the `TOC1`... styles. `rebuild_toc()` still refuses a TOC field held in a single paragraph, as Word writes one that found no entries: remove that paragraph (`remove_content(bi)`) and `insert_toc` a new one |
| `update_page_fields()` → int, `update_layout_backed_fields()` → `LayoutBackedFieldUpdateReport` (`page_fields`, `num_pages_fields`, `page_reference_fields`, `section_fields`, `section_pages_fields`, `updated_count`, `diagnostics`), `update_fields(*, now=datetime, file_name=, file_path=, merge_fields=, ...)` → count, `update_all_fields(...)` → `FieldsUpdateReport` (`ordinary_updated`, `layout`, `evaluations`: `FieldEvaluation` with `field_index`, `instruction`, `cached_result`, `outcome`; `saved_cache_scope`: a string naming which caches were saved; `total_updated`, `diagnostics`), `update_fields_on_open` (get/set) | caches field results from oxoffice's pagination; PAGE and NUMPAGES in headers and footers keep their cached results, as Word does on save, and render with the right number anyway. `update_all_fields` is what `oxoffice docx fields update` runs |
| `layout(*, font_dir=None)` → tuple of `LayoutFragment` (`body_index`, `physical_page`, `displayed_page`, `bounds`: a `BoundingBox`, `x`, `y`, `width`, `height` in points), `layout_page(i)` → `LayoutPage` (`page_number`, `displayed_page_number`, `width`, `height`) | oxoffice's pagination, on Word's line heights |
| `to_pdf(*, font_dir=, fonts=, revision_view="accepted", revision_style="plain")` → bytes, `render_pages(*, dpi=150, format="png", quality=90, transparent=False, pages=None, font_dir=, revision_view=, revision_style=)` → list of bytes, `render_page_to_png(i, dpi, *, font_dir=, revision_view=, revision_style=)`, `render_all_pages(dpi, ...)` (their twins `render_page_to_png_with_diagnostics`, `render_pages_with_diagnostics`, `render_all_pages_with_diagnostics` return `(result, diagnostics)`), `render_page_to_svg(i)` → `SvgRenderResult` (`svg`, `diagnostics`: `SvgDiagnostic` `path`, `message`) or None past the last page, `to_pdfa_deterministic(profile="pdfa-2b")` → bytes, `fillable_forms=True` on `to_pdf`, `to_pdf_with_diagnostics` and `to_pdfa_deterministic` | `pages` zero-based. `revision_view="tracked"` shows tracked changes (deletions struck through, insertions underlined, a change bar); `revision_style="legal"` with it colours them (insertions blue with a double underline, deletions red, moves green; `ValueError` with the accepted view). `font_dir` puts a folder's fonts first, `font_dirs=[...]` several, `fonts=[(name, data)]` explicit faces; without them a font oxoffice does not bundle gets a bundled substitute, as in the CLI; a character none of these fonts draws (most Chinese, Japanese and Korean text) takes a system font that has it, named by `to_pdf_with_diagnostics`, or an empty box; `bundled_fonts_only=True` never takes a system font (the same output on every machine) and `system_fonts=True` looks the families up in the system fonts first (both also on `layout`, `page_count`; together they raise `ValueError`). Each has a `..._with_diagnostics` twin returning `(result, diagnostics)`. In a PDF, a link to a bookmark (a TOC entry, `add_internal_hyperlink`) goes to the bookmark's paragraph, and links are tagged for screen readers. Pictures in PNG (interlaced too), JPEG and EMF (a subset of its records: what it skips is a diagnostic) are drawn; a chart number format oxoffice cannot apply draws its labels as General, with a diagnostic; automatic text turns white on a dark fill, and Wingdings 2 bullets are mapped to Unicode. `fillable_forms=True` (accepted view only) turns content controls and legacy form fields into PDF form fields, also in notes, headers and footers (one field, a widget on each page), floating text boxes and empty controls; `to_pdf_with_diagnostics` names each control left static and each field whose text the typing font (Liberation Sans) cannot type |

## Charts

`doc.add_chart(chart_type, chart_data, width, height, *, after=None)` → the `Paragraph` holding the chart (its
`text` is `""`) adds an editable chart with its embedded workbook, at the end of the body or after a body
`Paragraph`, from python-pptx's data objects, at the top level of `oxoffice.docx`:
`oxoffice.docx.CategoryChartData(number_format="General")` (`categories = [...]`, `add_series(name, values,
number_format=None)` → a `CategorySeriesData` with `name`, `values`, `number_format`) or `oxoffice.docx.XyChartData`
(`add_series(name)` → an `XySeriesData`; `add_data_point(x, y)`, `x_values`, `y_values`; every series with the
same x values). `chart_type` is a `oxoffice.docx.XL_CHART_TYPE`: `COLUMN_CLUSTERED`, `LINE`, `PIE`, `DOUGHNUT`, `AREA`,
`RADAR`, `XY_SCATTER`. Invalid data raises and changes nothing (one number format per chart).
`doc.chart_legend(paragraph)` → `{"visible": bool, "position": "r", "overlay": bool}` and
`doc.set_chart_legend(paragraph, *, visible=None, position=None, overlay=None)` read and set the legend of the
chart in that paragraph (positions `r`, `l`, `t`, `b`, `tr`; a new chart has none: `visible=True` adds it). `doc.charts`
→ tuple of `Chart` reads every chart back: `chart_type` (python-pptx's `XL_CHART_TYPE` value as an int, None for a
kind oxoffice cannot name), `categories`, `series` (`CategorySeriesData`: `name`, `values`).
`doc.chart_data(paragraph)` → the `Chart` in that paragraph, and `doc.replace_chart_data(paragraph, chart_data)`
replaces its data (the same `CategoryChartData` or `XyChartData` as `add_chart`; the chart kind is kept, as
PowerPoint's `chart.replace_data`): the chart's cache and its embedded workbook change together and the series
formatting stays. The paragraph is a direct body paragraph; a chart linked to a workbook outside the file raises
("the chart's data lives in a workbook outside the document"), so does a call under `track_changes`, and a chart
two drawings share is copied first. Read it back with `doc.charts` after a `save`.

## Fonts

| Member | Notes |
|---|---|
| `fonts` → tuple of `FontDefinition` (`name`, `alternate_name`, `family`, `pitch`, `embedded_fonts`: `EmbeddedFont` with `kind` `"regular"` / `"bold"` / `"italic"` / `"bold_italic"`, `data` (the font bytes, deobfuscated; a face stored plain is read as is), `font_key`, `subsetted`, `license`) | the font table (`word/fontTable.xml`), a snapshot |
| `embed_font(name, font, kind="regular", *, license, font_key=None, subsetted=False)` | `font`: a path, bytes or a binary file of one TrueType or OpenType face (a `.ttc` collection raises `DocxError`). `license=oxoffice.docx.FontEmbeddingLicense(authorized=True, identity="OFL-1.1: Example Sans")`: both keywords required; `authorized=False` or an empty identity raises `ValueError` and changes nothing. Creates the record when missing, obfuscates the face as Word does, and turns `embed_true_type_fonts` on. oxoffice's own renders (`to_pdf`, PNG, `oxoffice docx convert`) draw the embedded face; a `font_dir=` / `--font-dir` font of that name wins over it. Embed only a font whose licence allows it (SKILL.md, rule 10) |
| `remove_embedded_font(name, kind="regular")` → `EmbeddedFont` or None, `remove_font(name)` → `FontDefinition` or None, `set_font(oxoffice.docx.FontDefinition(name, alternate_name=None, family=None, pitch=None))` | remove one face (the record stays), a record and its faces, or add or replace a record (its faces kept). `family`: `roman`, `swiss`, `modern`, `script`, `decorative`, `auto`; `pitch`: `default`, `fixed`, `variable` |
| `set_font_at(index, font)`, `embed_font_at(index, font, kind="regular", *, license, ...)`, `remove_font_at(index)` → `FontDefinition`, `remove_embedded_font_at(index, kind="regular")` → `EmbeddedFont` or None | the record at `index` of `fonts`. The name calls refuse a name several records carry (LibreOffice writes `Symbol` twice, "ambiguous font record"): address one of them by its index. `set_font_at` keeps the record's name (another name raises); an index out of range raises `IndexError` |
| `embed_true_type_fonts`, `embed_system_fonts`, `save_subset_fonts` (get and set: True, False or None for unset) | the settings Word follows when it saves the document again: keep embedding the fonts, also embed common system fonts, embed only the characters in use (`w:embedTrueTypeFonts`, `w:embedSystemFonts`, `w:saveSubsetFonts`) |

Font records and faces are immutable detached snapshots. Invalid inputs and read failures leave the document
unchanged. Own rendering treats an absent embedding flag as enabled and explicit false as disabled.

Word can display only one embedded face per font name. Native Word may synthesize bold and discard the saved
bold part. The API retains all four face kinds and oxoffice's renderer selects the supplied faces. Verify the
delivered file in Word when multiple faces of one family matter.

## Paragraph, Run, Font, ParagraphFormat

- `Paragraph`: `text` (the accepted view: tracked insertions in, deletions out. Setting it leaves one run
  without direct formatting, keeps the paragraph style, format and comment ranges, and refuses a
  paragraph holding one end of a field that spans paragraphs, such as a TOC), `runs`, `style` (reads the
  style id. Set an id or a name the document defines, as python-docx does: `KeyError` when no paragraph
  style has it, `ValueError` for a character or table style; `None` removes it), `alignment`
  (`WD_ALIGN_PARAGRAPH`), `numbering` (`(num_id, level)` or None, settable, unchecked), `paragraph_format`,
  `add_run(text)`, `replace_text(old, new, *, expect=None)` → int (counted replacement in this paragraph only,
  body or table cell: across runs, comments kept; a count other than `expect` raises `ReplacementCountError`
  and changes nothing), `xml` / `replace_xml(xml)` ("Raw XML").
- `add_hyperlink(text, url, *, tooltip=None)` → `Run` appends a web link (a `url` starting with `#` names a
  bookmark); `add_internal_hyperlink(text, bookmark, *, tooltip=None)` links to a bookmark name (an unknown
  one raises `DocxError`); `doc.add_heading_hyperlink(paragraph, heading, text, *, tooltip=None)` appends to
  `paragraph` a link to the `heading` paragraph, which gets a `Heading_...` bookmark when it has none. The
  tooltip is written, not read back (`Hyperlink` has no `tooltip`). The links oxoffice writes (these three, story
  links, the HTML and Markdown importers) take the Hyperlink character style, which oxoffice adds as Word defines it
  (blue `0563C1`, underlined) when the document has none; the run reads `run.style_id == "Hyperlink"`.
- `add_equation(source, *, format)` → `EquationInsertResult` (`equation`, `diagnostics`) appends an inline
  equation from LaTeX (`format="latex"`) or MathML (`format="mathml"`); `DocxError` when it does not parse.
  The LaTeX subset keeps fractions, radicals, scripts on their own base, `\pi`, `\infty`, `\to`, upright
  `\lim` and `\,` thin spaces; what it drops is a diagnostic. `equations()` → `Equation` (`is_display`,
  `to_latex()`, `to_mathml()` → an `EquationConversionResult` whose `equations` are `MathConversionResult`s:
  `equations[0].value` is the text, normalized (`E = mc^2` reads back `E=m{c}^{2}`), with
  `MathConversionDiagnostic`s (`path`, `message`) for what did not convert). Body and table-cell paragraphs. `display=True` writes a display equation (`m:oMathPara`, on its own line;
  `is_display` reads True).
- `ParagraphFormat`: `space_before`, `space_after`, `line_spacing` (an int or a float is a multiple, `2` or `2.0`
  double spacing, a bool raises `TypeError`; a length is exact; an imported at-least spacing reads as a length and
  stays at least until assigned), `left_indent`, `right_indent`, `first_line_indent`, `keep_with_next`,
  `keep_together`, `page_break_before`, `widow_control`, `alignment`, `outline_level` (0 to 9), `rtl`,
  `shading` (fill), `set_border(edge, style, *, size, color)`, `border(edge)` → `(style, size, RGBColor)` or
  None, `clear_border(edge)`, `clear_borders()` (edges `top`, `bottom`, `left`, `right`, `between`, `bar`),
  `tab_stops` (`add_tab_stop(position, alignment=WD_TAB_ALIGNMENT.LEFT, leader=WD_TAB_LEADER.SPACES)` keeps
  position order; `tab_stops[i]` is a read-only `TabStop` with `position`, `alignment`, `leader` (setting one raises); a second stop at
  one position raises `ValueError`; `del
  tab_stops[i]`, `clear_all()`, `len`). None means inherited; assigning None clears a direct value.
- `Run`: `text` (settable), `font`, `style_id`, `remove()`, `add_tab()` (a tab at the end of the run),
  `add_break(kind="line")` (`"page"`, `"column"`), `add_field(instruction, cached_result="")` (a simple field
  after the run, such as `"PAGE"`, showing `cached_result` until fields are updated), `add_picture(image,
  filename=None, width=None, height=None, *, options=None)` → `Picture` (the options of
  `Document.add_picture`; in a body, table-cell, header or footer run, a header or footer picture related from
  its own part), `xml` / `replace_xml(xml)`.
- `Font`: `name`, `size` (length), `bold`, `italic`, `underline` (`WD_UNDERLINE` or bool; every Word style, `DASH_LONG_HEAVY` included, is kept, a PDF draws a heavy one at normal weight: docx-underline-weight), `strike`,
  `double_strike`, `all_caps`, `small_caps` (written, not drawn by oxoffice's renderer), `hidden`,
  `superscript` / `subscript` (python-docx's tri-state: setting one False clears only itself),
  `character_spacing` (a length, negative condenses), `highlight` (Word colour name: `"yellow"`, `"green"`,
  ..., `"none"`), `language`, `language_east_asia`, `language_bidi` (BCP 47 tags such as `"fr-FR"`; a malformed one raises `ValueError`),
  `name_east_asia`, `name_complex_script` (fonts that `name` also sets), `rtl`, `color` (a `ColorFormat`:
  `rgb`, `type` an `oxoffice.docx.enum.dml.MSO_COLOR_TYPE` (`RGB`, `THEME`, `AUTO`) or None, `theme_color` read as a string such as `"accent1"`,
  set as a string or `oxoffice.docx.MSO_THEME_COLOR.ACCENT_1`; `font.color = ...` is a shortcut for
  `font.color.rgb = ...`, None removes the colour), `shading` (fill, `RGBColor` or None). None means
  inherited, and assigning None clears the run's own value (bold, size, highlight...), so it takes the style's
  again.

## Tables

`Table`: `rows`, `cell(r, c)`, `add_row()` → `Row` (its `cells` can be written one after the other),
`insert_column(i, *, before=True)` (a column before, or after, column `i`), `delete_column(i)` (the cells `add_row`
and `insert_column` make take the paragraph and paragraph-mark formatting of the cell they copy, not its list
numbering),
`clone_row(index, at=None)` → `Row` (keeps cell and run formatting), `remove_row(index)` (a comment inside the
row goes with it), `style` (an id or a name the document defines, else `KeyError`), `alignment`
(`WD_TABLE_ALIGNMENT`), `width` (settable), `indent` (a length, negative pulls the table left, None removes
it), `autofit` (False writes a fixed layout), `first_row`, `last_row`, `first_column`, `last_column`,
`banded_rows`, `banded_columns` (the style's conditional formats), `xml` / `replace_xml(xml)`.
`Row.cells` (a merged cell appears once: use `cells[-1]` for the last column); `Cell`: `text` (settable),
`replace_text(old, new, *, expect=None)` → int (as `Paragraph.replace_text`, over the cell), `paragraphs`,
`add_paragraph(text)`, `add_table(rows, cols)` (a nested table sized to the cell) and `tables`,
`add_picture(...)`, `merge(other)` → the merged `Cell` (an empty cell adds no blank paragraph, also when its paragraph carries properties such as an alignment; a paragraph with a tracked mark or property change is kept; a paragraph holding section properties raises `DocxError`), `split()` (undoes a horizontal merge), `width`
(settable: writes the cell width, not the table grid), `vertical_alignment` (`WD_CELL_VERTICAL_ALIGNMENT`),
`shading` (fill, settable, reads an `RGBColor`), `grid_span`, `vertical_merge`, `border(edge)` and
`set_border(edge, style, *, size, color)` (this cell), `margins` and `set_margins(*, top, right, bottom,
left)`, `xml` / `replace_xml(xml)`. On the table: `set_cell_grid_span(r, c, n)` (consumes empty cells only, formatted empty cells included, as `merge` does),
`set_cell_vertical_merge(r, c, "restart" | "continue" | None)`, `set_borders(style, *, size, color)`,
`set_border(edge, style, *, size, color)`, `border(edge)` → `(style, size, RGBColor)` or None,
`set_cell_margins(*, top, right, bottom, left)`, `cell_margins` → `(top, right, bottom, left)` or None,
`set_column_width(c, w)` and `grid_widths` (the grid, get and set). Edges: `top`, `bottom`, `left`, `right`,
`insideH`, `insideV`; styles: `none`, `single`, `thick`, `double`, `dotted`, `dashed`, `dotDash`, `wave`;
`size` in eighths of a point. `Row`: `height`, `height_rule` (`WD_ROW_HEIGHT_RULE.EXACTLY` or `AT_LEAST`),
`is_header` (repeated at the top of each page), `cant_split` (settable). A nested table has the same members, its paragraphs and XML included.

## Headers and footers

`doc.section(i).header`, `footer`, `first_page_header`, `first_page_footer`, `even_page_header`,
`even_page_footer` are live `HeaderFooter` handles; re-fetch them from `doc.section(i)` after an edit:

| Member | Notes |
|---|---|
| `paragraphs`, `add_paragraph(text="", style=None)` | a new header holds no paragraph: add one. A new paragraph takes the document's Header or Footer style by itself when it defines one; `style=` overrides it |
| `tables`, `add_table(rows, cols)` → `Table` | a header table is a `Table` (`cell(r, c)`, `rows`, `grid_widths` for its widths) |
| `is_linked_to_previous` (get and set) | setting False gives the section its own copy of the story it inherited, as Word does; writing into a linked one edits the earlier section's story |

Writing into a first-page story turns `different_first_page_header_footer` on for the section, into an even
story turns `doc.settings.odd_and_even_pages_header_footer` on (Word ignores even headers without it). Page
numbers are fields: `footer.add_paragraph("Page ").runs[0].add_field("PAGE", "1")`, then `add_run(" of ")`
and `add_field("NUMPAGES", "1")` on the paragraph re-fetched (`doc.section(0).footer.paragraphs[0]`); Word,
Google Docs and oxoffice fill them on every page. A logo goes into a header or footer run with
`run.add_picture(...)`. The lower-level story calls (`create_section_story`, `insert_content`) stay
available.

## Bibliography

Sources, citations and bibliographies as Word stores them (`CITATION` and `BIBLIOGRAPHY` fields over the
sources part); the CLI's `oxoffice docx bibliography` does the same (`references/cli.md`).

| Member | Notes |
|---|---|
| `bibliography_sources()` → tuple of `BibliographySourceInfo` (`tag`, `guid`, `source_type`, `supported` → `BibliographySource` or None, `diagnostics`) | `supported` is None for a source that cannot be edited whole; its `diagnostics` say why |
| `add_bibliography_source(source)` → GUID, `replace_bibliography_source(source)`, `remove_bibliography_source(tag)` | `add` returns the GUID the source holds, or one derived from its content when it holds none; `replace` matches the tag and keeps the GUID when `guid` is empty |
| `oxoffice.docx.BibliographySource(tag, kind, *, guid="", locale=None, contributors=(), fields=())` | `kind`: `"book"`, `"journal_article"`, `"internet_site"`, ... (17); `fields`: `(name, value)` pairs such as `("title", ...)`, `("year", "1903")`, `("city", ...)`, `("publisher", ...)`, `("journal_name", ...)`, `("pages", ...)`, `("url", ...)` |
| `BibliographyContributor(role, *, people=[BibliographyPerson(last, first="", middle="")])` or `BibliographyContributor(role, *, corporate="NASA")` | `role`: `"author"`, `"editor"`, `"translator"`, ...; a `BibliographyPerson` part takes a string or several |
| `bibliography_style()` → `BibliographyStyleInfo` (`style_key`, `style_path`, `locale`, `supported_style`) or None; `set_bibliography_options(style, *, locale=None, locale_filter=None, tags=())` | styles: `"apa6"`, `"chicago"`, `"gb7714"`, `"gost_name"`, `"gost_title"`, `"harvard_anglia"`, `"ieee"`, `"iso690_author_date"`, `"iso690_numeric"`, `"mla7"`, `"sist02"`, `"turabian"`; locales are Windows LCIDs (1033 en-US); the options also set every bibliography's selectors |
| `insert_citation_after_text(text, sources, *, occurrence=0, locale=None)`, `insert_citation(StoryRunPosition(item=, run_index=), sources, *, locale=None)` | `sources`: tags, or `CitationSource(tag, *, pages=, volume=, prefix=, suffix=, suppress_author=False, suppress_year=False, suppress_title=False)`; the text is found as `add_comment_on_text` finds its anchor |
| `insert_bibliography(destination, style, *, locale=None, locale_filter=None, tags=())` | where `insert_content` would put content (a body index, a `StoryItem` or a `Story`), and sets the style |
| `update_bibliography(*, default_locale=None)` → `BibliographyUpdateReport` (`updated_citations`, `rebuilt_bibliographies`, `diagnostics`) | writes the results of every citation and bibliography, in `default_locale` (a Windows LCID) for a field or source that names no locale (without it, such a field raises); a field it does not cover yet (every source kind in APA 6th and a one-author book in the 11 other styles are covered) raises and changes nothing: leave those fields to Word. Only APA 6th in en-US is checked against Word |

## Raw XML

When a feature has no API, edit the element's XML instead of reaching for lxml: `Paragraph`, `Run`, `Table`
and `Cell` have `xml` (a str: the standalone element with its namespace declarations) and `replace_xml(xml)`
(a str, one element of the same kind), and `doc.section(i).xml` / `replace_xml(xml)` do the same for a
section's `w:sectPr`; `doc.part_xml(name)` reads any other XML part (styles, numbering, settings), read-only. Start from `xml` and change it: every prefix the replacement uses must be declared in it
(`xml` declares them on the root; a bare `<w:p>...` raises `XmlError`). A replacement is refused with an
`DocxError` (`XmlError` for the XML itself), the document unchanged, when the XML is malformed or has a
DOCTYPE, holds another or a second element, leaves a cell without a paragraph, references a relationship id
the part lacks, or adds or removes a section break. An unknown `w:` element, or a foreign one whose namespace
the root's `mc:Ignorable` does not list, is refused too. Body, table-cell, header and footer elements (a
header's relationship ids are those of its own part). A namespace declared on an ancestor inside the
replacement (on the `w:p` rather than on `asvg:svgBlip`) is kept. The element's own handle stays valid; the
handles inside it retire.

## Stories other than the body

`doc.story_items` lists the paragraphs, tables, pictures, content controls and fields of every story, with
`item.story.kind` in `body`, `table_cell`, `text_box`, `header`, `footer`, `footnote`, `endnote`, ... and
`item.story.part_name`. A header or footer has one story per variant part, and a text box as Word writes
it (`mc:AlternateContent`, DrawingML with a VML copy) is listed once. `doc.paragraphs` holds the body only,
and `oxoffice docx text` and `text --json` (`stories`) print the others after it. `doc.story_paragraphs` (a
property) gives a `StoryParagraph` for every paragraph of every story, comments included: `kind` (`body`, `header`,
`footer`, `footnote`, `endnote`, `comment`; a table cell or a text box takes the kind around it), `part_name` (OPC,
`/word/header1.xml`), `story`, `index_path` (as in `story_items`), `style` (the document's own style id) and the
`text` a reader sees in the accepted view, smart tags and custom XML included. `doc.count_text(text)` → `{kind: n}`
counts the same text, without overlaps or crossing a paragraph end (CLI `oxoffice docx count`, whose `outside
comments` total is what a replacement can reach). A `field` item's `text` is the result the field shows, read across all its
runs for a complex field. A paragraph inside a content-control block is not listed (its control is), but the
item a `Comment.anchor` or `StoryRunPosition(paragraph=...).item` gives for it has its own `text` and `xml`
(standalone: it declares its namespaces). `item.paragraph` is a `Paragraph` handle on a paragraph item of any
story, text boxes included (`runs`, `paragraph_format`, `replace_text`...), None for another kind of item. In a
text box Word writes twice, a text replacement through it edits both copies, but a format edit reaches only the
listed (DrawingML) copy: an application that shows the VML fallback keeps the old format.

## Read-only records

`Section` (`ordinal`, `is_final`, `orientation`, `page_width`, `page_height`, `margin_top`, `margin_right`,
`margin_bottom`, `margin_left`, `gutter`, `header_distance`, `footer_distance`, `column_count`,
`column_spacing`, `different_first_page`, `break_type`, `page_number_start`; `doc.section(i)` for the live
handle); `Style` (`style_id`, `name`, `style_type`, `based_on`, `linked_style`, `next_style`, and the flags
`is_default`, `priority`, `hidden`, `semi_hidden`, `unhide_when_used`, `quick_format`, `locked`,
`auto_redefine`); `HeaderFooterVariant` (`section_index`, `kind` header/footer, `variant`
default/first/even, `story`, `inherited`, `source_section`); `Hyperlink` (`url`, `anchor`, `text`,
`index_path`, `relationship_id`, `story`); `Comment` (`id`, `author`, `initials`, `date`, `text`,
`parent_id`, `resolved` (None when the file records no state for it; `oxoffice docx comment list` shows it open), `anchor_text`: the accepted-view text the comment covers, through Google `goog_rdk`
wrappers, paragraphs joined with `"\n"`, `""` for a reference without a range, None for a reply or a
comment with no markers; `anchor`: its `StoryRunRange` or None; `anchor_issue`: None, or why the anchor could not be read or placed, `anchor_text` and `anchor` then None: one such comment no longer stops the listing); `Revision` (`id`, `kind`, `author`,
`timestamp`, `story`, `text`: the inserted, deleted or reformatted text, None where none applies); `StoryItem` (`kind` paragraph, table, drawing, content_control, field,
preserved_node; `index_path`, `direct_body_index`, `text`, `xml`, `story`, `revision`, `paragraph`); `Story` (`kind`,
`part_name`, `owner_index`); `ContentLocation` (`story`, `item_kind`, `index_path`).
