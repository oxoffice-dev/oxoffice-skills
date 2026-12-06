# docx: what to use for what

The whole table of operations of the docx skill: for each task the CLI, the Python and what to know. `oxoffice` below
is `ox`; Python runs with `oxpy`. Signatures: `cli.md`, `python-api.md`; tested examples: `examples.md`; the keys of
the JSON outputs: `cli.md`, "Output shapes". Not everything is listed: before concluding that oxoffice cannot do it,
`grep -n -i WORD` its stubs (`_native.pyi`, beside `oxpy -c "import oxoffice.docx as m; print(m.__file__)"`) and
`ox docx CMD --help`.

`oxoffice` below is `ox`; Python runs with `oxpy`.

| Task | CLI | Python (`oxoffice.docx`) | Notes |
|---|---|---|---|
| Text of the body and tables | `oxoffice docx text --json F` | `[p.text for p in doc.paragraphs]`, `t.cell(r, c).text` | accepted view; JSON: `paragraphs[]` (`text`, `style`, `body_index`, `path` (empty in the body; a table cell is a `row`, a `cell`, then a `paragraph` step), `numbering`, `runs[]` with `text`, `index`, `formatting`) and `stories[]` (`kind`, `part_name`, `items[]` with `text`, `style`) |
| One section, a range or the lines around a word; the headings | `oxoffice docx text F --section "Findings"`, `--range 40-60`, `--grep TEXT -i --context 2`, `--numbered`; `text --outline F` | `doc.select_text(section=, body_range=, grep=, context=)`, `doc.section_range(heading)`, `doc.outline(pages=False)` | body indexes; read the part you need, not the 190,000 characters of the file; `outline` pages lay the document out |
| Headers, footers, footnotes, text boxes, comments | `oxoffice docx text F` (`--json`: `stories`, with `style`) | `doc.story_paragraphs` (kind, part, style, text), `doc.story_items` (`item.paragraph` edits one) | after the body; a Word text box once |
| Where a string occurs | `oxoffice docx count F TEXT [--json]` | `doc.count_text(text)` | by kind, comments too |
| Counts, styles used, metadata | `oxoffice docx inspect --json F` (`word_count`, `page_count`, `paragraphs`, `tables`, `styles_used`, `metadata`, `pictures[]`), `meta get/set F` | `doc.word_count()`, `page_count()`, `styles`, `core_properties`, `custom_properties` | |
| Page of a text, a paragraph or every block | `oxoffice docx layout --find TEXT F`, `--body-index N [--path I,J]`, `layout --json F` | `doc.page_of(paragraph_or_table)` → `LayoutFragment`s (`physical_page`, `displayed_page`), `doc.layout()` | a TOC entry has its own page; a table-cell paragraph is refused (pass its table); one page to look at: `render --around`; oxoffice's pagination: confirm in Word |
| (layout) | oxoffice's pagination: confirm in Word |
| Look a call up | `oxoffice docx api WORD...` (`api comment`, `api bookmark range`, `api Paragraph`) | `oxoffice.docx.api("comment")` | first, before grepping the references or the stubs: signature, one line, an example |
| Counted replacement | `oxoffice docx replace F -p OLD -v NEW --expect N -o OUT [--json]` | `doc.replace_all([(old, new, n)])` | crosses runs; refuses text left out of reach (`--allow-unreached`, `allow_unreached=True`); a wrong count: exit 1 and no output, `ReplacementCountError` and nothing changed; returns the count of each pair, a tuple (`(2, 1)`); `--json`: `pairs[]` (`index`, `placeholder`, `value`, `expected`, `count`), `total_count`, `output`; `count` first tells how many to expect |
| Fill a template or a form | `oxoffice docx replace F --map pairs.json -o OUT`, `fill F --values v.json -o OUT` | `doc.render_template(data)`, `bind_content_controls({tag: v})`, `insert_content_control(loc, ...)` | `--map`: pairs in order, each with its `expect`; unknown tags raise; `fill --date-names-fallback LANG` for a date control the names of which are refused |
| Word forms, mail merge | | `doc.validate_form(rules)`, `fill_form(rules, assignments)`, `reset_form(rules)`, `protect_form(rules, protection)`, `run.add_legacy_form_field(d)`; `doc.set_mail_merge_package(options)` | content controls and legacy fields; all in one call, all or nothing |
| Replacement in one paragraph, cell or story item | | `p.replace_text(old, new, expect=1)`, `cell.replace_text(...)`, `doc.replace_text_at(item, ...)` | a wrong count raises, nothing changed |
| Regex replacement | `oxoffice docx replace F --regex -p PATTERN -v '$1' --expect N -o OUT` | `doc.replace_all_regex_expected([(pattern, repl, n)])` | `$1` groups; a wrong count raises |
| Paragraph after an anchor, same format | | `doc.clone_content(p, bi + 1)`, then set run texts | not comment anchors |
| New paragraphs, headings, lists | | `doc.add_heading(text, 1)`, `add_paragraph(text, style="Quote")`, `add_bullet_list_item(text)`, `add_numbered_list_item(text)`, `insert_paragraph(bi, text)` | a list restart: `doc.restart_numbering(p, start=1)` |
| Delete, move a block | | `remove_content(bi)`, `remove_content_range(start, end)`, `pop_content(bi)` + `insert_content(bi, frag)`, `move_content(source, destination)` | cutting a comment in part raises: move the thread first |
| Rewrite a paragraph's text | | `doc.paragraphs[i].text = text`, `set_story_text(item, text)` | the setter leaves one plain run; `set_story_text` keeps the first run's format |
| Format part of a run | | `span = p.find_text(text)` (None if absent: run text only), `first, last = doc.isolate_span(span)`, then `runs[k].font.bold = True` | re-fetch the paragraph |
| Paragraph format, style, numbering | | `.paragraph_format.*`, `run.font.*`, `.style = "Heading 1"`, `.numbering = (num_id, level)` | style id or name (`KeyError`: `add_style` first) |
| New or changed styles, lists | | `doc.add_style(name, based_on=, ...)`, `set_style(style, bold=, ...)`, `set_default_paragraph_format(space_after=)`, `add_numbering_definition([ListLevel(...)])`, `add_numbering_instance(d)`, `link_style_to_numbering(style, num_id, level)` | what a setter is not given keeps its value |
| Tables | | `t = doc.add_table(r, c, style="Table Grid")`, `.cell(r, c).text`, `.add_row().cells`, `.insert_column(i, before=False)`, `.delete_column(i)`, `.remove_row(i)`, `cell.add_table(r, c)` | |
| Table merges and format | | `.set_cell_grid_span(r, c, n)`, `.set_cell_vertical_merge(r, c, "restart")`, `.set_borders(...)`, `cell.shading = "RRGGBB"` | re-fetch the table after a merge |
| Page setup, sections | | `doc.update_section(i, margin_top=Inches(0.5), orientation="landscape")`, `doc.section(i).left_margin = Inches(1)`, `insert_section(i)` | `doc.sections` are read-only snapshots |
| Pictures | `oxoffice docx images extract F DIR` | `doc.add_picture(image, name, w, h, options=PictureOptions(...))`, `run.add_picture(...)`, `pictures()`, `replace_image(rid, bytes)` | both sizes or neither; `replace_image` keeps the old size |
| Hyperlinks | | `doc.hyperlinks`, `p.add_hyperlink(text, url)`, `p.add_internal_hyperlink(text, bookmark)`, `doc.add_heading_hyperlink(p, heading, text)`, `remove_hyperlink(hyperlink)` | re-fetch after a removal |
| Headers, footers, page numbers, notes | | `doc.section(i).header.add_paragraph(t)`, `run.add_field("PAGE")`, `doc.add_footnote(p, text)` | a new header holds no paragraph; a note goes by id: `remove_footnote(id)` |
| Comments, replies, resolution | `oxoffice docx comment add F --anchor TEXT --text T --author A -o OUT`, `comment list/reply/resolve/remove` | `doc.add_comment_on_text(anchor, author=, text=, occurrence=0)`, `reply_to`, `resolve_comment`, `remove_comment` | dated now unless `--date`/`date=` or `--undated` |
| What each comment points at, moving a thread | `oxoffice docx comment list --json F` (`anchor_text`, `anchor`), `comment move F ID --text TEXT -o OUT` | `c.anchor_text`, `c.anchor` for `c in doc.comments`; `doc.move_comment_to_text(id, text)`, `move_comment(id, range)` | move a thread off a paragraph before deleting it |
| Tracked changes | `oxoffice docx revision list/accept/reject --id/--author/--start-date/--end-date`; `replace --track-author A` | `doc.revisions`, `accept_all()`, `reject_all()`, by id, author or dates; `with doc.track_changes(A):` writes edits as revisions | every story: `r.story.kind` |
| What formatting changed between two versions | `oxoffice docx diff A B --form [--json]` | `oxoffice.docx.diff(a, b, form=True)` | where the text did not change: run formatting, style, numbering, alignment, indentation, spacing (`[12] chars 4-10  bold false -> true`); `--exit-code` counts them |
| Redline of two versions | `oxoffice docx compare A B --author N --timestamp T --granularity word [--ignore-comments] [--ignore-formatting] [--ignore-whitespace] [--ignore-fields] [--ignore-story KIND] -o OUT` | `a.compare(b, author, timestamp, granularity="word", ignore_comments=True)` | default: whole runs; a picture or chart shows as revisions; compare before `toc rebuild` |
| Table of contents | `oxoffice docx toc rebuild F -o OUT` | `doc.rebuild_toc()`; a new one: `insert_toc(bi, max_level=3)`, then `rebuild_toc()` | `insert_toc` may come before the headings |
| Which fields, and where | `oxoffice docx fields list F [--json]` | `doc.fields` → `Field` (`index`, `instruction`, `result`, `kind`, `story_kind`, `anchor`, `spans_paragraphs`, `dirty`, `locked`) | `f.anchor.start.item` is the paragraph; `doc.move_comment(id, f.anchor)` |
| Fields | `oxoffice docx fields update F -o OUT [--now 2026-10-10T09:00:00]` | `doc.update_fields()`, `update_page_fields()` | header and footer page numbers keep their cached text |
| PDF | `oxoffice docx convert F --to pdf [--revision-view tracked [--revision-style legal]] -o NEW.pdf` | `doc.to_pdf(revision_view="tracked", revision_style="legal")` | accepted view by default; `tracked` shows the revisions, `legal` in colour |
| PNG of the pages around a text, the pages an edit changed, a first look | `oxoffice docx render F -o DIR --around TEXT`, `--body-index N`, `--changed-from OLD.docx`, `--contact-sheet` | `doc.pages_holding(text)`, `doc.changed_pages(old)`, `doc.contact_sheet(pages)`; each pages list goes to `render_pages(pages=...)` | `--max-pages` (6); `--strict`: exit 3 when a picture was left out (also listed in `--json` `diagnostics`) |
| PNG pages | `oxoffice docx render F -o NEW_DIR --pages 1-3 --dpi 100 [--font-dir DIR] [--bundled-fonts-only \| --system-fonts] [--format jpeg --quality 90] [--json]` | `doc.render_pages(dpi=, pages=[0, 1], font_dir=)` | CLI pages one-based, Python zero-based; `font_dir`: fonts not installed; `--bundled-fonts-only` (`bundled_fonts_only=True`) gives the same pages on every machine, also on `convert` and `layout`; `--json` lists the files |
| Markdown, HTML, ODT, RTF, EPUB | `oxoffice docx convert F --to md -o NEW.md` / `--to html` | `doc.text()`, `to_markdown()`, `to_html()`, `to_odt()`, `to_rtf()`, `to_epub()` | no comments; ODT, RTF, EPUB: `bytes` and the `diagnostics` of what they dropped |
| New document from Markdown or HTML | `oxoffice docx convert notes.md -o NEW.docx [--template brand.dotx]` (or `page.html`) | `Document.from_markdown(text, template=, images=)`, `Document.from_html(html)`, `doc.insert_html(html, after=p)` | each returns what it dropped: read it |
| Charts | | `doc.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, data, w, h, after=p)`, `set_chart_legend(p, visible=True, position="b")`, `doc.chart_data(p)`, `doc.replace_chart_data(p, data)` | data as in python-pptx (`CategoryChartData`); a replace keeps the series formatting, refuses a linked chart |
| Password-protected file | `OXOFFICE_PASSWORD=... oxoffice docx text F`; `--encrypt -o OUT` writes one (`OXOFFICE_NEW_PASSWORD` if new) | `Document.open_encrypted(path, pw)`, `doc.save_encrypted(out, pw)` | the user gives it; never an argument |
| Embedded fonts | `oxoffice docx font list/embed/remove/settings` | `doc.fonts`, `embed_font(name, file, "regular", license=...)`, `remove_embedded_font(name, kind)` | rule 10 |
| Validity | `oxoffice docx validate F [--json]` | `doc.validate()` | rule 7; JSON: `valid`, `errors[]`, `warnings[]`; Python: `.is_valid`, `.findings` |
| Sign, check signatures | `oxoffice docx sign F --key K.pem --cert C.pem -o OUT`, `verify-signatures --json F` | `doc.sign(key, cert)`, `verify_signatures()` | sign last: an edit breaks it; no chain trust |
| New document | | `oxoffice.docx.Document()`, or a template .docx or .dotx emptied | Word's usual styles |
| Combine documents, equations, a missing feature | | `doc.insert_document(other, at=bi)`, `import_fragment(location, fragment)`; `p.add_equation(latex, format="latex", display=False)`; `p.xml` / `p.replace_xml(xml)`, `doc.part_xml(name)` (read-only) | raw XML instead of lxml; an unknown element raises |

Signatures: `references/cli.md`, `references/python-api.md` (`grep -n NAME` them); tested examples per row:
`references/examples.md`. Not everything is listed: before concluding that oxoffice cannot do it, `grep -n -i WORD`
its stubs (`_native.pyi`, beside `oxpy -c "import oxoffice.docx as m; print(m.__file__)"`) and `ox docx CMD --help`.

## When oxoffice cannot do a step

`ox limitations docx` (`oxoffice.limitations("docx")`) lists what this build cannot do yet, each with its workaround
and issue. When a step is blocked:

1. Search the stubs, `--help` and the limitations, then say so in one line to the user.
2. Try the element's raw XML before lxml (`p.xml` / `replace_xml`; `python-api.md`, "Raw XML").
3. Use the workaround, or do **that step only** with the built-in `docx` skill (python-docx, lxml or LibreOffice) on
   the file oxoffice saved; keep oxoffice for everything else, verification included.
4. Report the gap (next section) unless the limitations list it.

## Reporting a bug or a missing feature

When oxoffice fails, refuses, loses data, renders wrong, or lacks an API you needed, and the limitations do not list
it: reduce it to a **neutral reproduction**, a short script that builds its own input (python-docx is fine) and
prints the wrong result next to the expected one, never the user's document, text, names or paths. Ask the user, then
write it as `oxoffice-findings/YYYY-MM-DD-<slug>.md` in the working folder (what, expected, observed, the script,
`ox --version`: a version after 0.17.0 may be the cause), or give it in the reply. Do not open issues.
