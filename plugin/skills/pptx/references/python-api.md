# oxoffice.pptx Python API

`import oxoffice.pptx` with the oxoffice Python (`$O/python`). The API follows python-pptx in its main names (`prs.slides.index(slide)`
too, the position `slides.move` takes; `ValueError` for a slide of another deck). A few python-pptx internals raise an
error naming the oxoffice way (end of the page); any other missing name, `part`, `shapes._spTree`, `cell._tc`,
`paragraph._p`, `notes_master`, `build_freeform`, `add_ole_object`, `slides.get` among them, raises a plain
`AttributeError`: search the stubs for the oxoffice way. The modules: `oxoffice.pptx.Presentation`, `oxoffice.pptx.util` (`Inches`, `Pt`, `Length` only:
there is no `Emu`, `Cm` or `Mm`; lengths are plain EMU integers, 914400 per inch, 12700 per point, and `Inches(1)` or
`Pt(12)` is a `Length`, an int with `.emu`, `.inches` and `.pt`), `oxoffice.pptx.dml.color.RGBColor` (also
`RGBColor.from_string("7B1E3A")`; every colour setter also takes a hex string, with or without `#`, or an `(r, g, b)`
triple), `oxoffice.pptx.enum.shapes` (`MSO_SHAPE`, `MSO_SHAPE_TYPE`, `MSO_CONNECTOR`, `PP_PLACEHOLDER`; an enum's `from_xml` and `xml_value`, and `PP_PLACEHOLDER_TYPE`, `MSO_CONNECTOR_TYPE`, exist for python-pptx compatibility: use the member), `oxoffice.pptx.enum.text`
(`PP_ALIGN`, `MSO_ANCHOR`, `MSO_AUTO_SIZE`, `MSO_UNDERLINE`), `oxoffice.pptx.enum.dml` (`MSO_FILL`, `MSO_LINE_DASH_STYLE`,
`MSO_ARROWHEAD_STYLE`, `MSO_ARROWHEAD_WIDTH`, `MSO_ARROWHEAD_LENGTH`, `MSO_THEME_COLOR`, `MSO_COLOR_TYPE`,
`MSO_PATTERN_TYPE`), `oxoffice.pptx.enum.lang` (`MSO_LANGUAGE_ID`), and at
the top level the chart names (`oxoffice.pptx.XL_CHART_TYPE`, `oxoffice.pptx.CategoryChartData`, `oxoffice.pptx.XyChartData`). Errors:
`oxoffice.pptx.PptxError`, `XmlError`, `PackageError`, `StaleElementError`, `ReplacementCountError`. `XmlError` is
also a `ValueError` (`shape.name` refuses a character XML cannot carry; text setters store it as `_x0001_`). The modules have no
docstrings: exact signatures are in `oxoffice/pptx/_native.pyi` in the installed package
(`$O/python -c "import oxoffice.pptx, os; print(os.path.dirname(oxoffice.pptx.__file__))"` prints its folder).

## Handles

A handle (`Slide`, `Shape`, `TextFrame`, `Paragraph`, `Run`, a table's rows and cells, a layout) follows its own
element: moving, grouping or removing other shapes or slides, adding slides, importing slides, theme and font
changes leave it valid. It is retired, and raises `StaleElementError` naming the call and how to re-fetch it, when
its element is removed or rewritten:

| Edit | Retires |
|---|---|
| `shapes.remove(shape)`, `slides.remove(slide)`, `slide_layouts.remove(layout)` | that shape, slide or layout and what it holds |
| `text_frame.text = ...`, `shape.text = ...`, `text_frame.clear()`, a replacement that changes the frame (`try_replace_text` of the deck, slide or frame) | the paragraphs and runs of that frame (`paragraph.text = ...` the runs of that paragraph) |
| `element.replace_xml(xml)` | what lies below that element (a slide's: its shapes) |
| `rows.add_row`, `rows.remove`, `columns.add_column`, `columns.remove` | that table's rows and cells (the table's own shape handle stays) |

Everything else (setters, `run.text`, appends: `add_slide`, `add_textbox`, `add_chart`, `add_paragraph`,
`add_run`, `add_field`...) retires nothing: earlier paragraphs and runs stay live across appends, and only a
`paragraphs` or `runs` collection taken before an append raises (read `text_frame.paragraphs` or `p.runs` again).
`prs.slides` never goes stale. The handle a call returns (`group`, `ungroup`, `insert_picture`, `add_*`,
`duplicate`) is fresh.

## Presentation

| Member | Notes |
|---|---|
| `Presentation(path_or_stream=None)`, `Presentation.open(path_or_stream)` (a path or a seekable binary stream; the module has no `open`), `Presentation.from_bytes(b)`, `save(path)` (a path), `to_bytes()`, `prs.changed_slides(old)` and `prs.contact_sheet(slides=None, *, dpi=150, columns=0, max_size=1600)` (zero-based; PNG bytes), `oxoffice.pptx.api("word")` (the search of `oxoffice pptx api`) | `save` refuses the file the deck was opened from (`save(path, overwrite_source=True)` replaces it, and raises `PackageError` when that file changed since it was opened: open it again), writes atomically and keeps the file's mode; a new presentation is 16:9 with the eleven default layouts, and `save` writes the package class its extension names: a .potx saved as .pptx becomes a presentation; `save` to another format's extension (`"x.pdf"`) raises `ValueError`: write the bytes of `to_pdf()`. The slides, notes and other parts that no edit touched keep their source bytes in the saved file, whatever the calls made on other slides; after an edit that can change the first slide the saved file carries no package thumbnail (PowerPoint draws it again on its next save) |
| `slides`, `slide_layouts`, `slide_width`, `slide_height` (from 1 to 56 inches, `ValueError` otherwise), `slide_number_start` (the number of the first slide, None for 1), `comment_authors` (each a `CommentAuthor`: `id`, `name`, `initials`, `user_id`, `provider_id`) | |
| `slides.add_slide(layout)`, `slides.add_slide_at(layout, position)`, `slides.duplicate(slide)` → the copy, `slides.move(from_, to)`, `slides.remove(slide)`, `slides.index(slide)`, `slide_layouts.index(layout)` | `index` gives the zero-based position, as python-pptx does; `ValueError` for a slide of another deck |
| `slides.import_slide(slide, layout=None, index=None, *, keep_source_formatting=False)` → the copy; `import_slide_with_diagnostics(...)` → (copy, diagnostics) | copies a slide of another presentation (at the end, or at `index`) with its charts, embedded objects, comments (authors merged) and notes; without `layout` it takes the destination layout of the same name and raises `PptxError` ("no layout named ...") when there is none: pass `layout=prs.slide_layouts[k]`, or `keep_source_formatting=True` to bring the source layout, master and theme (each such import adds the source master, even an equal one; with `layout=` too it raises). Both presentations are read as they are in memory: a layout renamed or a theme colour changed before the import, in either, counts without saving first. A slide jump to a slide that is not copied is dropped and reported in the diagnostics: read them. The embedded fonts that come with `keep_source_formatting` are left out, and named in the diagnostics, when this deck turns font embedding off (`embed_true_type_fonts`) |
| `slides.import_slides(source, indexes=None, *, layout=None, index=None, keep_source_formatting=False, keep_sections=False)` → (copies, diagnostics) | several slides of `source` (zero-based `indexes`, all by default) in one call: a jump between two copied slides is kept. `keep_sections=True` brings their sections (the slides already here go into a "Default Section"). Merging two decks: `copies, diagnostics = prs.slides.import_slides(other)` |
| `try_replace_text(old, new, *, expect=None)` → int, `replace_all([(old, new, expect), (old, new)])` → tuple of counts | slides and notes, across runs, keeping the first run's formatting; a count other than `expect` raises `ReplacementCountError` and changes nothing (`replace_all`: all pairs or none). Without `expect`, a placeholder that is not found returns 0. `replace_text` is the same call as `try_replace_text` |
| `convert_comments("classic")` → tuple of `ConvertedComment` (`slide`, `id`, `losses`, `loss_messages`...), `compatibility_report("google-slides")` → tuple of `CompatibilityItem` (`kind`, `slide`, `shape_name`, `count`, `message`, `hint`...) | for a deck that goes to Google Slides (`interop.md`); `slide.classic_comments` reads the converted ones: `ClassicComment` with `author_id`, `idx`, `author`, `initials`, `date`, `text`, `parent` (`(author_id, idx)` of the comment it answers, or None), `position` |
| `add_comment_author(*, id, name, user_id, provider_id, initials=None)` | id is a GUID in braces |
| `core_properties` (`CoreProperties`): `title`, `author`, `subject`, `keywords`, `comments`, `category`, `last_modified_by`, `content_status`, `identifier`, `language`, `version` (str), `revision` (int), `created`, `modified`, `last_printed` (`datetime.datetime` in UTC, or None) | read and write; `None` clears a field. A date takes a `datetime` (a str raises `TypeError`; a naive one is taken as UTC, seconds kept, fractions dropped); a stored date that is not W3CDTF reads None; `author` reads `""` when absent. A new presentation is stamped 2000-01-01 00:00 UTC, revision 1: set `created` and `modified` when they matter |
| `app_properties` (`AppProperties`: `company`, `manager`, `template`, `application`, `slides`, `notes`, `hidden_slides`, `words`, `characters`, `characters_with_spaces`...; also `application_version`, `presentation_format`, `total_time`, `multimedia_clips`, `scale_crop`, `links_up_to_date`, `shared_document`, `hyperlinks_changed`), `custom_properties` (`CustomProperties`: `get(name)` → `CustomProperty` with `name`, `pid`, `fmtid` (id and format GUID), `kind`, `value`; `set(name, value)` with a str, int, float, bool or `CustomFileTime("2026-10-10T12:00:00Z")`; `delete(name)`; iteration, `len`) | docProps/app.xml and docProps/custom.xml |
| `set_header_footer(slide_number=True, footer=None, date=None, hide_on_title=True, date_format="datetime1", *, date_cache=None)` | every slide, as PowerPoint's Header and Footer dialog with Apply to All: slide-owned `sldNum`, `ftr`, `dt` placeholders copied from the layout (or master), and the layouts' and masters' `p:hf` flags so later slides follow. `date`: None (off), `"auto"` (a `datetime1` to `datetime13` field that PowerPoint fills; empty until then unless `date_cache="16 October 2026"` gives its text) or fixed text; `hide_on_title` leaves title slides without them. Per slide: `slide.header_footer` |
| `slide_masters` (a sequence), `slide_master` (the first) | see Masters, layouts and themes |
| `apply_theme(source, *, source_master=None, import_masters=False, layout_map=None)` | colours and fonts of another deck or template (a path, or bytes: `other.to_bytes()`); `import_masters=True` also brings its masters and the layouts that match by type or name, keeping each slide's content and layout name |
| `sections` → tuple of `Section` (`id`, `name`, `slide_indices`, `slide_ids`), `set_sections([(name, [0, 1]), (name, [2])])` | `set_sections` takes every slide once, in slide order, else `ValueError` |
| `text_layout(*, width_factor=1.0, slides=None, font_dir=None)` → tuple of `TextFrameLayout` (`slide_index`, `shape_id`, `name`, `overflow`, `autofit`, `font_scale`, `frame`, `usable`, `height`, `lines`: `TextLineLayout` with `text`, `font_size`, `baseline`, `bounds` (`BoundingBox`: `x`, `y`, `width`, `height`), `paragraph_index`; `diagnostics`) | oxoffice's own line breaks, the slides' text frames (table cells: `fit_report`); `slides=[0, 2]` (zero-based) measures those slides only; `width_factor=0.95` asks whether text fits a narrower frame; percentage line spacing is laid out as LibreOffice does (100 % is 1.2 em) |
| `fit_report(*, font_dir=None)` → `FitReport` (`frames`: `FitFrameReport` with `context` (the part), `overflow`, `needed_scale` and `needed_reduction` (hundred-thousandths), `update` (an `AutofitUpdate`), `quantized_trial` and `persisted_trial` (`FitTrial`: `fits`, `font_scale`, `usable`, `physical_height`, `line_advance_height`, `width_fits`), `measured_font_scale`, `current_line_spacing_reduction` (floats or None); `diagnostics`) | what `oxoffice pptx fit` reports, every text owner of the slides, layouts, masters and notes, table cells included |
| `refresh_autofit(*, font_dir=None)` → `AutofitRefreshResult` (`updates`, `changed`, `diagnostics`) | writes the stored autofit of every frame whose `auto_size` asks for one: Text fit and autofit below |
| `Presentation.open_encrypted(path, password)`, `Presentation.from_encrypted_bytes(data, password)`, `prs.save_encrypted(path, password, *, overwrite_source=False)`, `prs.to_encrypted_bytes(password)` | password-protected files, as `Workbook` has them: `Presentation(path)` raises for a protected file and a wrong password raises; `save` writes a plain file, `save_encrypted` a protected one, and refuses the file the deck was opened from as `save` does (`overwrite_source=True` replaces it, only when the user asks). Take the password from the user or an environment variable, never from a literal in a script that is kept |
| `validate()` → tuple of `ValidationIssue` (`kind`, `message`) | empty when the deck is valid; `kind` `shared_slide_part` names a comments or notes part two slides relate to, which PowerPoint repairs by dropping it from one (the deck still saves). It checks the deck as oxoffice parsed it, not the stored package that `oxoffice pptx validate` also reads (a `p:cNvPr` without `name`, a misordered `presentation.xml`): run the CLI on a file from elsewhere |
| `sign(private_key, certificate)` → report, `verify_signatures()` → tuple of reports | a package signature over every part and relationship, written by the next `save`: the bytes of a PKCS#8 RSA key and an X.509 certificate (DER or one unencrypted PEM block each). A report is a dict: `signature_part`, `signer` (`subject`, `issuer`, `serial_number`), `cryptographically_valid`, `coverage_complete`, `covered_parts`, `covered_relationships`, `issues` (`kind` such as `changed_reference`, `details`); `verify_signatures()` checks the deck as it is now (an empty tuple when unsigned), so any edit after signing shows. A signed package or one with external relationships raises. Certificate trust is not checked (`references/cli.md`, Signatures) |
| `to_pdf(font_dir=None)`, `to_notes_pdf()`, `render_slide_to_png(i, dpi=150)`, `render_all_slides(dpi)`, `render_all_notes(dpi)`; `to_pdf_with_diagnostics()`, `render_slide_to_png_with_diagnostics(i)`, `render_all_slides_with_diagnostics`, `render_all_notes_with_diagnostics`, `to_notes_pdf_with_diagnostics`... → (output, diagnostics) | zero-based slide index; the faces the deck embeds are drawn (not a compressed one, and the precedence of `font_dir=`: `embed_font`); `font_dir=` (also on the renders, `text_layout`, `fit_report` and `refresh_autofit`) adds fonts that are not installed. What no font of the deck, `font_dir` or the bundled fonts draws (most CJK text) takes a system font that has it, named in the diagnostics, or an empty box; `bundled_fonts_only=True` (every render, PDF, handout and notes call) never takes one, for the same output on every machine. A slide with `show_master_shapes = False` is drawn without the master's shapes, a layout's own shapes stay; a shape or group marked hidden (`p:cNvPr hidden="1"`, PowerPoint's Selection Pane) is left out, on slides, layouts and masters. Pictures in PNG (interlaced too), JPEG and EMF (a subset of its records) are drawn; a chart number format oxoffice cannot apply draws its labels as General, with a diagnostic. The PDF gives each word its own `/ActualText`, so text extracts word by word |
| `render_slides(dpi=150, format="png", quality=None, transparent=False, slides=None)` | a list of PNG or JPEG images (`slides` zero-based), one multi-page TIFF as bytes for `format="tiff"`; `quality` with PNG or `transparent` with JPEG or TIFF raises `ValueError` |
| `to_pdfa("pdfa-2b")` (or `"pdfa-3b"`), `to_handout_pdf(slides_per_page=6)` (1, 2, 3, 4, 6 or 9), `render_all_handouts(slides_per_page, dpi)` | handouts with or without the deck's handout master; all accept keyword-only `fonts`, `font_dir`, `font_dirs` and `bundled_fonts_only` |
| `to_markdown(*, include_notes=False, skip_hidden=False, inline_images=True)`, `to_html(...)` → str; `export_markdown(...)`, `export_html(...)` → `PresentationTextExport` (`text`, `assets`: (file name, bytes) pairs, `diagnostics`); `save_markdown(path, ...)`, `save_html(path, ...)` → diagnostics | what `oxoffice pptx convert --to md` / `--to html` write: one section per slide headed by its title, in outline order, lists nested by level, tables, links, pictures with their alt text (data URIs when `inline_images`, else separate files that `save_*` writes next to `path` and refuses to overwrite); `include_notes=True` adds the speaker notes. The Markdown keeps whitespace exact with plain spaces, `&#32;` only for a space at either end of a run or next to another space; it escapes only what could start Markdown syntax (`- + =` at the start of a line, `1.` after digits alone), emphasis as `<strong>` / `<em>`. A chart comes out as a table of its cached data; to read a deck's text, `oxoffice pptx text` or `outline` is plainer |
| `embedded_fonts` → tuple of `EmbeddedTypeface` (`typeface`, `panose`, `pitch_family`, `charset`, `faces`: `EmbeddedFontFace` with `kind`, `relationship_id`, `part_name`, `format` `"eot"`, `"compressed_eot"`, `"sfnt"` or `"unknown"`, `stored_len`, `data`: the font bytes, None when oxoffice cannot decode the face) | the fonts the deck embeds (`p:embeddedFontLst`) |
| `embed_font(name, font, kind="regular", *, license)`, `remove_embedded_font(name, kind="regular")` → `EmbeddedFontFace` or None, `remove_font(name)` → `EmbeddedTypeface` or None | `font`: a path, bytes, binary reader or authored `EmbeddedFont` of one TrueType or OpenType face; `kind` `"regular"`, `"bold"`, `"italic"`, `"bold_italic"`; `license=oxoffice.pptx.FontEmbeddingLicense(authorized=True, identity="OFL-1.1: Example Sans")` is required, and `authorized=False` or an empty identity makes `embed_font` raise `ValueError` and change nothing. The writer emits uncompressed EOT, retaining the font's own `fsType`, and turns on `embed_true_type_fonts`. Native PowerPoint checks retain uncompressed EOT and use genuine regular and bold faces. Verify the delivered deck in its receiving application. oxoffice's own renders draw supported enabled embedded faces; a `font_dir=` font of that typeface wins over it, within the caller tier, exact sfnt families win before file aliases. A MicroType Express face (`format` `"compressed_eot"`, `data` None), which PowerPoint writes, is not decoded: oxoffice draws a substitute, so pass the font file with `font_dir=`. Embed only a font whose licence allows it (SKILL.md, rule 7) |
| `embed_true_type_fonts`, `save_subset_fonts` (get and set: True, False or None) | presence-sensitive `p:presentation` flags, None on a new deck until a font is embedded. Own rendering uses embedded faces only when `embed_true_type_fonts` is True. Verify font retention after resaving in the receiving application |
| `to_odp()` → (bytes, diagnostics), `save_odp(path)` → diagnostics, `Presentation.from_odp(path or bytes)` → (presentation, diagnostics) | OpenDocument; diagnostics list what was dropped as (path, reason): read them; a placeholder that inherits its geometry keeps its place and text but comes back from ODP as a plain text box (`shapes.title` is None) |

## Slide

`shapes`, `placeholders` (`slide.placeholders[idx]` looks one up by its `idx`; `len` and a loop give them all, in idx
order, past a missing idx), `slide_layout` (settable), `hidden` (settable),
`try_replace_text(old, new, *, expect=None, notes=True)` → int (this slide only, its notes unless `notes=False`;
same all-or-nothing count as the presentation's), `notes_text` (get and set; None when the slide has no notes,
setting it creates the notes slide), `has_notes_slide`, `notes_slide` (as python-pptx: creates the notes slide,
a `NotesSlide` whose `notes_text_frame` is a `NotesTextFrame` with `text`, get and set, or None),
`background.fill`, `follow_master_background`, `show_master_shapes` (False hides the master's and layout's shapes,
a logo for example), `comments` (each a `Comment` with `id`, `author_id`, `created`, `text`, `status`, `replies`:
`CommentReply` with the same fields but `replies`), `add_comment(*, id, author_id, created, text, shape_id=None,
text_start=None, text_length=None)` (on the slide, on the shape `shape_id` names, or on a character range of its
text; an unknown shape or author raises `PptxError` and changes nothing),
`reply_to_comment(comment_id, *, id, author_id, created, text)`, `resolve_comment(comment_id)`,
`remove_comment(comment_id)`, `move_comment(from_, to)`, `move_reply(comment_id, from_, to)`. `created` is RFC 3339
with its zone. Two handles of one slide compare equal (`==`); a `Slide` is unhashable (no sets, no dict keys) and
`slide.slide_id` is the id PowerPoint registers (256 and up, as in python-pptx; `prs.sections[k].slide_ids` lists them
by section).

- `header_footer` (`HeaderFooter`: `slide_number` bool, `footer` text or None, `date` text, `"auto"` or None,
  `date_format`, settable; read only: `date_cache`, `date_mode`, `footer_present`, `date_present`,
  `slide_number_present`, `footer_policy`, `date_policy`, `slide_number_policy` (bool or None: the layout's or master's flag that the item is shown), `source` and `policy_source` (where the value comes from: `"slide"`, `"layout"`...)):
  read and write this slide's own placeholders, as `set_header_footer` does for all. A handle to a placeholder that
  a setter removes raises `StaleElementError`.
- `transition` (`SlideTransition`): `type` (`"fade"`, `"push"`, `"wipe"`, `"split"`, `"cover"`, `"uncover"`, `"cut"`,
  `"zoom"` or None), `direction` (checked per type: `"left"`, `"up"`, `"in"`...; another raises `PptxError`),
  `duration` (seconds), `advance_on_click` (None until set), `advance_after` (seconds or None), `apply_to_all()`
  copies it to every slide.
- The `transition` and `header_footer` setters check only the parts they change: two owners of one identity on
  another slide (two `mc:AlternateContent` shapes, for example) do not make them fail. A `header_footer` edit
  adds or removes placeholder shapes, so like `add_shape` it still raises `PptxError` ("ambiguous shape id")
  when a slide of the deck repeats a shape id.
- Media: `shapes.add_movie(file, left, top, width, height, poster_frame_image=None, mime_type=None)` (`mime_type`
  required when the file has no known extension), `slide.media` → tuple of `MediaInfo` (`shape_id`, `kind`
  `"video"` or `"audio"`, `content_type`, `part_name` for embedded media, `target` for a linked one, `volume`,
  `looped`, `trigger`, `trim_start_ms`, `trim_end_ms`, `show_when_stopped`, `poster_relationship_id` (the poster image's relationship id)...), `extract_media(shape_id)` → bytes, `replace_media(shape_id, file,
  mime_type=None)`, `remove_media(shape_id)` (the shape and its part).

## Masters, layouts and themes

- `prs.slide_master` / `prs.slide_masters[k]` (`SlideMaster`): `shapes` (the same `add_*` calls: a logo on every
  slide), `placeholders`, `background.fill`, `slide_layouts` (this master's, a tuple), `theme`, `text_styles`.
- `theme` (`Theme`): `name`, `colors` (`ThemeColors`, a mapping: `colors["accent1"]` → `RGBColor`, `colors["accent1"] =
  "7B1E3A"`, `keys()` (a tuple), iteration over the keys; keys `dk1`, `lt1`, `dk2`, `lt2`, `accent1` to `accent6`,
  `hlink`, `folHlink`, another raises `PptxError`), `fonts` (`ThemeFonts`: `major` for headings, `minor` for body,
  each a `ThemeFontSet` with `latin`, `east_asian`, `complex_script`, settable).
- `text_styles` (`MasterTextStyles`): `title`, `body`, `other`, each a `TextStyleList` of nine levels
  (`body[0]` is level 1, like `paragraph.level`; also `body.level(1)`, one-based); a level has `font` (`name`, `size`, `bold`,
  `color`...), `bullet` (a character, or False), `bullet_color`, `left_indent`, `first_line_indent`.
- A layout (`prs.slide_layouts[k]`, `slide.slide_layout`, settable): `name` (settable), `slide_master`,
  `shapes`, `placeholders`, `background.fill`, `follow_master_background`, `show_master_shapes`,
  `used_by_slides` → tuple of `Slide`. By name: `next(lay for lay in prs.slide_layouts if lay.name == "Title Only")`
  (no `get_by_name`). `slide_layouts.duplicate(layout)` → the copy, under the same name (rename it),
  `slide_layouts.remove(layout)` (refused with `PptxError` while a slide uses it).

## Shapes

- `ShapeCollection`: iteration (the collection's own shapes), `walk()` (a list of `(depth, shape)` for every
  shape, a group before its members, depth 0 for the collection's own; live handles; also on a group's, a layout's
  and a master's `shapes`), `title`, `placeholders`, `add_textbox(left, top, width, height)`,
  `add_shape(MSO_SHAPE.X, left, top, width, height)` (every preset of python-pptx's `MSO_SHAPE`, or a preset name
  such as `"roundRect"`), `add_connector(MSO_CONNECTOR.X, begin_x, begin_y, end_x, end_y)`, `add_picture(file, left,
  top, width=None, height=None)` (one size alone scales the other, an EMF picture too), `add_table(rows, cols, left,
  top, width, height)`, `add_group_shape()` (an empty group), `duplicate(shape, *, offset=None, index=None,
  target=None)` → the copy (`target`: another slide of this deck; `recipes.md`), `remove(shape)` (with the effects that
  animate it), `move(from_, to)` (z-order: index 0 is the back). A group's `shapes` take the same `add_*`
  calls, and the group grows to hold its members; a negative width or height raises `PptxError` (zero is allowed).
  `add_shape`, on a slide or in a group, writes python-pptx's
  `p:style` (accent1 fill and line, `effectRef idx="2"`, the minor font in `lt1`): the shape draws in the theme's
  colours with no direct fill or line (`fill.type` None) until they are set; `add_textbox` writes none.
  `shape.remove_style()` drops that `p:style` (an autoshape or a connector; a no-op without one).
  `add_connector` writes python-pptx's `p:style` (accent1 line, `effectRef idx="1"`: the theme's first effect style,
  an outer shadow in the default theme); `theme_effect_index = 0` gives a line without it.
- Arrange: `group([shapes])` → the group, members keep their slide position and id, a placeholder raises
  `PptxError`; `shape.ungroup()` → the members, keeping their position; `align([shapes], "left"`, `"center"`,
  `"right"`, `"top"`, `"middle"` or `"bottom"`, `relative_to="selection"` or `"slide")`; `distribute([shapes],
  "horizontal"` or `"vertical", relative_to=...)` (at least three shapes relative to the selection).
- `Shape`: `shape_id`, `name` (settable), `shape_type` (`MSO_SHAPE_TYPE`), `left`, `top`, `width`, `height`
  (settable; None on a placeholder that inherits its geometry from the layout: `effective_geometry()` returns the
  inherited `(left, top, width, height)`, and a setter copies it before changing one value), `rotation`, `flip_h`,
  `flip_v` (`ValueError` on a table or chart frame), `has_text_frame`, `text` (setting it drops run
  formatting), `text_frame`, `fill`, `line`, `shadow`, `auto_shape_type` (get and set: `MSO_SHAPE` or a preset name
  such as `"roundRect"`; ValueError on a shape that is not an autoshape), `theme_effect_index` (the `effectRef` of
  `p:style`, None without one; setting it raises `PptxError` on a shape without `p:style`), `click_action`
  (`hyperlink.address`: a web link on the whole shape, get and set; `target_slide`: a `Slide` or None, get and set, a
  click jumps to that slide; for a jump `hyperlink.address` reads the target part, such as `"slide3.xml"`; removing
  the target slide leaves a link that does nothing), `adjustments`, `has_table`, `table`, `image` (`blob`,
  `content_type`, `ext`), `replace_image(file)` (keeps position, size and crop), `crop_left`, `crop_top`,
  `crop_right`, `crop_bottom` (a picture's crop, fractions of its size, settable), `shapes` (a group's children),
  `xml` (bytes, read only) and `element` (Raw XML below).
- Charts: `shapes.add_chart(chart_type, left, top, width, height, chart_data)` → the graphic frame, an editable
  chart with its embedded workbook, from python-pptx's data objects: `oxoffice.pptx.CategoryChartData` (`categories = [...]`,
  `add_series(name, values, number_format=None)` → `CategorySeriesData`: `name`, `values`, `number_format`) or
  `oxoffice.pptx.XyChartData` (`add_series(name)` → `XySeriesData`: `add_data_point(x, y)`, `x_values`, `y_values`);
  `chart_type` a `oxoffice.pptx.XL_CHART_TYPE` (`COLUMN_CLUSTERED`, `LINE` (with markers: python-pptx's `LINE_MARKERS`),
  `PIE`, `DOUGHNUT`, `AREA`, `RADAR`, `XY_SCATTER` (with lines)). `shape.has_chart`, `shape.chart` (`Chart`:
  `chart_type` (python-pptx's `XL_CHART_TYPE` value as an int, also for a stacked, horizontal, marker-free or
  exploded kind that oxoffice does not write; None for a valid kind it cannot name);
  `categories`; `series`: `ChartSeries` with `name` and `values`, nan for a missing point; `has_legend`,
  `legend_position` (`"r"`, `"l"`, `"t"`, `"b"` or `"tr"`), `legend_overlay` (True draws the legend over the plot),
  get and set, drawn by the renders) reads any chart, `chart.replace_data(chart_data)` rewrites its numbers,
  categories and series names and its workbook, keeping each kept series' formatting.
- Accessibility: `alt_text` (`descr`, the text a screen reader and Google Slides read), `alt_title`, `decorative`
  (PowerPoint's "Mark as decorative"), on every kind of shape.
- Placeholders: `is_placeholder`, `placeholder_format` (`PlaceholderFormat`: `idx`, `type`: `PP_PLACEHOLDER`),
  `slide.placeholders[idx]`; `insert_picture(file)` on a picture or content placeholder → the picture, cropped to
  fill the frame.
- Connectors: `begin_connect(shape, site)`, `end_connect(shape, site)` glue an end to a connection site of
  another shape (for a rectangle 0 top, 1 left, 2 bottom, 3 right) and move it there; `begin_x`, `begin_y`,
  `end_x`, `end_y` read and move an end, releasing its glue.
- `TextFrame`: `paragraphs`, `add_paragraph()`, `text` (`""` leaves one paragraph with no run), `clear()` (as
  python-pptx: keeps the first paragraph and its formatting, drops its runs and the other paragraphs), `try_replace_text(old, new, *, expect=None)` → int
  (this frame only), `margin_left`, `margin_right`, `margin_top`, `margin_bottom`, `word_wrap`,
  `auto_size` (`MSO_AUTO_SIZE`), `autofit`, `vertical_anchor` (`MSO_ANCHOR`), `fit_text(...)`, `element`. Table
  cells have one too (`cell.text_frame`).
- `Paragraph`: `runs`, `add_run(text="")`, `text`, `alignment` (`PP_ALIGN`), `level`, `bullet` (a character, or
  False; also `bullet_char`), `bullet_color`, `bullet_size` (a multiple of the text size, or a
  `Length` such as `Pt(14)` for an absolute size), `bullet_font`,
  `auto_number` (a numbering scheme such as `"arabicPeriod"`, `"alphaLcParenR"`, `"romanUcPeriod"`),
  `auto_number_start`, `line_spacing` (a multiple such as 1.5 or a `Length`; zero or a negative one raises), `space_before`, `space_after` (a `Length` such as `Pt(6)`, or a float
  for a multiple of the line), `left_indent`, `right_indent`, `first_line_indent`, `font`,
  `add_field("slidenum")` (or `"datetime1"` to `"datetime13"`, optional cached text second; another type raises).
- `Run`: `text`, `font` (`name`, `size`, `bold`, `italic`, `underline`, `strike`, `all_caps`, `small_caps`,
  `baseline` (0.3 superscript, -0.25 subscript), `spacing` (character spacing, a `Length`: `Pt(2)`), `highlight_color`
  (a `ColorFormat`), `language` (a tag, `"fr-FR"`), `language_id` (the same as an `MSO_LANGUAGE_ID`, `FRENCH` for
  `"fr-FR"`; None clears it), `east_asian_name`, `complex_script_name`, `color`: a
  `ColorFormat` as in python-pptx, `font.color.rgb = ...` or the shortcut `font.color = ...`), `hyperlink.address`
  (get and set, also on a table cell's runs). Shape fills and lines use `fill.fore_color.rgb` and `line.color.rgb`, as in python-pptx.
- `ColorFormat`: `rgb`, `theme_color` (set `MSO_THEME_COLOR.ACCENT_2` or `"accent2"`: writes a scheme colour that
  follows the theme; reads an `MSO_THEME_COLOR`, `NOT_THEME_COLOR` for a direct RGB colour, and raises
  `AttributeError` when the run has no direct colour), `type` (`oxoffice.pptx.enum.dml.MSO_COLOR_TYPE`: `RGB`, `SCHEME`,
  `HSL`, `PRESET`, `SCRGB`, `SYSTEM`, or None; compare with the enum, not a string; `MSO_THEME_COLOR_INDEX` is an alias of
  `MSO_THEME_COLOR`), `brightness` (-1 to 1).
- `FillFormat`: `solid()`, `background()` (no fill), `fore_color`, `type` (`MSO_FILL`), `transparency` (0 opaque to
  1, written as the colour's alpha, rounded as python-pptx does: 0.8 writes 20000); `gradient()` (two stops in accent1), `gradient_angle` (degrees,
  counter-clockwise as in python-pptx), `gradient_path` (None for linear), `gradient_stops` (`GradientStops`: index,
  `len`, `del gradient_stops[k]`, `append(position)` → a `GradientStop` with `position` 0 to 1 and `color`);
  `patterned()`, `pattern` (`MSO_PATTERN_TYPE`), `back_color`; `picture(file)` (shapes, table cells, backgrounds).
  `LineFormat`: `width`, `color.rgb`, `fill`, `dash_style` (`MSO_LINE_DASH_STYLE`), `head_end` and `tail_end`
  (`LineEndFormat`: `type` `MSO_ARROWHEAD_STYLE`, `width` `MSO_ARROWHEAD_WIDTH`, `length` `MSO_ARROWHEAD_LENGTH`).
- `ShadowFormat` (`shape.shadow`): `inherit` (False writes an empty `a:effectLst`: no theme shadow),
  `visible`, `color.rgb`, `alpha` (0 to 1), `blur_radius`, `distance` (EMU), `direction` (degrees), `align`
  (`"tl"` to `"br"`), `rotate_with_shape`; setting one writes `a:effectLst/a:outerShdw` in `spPr`.
- `Table`: `cell(r, c)` (a `Cell`: `text`, `text_frame`, `vertical_anchor`, `merge(other)`, `split()`,
  `is_merge_origin`, `is_spanned` (covered by a merge), `span_height`, `span_width`, `fill`, `margin_left`,
  `margin_right`, `margin_top`, `margin_bottom` (settable), `border_left`, `border_right`, `border_top`,
  `border_bottom` (each a `LineFormat`: set its `width` and `color.rgb`)), `columns[k].width`, `rows[k].height`
  (a render grows a row to its tallest cell text, as PowerPoint does; the file keeps the stored height),
  `rows[k].cells`, `rows.add_row(index=None)` → the new row, `rows.remove(row)`, `columns.add_column(index=None)`,
  `columns.remove(column)`: a new row or column copies a neighbour's size; re-fetch the cells and rows after each.
  Style options as in PowerPoint's Table Design tab: `first_row`, `last_row`, `first_col`, `last_col`,
  `horz_banding`, `vert_banding`; `style_id` (a built-in style GUID such as `"{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"`,
  Medium Style 2 - Accent 1, or one of the deck's, stored as written; another raises `PptxError`).

## Text fit and autofit

Setting `auto_size` writes the flag only: `MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE` ("shrink text on overflow") writes an
empty `a:normAutofit`, `SHAPE_TO_FIT_TEXT` an `a:spAutoFit`, and the shape keeps its size. `prs.refresh_autofit()`
then writes what PowerPoint stores: the `fontScale` and `lnSpcReduction` of each shrinking frame, the new height of
each resizing shape; call it after the last text change and before `save`, in either order of `auto_size` and text.
`text_frame.fit_text(font_family=None, max_size=18)` writes the largest whole point size up to `max_size` that fits
on every run (python-pptx's call; `font_family=None` keeps each run's font), turns autofit off and wrap on; it
raises `PptxError` when the text does not fit even at 1 pt. It lays out its own slide only, so another slide
that cannot render (no layout relationship, a notes master without its theme) does not make it fail, where
`fit_report` and `refresh_autofit` still raise: on such a deck, fit the frames one by one with `fit_text`.

`AutofitUpdate` (from `fit_text`, in `refresh_autofit().updates` and `FitFrameReport.update`): `owner_kind`, `owner_part`, `child_path` (list of ints)
(`"slide"`, `"layout"`, `"master"`, `"notes-master"`...), `slide_index`, `shape_id`, `name`, `cell`, `mode`
(`"normal"`, `"shape"`, `"none"`), `status` (`"updated"`, `"unchanged"`, `"empty"` for a frame without text),
`font_scale` and `line_spacing_reduction` (hundred-thousandths), `point_size` (from `fit_text`), `old_bounds` and
`new_bounds` (left, top, width, height in EMU), `changed`, `diagnostics` (the fonts measured with a stand-in, such as
`requested font "Calibri" measured with "Carlito"`: pass `font_dir=` or install them when the fit matters).

## Raw XML

The way out when oxoffice has no API for an element (no lxml, no `_element`): `element` on `Shape`, `TextFrame`,
`Paragraph`, `Run`, `Table`, `Cell`, `Slide`, a layout and `SlideMaster` gives an `Element`; `element.xml` is the
element as a str (`p:sp`, `p:txBody`, `a:p`, `a:tbl`, `p:sld`...), `element.replace_xml(xml)` (a str) replaces it.
`shape.xml` is the same XML as bytes, read only. A replacement raises `PptxError` and leaves the presentation
unchanged when the XML is malformed, has a DOCTYPE, has another root element or references an `r:id` the part lacks
(add the picture or link first), and so does an unknown or misplaced `p:` or `a:` element ("unknown or misplaced
direct XML child"): copy the structure from XML PowerPoint wrote. A replacement retires handles (Handles above).

## Errors instead of silent results

A slide whose groups (and `mc:AlternateContent`) nest deeper than 32 levels is refused at open with `XmlError`
("... nesting exceeds limit 32") instead of crashing, and `add_group_shape` refuses a 33rd level with `PptxError`.

A bare int is EMU: `font.size = 12` (from 1 to 4000 points), `space_before = 6`, `space_after = 6` and
`font.spacing = 2` raise `ValueError` naming `Pt`, and so does `line_spacing = 0`: write `Pt(12)`, or a float for a
multiple of the line in spacing.
`font.name = ""` raises, and so do `save` to a `.pdf` path, a slide size outside 1 to 56 inches, a flip on a table or
chart frame and an unknown table `style_id`. An `RGBColor` is a value:
assign a new one (`fill.fore_color.rgb = "7B1E3A"`). `prs.slides._sldIdLst` raises an error naming
`prs.slides.remove(slide)` and `prs.slides.move(i, j)`; `shape._element` and `text_frame._txBody` raise
`NotImplementedError` naming `element.xml` and `element.replace_xml` (Raw XML).

Embedded typefaces and faces are immutable detached snapshots. Authored
`EmbeddedFont(font, kind="regular", *, license=...)` must match the kind and
licence passed to `embed_font`. Invalid inputs and read failures leave the deck
unchanged. `bundled_fonts_only=True` keeps a render to the embedded, caller and bundled faces.
