"""Check what the skill examples wrote, after run_examples.py: the files each example promises, with the
content it describes. Reads them with oxoffice, python-docx, python-pptx and openpyxl. A document's paragraphs are read from
`oxoffice docx text --json` (one call per file, cached): on a build with debug assertions, walking `Document.paragraphs`
costs tens of milliseconds per paragraph, minutes for the whole check.

    python tests/check_outputs.py WORK_DIR
"""

import functools
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pptx

import oxoffice.docx
import oxoffice.pptx
import oxoffice.xlsx

WORK = Path(sys.argv[1])
d = WORK / "docx"


@functools.cache
def paragraphs(name):
    """The paragraphs of `oxoffice docx text --json`, in document order: the body's and, marked by their `path`,
    the table cells', each with `text`, `style`, `runs` (text and formatting), `path` and `body_index`. The body's
    are those of Document.paragraphs in a document without tracked paragraph-mark deletions or tables inside
    content controls, as every output here."""
    res = subprocess.run(["oxoffice", "docx", "text", "--json", str(d / name)], capture_output=True,
                         text=True, encoding="utf-8")
    assert res.returncode == 0, f"oxoffice docx text --json {name}: {res.stderr.strip()}"
    return json.loads(res.stdout)["paragraphs"]


in_cell = lambda q: any(step["kind"] == "cell" for step in q["path"])
body = lambda name: [q for q in paragraphs(name) if not in_cell(q)]
texts_of = lambda name: [q["text"] for q in body(name)]


def cell_text(name, first, row, col):
    """The text of a cell of the table whose first cell reads `first`."""
    cells = [q for q in paragraphs(name) if in_cell(q)]
    at = lambda q: tuple(s["index"] for s in q["path"] if s["kind"] in ("row", "cell"))
    table = next(q["body_index"] for q in cells if at(q) == (0, 0) and q["text"] == first)
    return "\n".join(q["text"] for q in cells if q["body_index"] == table and at(q) == (row, col))


texts = texts_of("edited.docx")
assert any("Issue C, for approval" in t for t in texts) and any("two points lower" in t for t in texts)
doc = oxoffice.docx.Document.open(d / "commented.docx")
first = next(c for c in doc.comments if c.parent_id is None)
assert first.resolved and first.date
assert any(c.text == "Rename this column?" and c.date for c in doc.comments)
assert first.anchor_text == "about 12 mm"
reviewed = oxoffice.docx.Document.open(d / "reviewed.docx")
root = next(c for c in reviewed.comments if c.id == first.id)
assert (root.anchor_text, root.resolved, len(reviewed.comments)) == ("bearing positions", True, len(doc.comments))
assert [c.parent_id for c in reviewed.comments if c.text == "The 2019 survey marks."] == [root.id]
assert not any(s.startswith("the bearing at pier 2") for s in texts_of("reviewed.docx"))
assert oxoffice.docx.Document.open(d / "moved-cli.docx").comments[0].anchor_text == "bearing positions"
method = [s for s in texts_of("scoped.docx") if "Drainage performance was checked" in s]
assert method[0].startswith("Drainage performance was checked by pouring water at the high points of each span")
assert all("high points of the deck" in t for t in method[1:]) and len(method) > 1
actions = [cell_text("scoped.docx", "Ref", r, 5) for r in (1, 5)]
assert actions == ["Monitor", "No action"]
issue = texts_of("issue-c.docx")
assert any("Issue C" in s for s in issue) and not any("Issue B" in s for s in issue)
for name in ("issue-c-tracked.docx", "tracked.docx"):
    revisions = oxoffice.docx.Document.open(d / name).revisions
    assert revisions and {r.author for r in revisions} == {"Reviewer"}
assert any("two points lower" in s for s in texts_of("tracked.docx"))
report = texts_of("report.docx")
for name in ("checked.docx", "accepted.docx"):
    lines = texts_of(name)
    assert any("two points lower" in s for s in lines) and not any("three points lower" in s for s in lines)
assert len(oxoffice.docx.Document.open(d / "accepted.docx").revisions) == 0
added = texts_of("added.docx")
k = next(k for k, s in enumerate(added) if s.startswith("None of these defects"))
assert added[k + 1] == "The next principal inspection is due in 2031." and len(added) == len(report) + 1
moved = texts_of("restructured.docx")
lead = report.index("The main findings are:")
assert moved[moved.index("The main findings are:") - 1] == report[lead + 1]   # moved one item down
assert len(moved) == len(report) - 1
def toc_links(name):   # a rebuilt TOC links each entry to a _Toc bookmark and gets its page from a PAGEREF
    with zipfile.ZipFile(d / name) as z:
        xml = z.read("word/document.xml").decode()
    return xml.count('w:anchor="_Toc'), xml.count("PAGEREF _Toc"), xml.count('w:name="_Toc')


assert toc_links("report.docx") == (0, 0, 0)   # the input's TOC is plain cached text
for name in ("toc.docx", "fields.docx"):
    entries = [q["text"] for q in body(name) if re.fullmatch(r"TOC\d", q["style"] or "")]
    assert len(entries) > 3 and all(s.split("\t")[-1].isdigit() for s in entries)
    assert toc_links(name) == (len(entries), len(entries), len(entries)), (name, toc_links(name), len(entries))
page = lambda name: next(s.split("\t")[-1] for s in texts_of(name) if s.startswith("Access arrangements\t"))
assert int(page("fields.docx")) == int(page("toc.docx")) + 1   # update_layout_backed_fields followed the page break
i = next(k for k, s in enumerate(texts_of("styled.docx")) if s.startswith("The overall condition index"))
styled = oxoffice.docx.Document.open(d / "styled.docx").paragraphs[i]
assert styled.text.startswith("The overall condition index")   # the JSON's index is the handle's
assert (styled.style, styled.paragraph_format.space_after, styled.paragraph_format.keep_with_next) == ("Caption", oxoffice.docx.Pt(12), True)
assert [(c.anchor_text, c.text) for c in oxoffice.docx.Document.open(d / "commented-cli.docx").comments] == [("about 12 mm", "Which reference?")]
assert [(c.anchor_text, c.text) for c in oxoffice.docx.Document.open(d / "commented-cell.docx").comments] == [("spalled concrete", "Which face?")]
assert all(c.date for name in ("commented-cli.docx", "commented-cell.docx") for c in oxoffice.docx.Document.open(d / name).comments)
record = json.loads((d / "report.json").read_text())
assert len(record["paragraphs"]) > 100 and any(s["kind"] == "footer" for s in record["stories"]), record["stories"][:1]
assert sorted(f.name for f in (d / "checked-pages").iterdir()) == [f"checked_page{k}.png" for k in (1, 2, 3)]
assert all(f.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n" for f in (d / "checked-pages").iterdir())
assert json.loads((d / "layout.json").read_text())["page_count"] > 1
assert any(line.startswith("footer\t") for line in (d / "all-stories.txt").read_text().splitlines())
assert (d / "redline-tracked.pdf").read_bytes()[:5] == b"%PDF-"
from_python = oxoffice.docx.Document.open(d / "redline-py.docx")
assert [(r.kind, r.author, r.story.kind) for r in from_python.revisions] == [
    ("deletion", "Reviewer", "body"), ("insertion", "Reviewer", "body")]
red = oxoffice.docx.Document.open(d / "redline.docx")
assert [(r.kind, r.story.kind) for r in red.revisions] == [("deletion", "body"), ("insertion", "body")]
assert any(r["text"] == "safety of path users" and r["formatting"]["bold"] for q in body("bold.docx") for r in q["runs"])
assert not any(s.startswith("Access equipment, traffic management") for s in moved)
assert any(q["text"] == "Replace the handrail caps" for q in paragraphs("table.docx") if in_cell(q))
with zipfile.ZipFile(d / "from-template.docx") as z:
    assert b"wordprocessingml.document.main+xml" in z.read("[Content_Types].xml")
assert texts_of("note.docx") == ["Site visit note", "Visited on 27 September 2026."]
check = docx.Document(d / "checklist.docx")
assert check.core_properties.title == "Inspection checklist" and check.core_properties.author == "Claude"
assert [(p.style.name, p.text) for p in check.paragraphs] == [
    ("Title", "Inspection checklist"), ("Note box", "Bring the 2019 survey marks and a tape."),
    ("List Paragraph", "Check the bearings."), ("List Paragraph", "Photograph the deck joints.")]
assert check.styles["Note box"].font.italic and check.styles["Note box"].base_style.name == "Normal"
num = [p._p.pPr.numPr for p in check.paragraphs[2:]]
assert all(n is not None and n.numId.val == num[0].numId.val for n in num)
toc1 = [q["text"] for q in body("with-toc.docx") if q["style"] == "TOC1"]
assert [s.split("\t")[0] for s in toc1] == ["Scope", "Findings", "Recommendations"]
assert all(s.split("\t")[1].isdigit() for s in toc1)
with zipfile.ZipFile(d / "with-toc.docx") as z:
    assert b'TOC \\o "1-2" \\h' in z.read("word/document.xml")
assert body("visit.docx")[0]["style"] == "Heading1" and cell_text("visit.docx", "Item", 1, 0) == "Pier 2"
form = oxoffice.docx.Document.open(d / "filled-form.docx")
assert [(c.tag, c.text) for c in form.content_controls() if c.tag == "status"] == [("status", "Final")]
assert [(f.name, f.value) for f in form.legacy_form_fields()] == [("Inspector", "Inspector A")]
assert (form.document_protection.mode, form.document_protection.enforcement) == ("forms", True)
findings = texts_of("findings.docx")
assert findings[:2] == ["Findings", "Inserted after the heading."]
with zipfile.ZipFile(d / "chart.docx") as z:
    chart = re.findall(r"<c:v>([^<]*)</c:v>", z.read("word/charts/chart1.xml").decode())
assert chart == ["Inspections", "2024", "2025", "2026", "12", "15", "9"]
with zipfile.ZipFile(d / "chart-updated.docx") as z:   # the 0.13.0 section: the data replaced, the workbook with it
    assert re.findall(r"<c:v>([^<]*)</c:v>", z.read("word/charts/chart1.xml").decode()) == ["Inspections", "2024", "2025", "2026", "2027", "12", "15", "9", "11"]
    assert any(n.endswith(".xlsx") for n in z.namelist())
for name, password, text in (("locked.docx", "correct horse", "Issue C"), ("relocked.docx", "battery staple", "Issue D"), ("locked-py.docx", "correct horse", "Issue E")):
    assert (d / name).read_bytes()[:4] == b"\xd0\xcf\x11\xe0"     # a compound file, not a zip
    protected = oxoffice.docx.Document.open_encrypted(d / name, password)
    assert any(text in q.text for q in protected.paragraphs), name
    try:
        oxoffice.docx.Document.open_encrypted(d / name, "wrong")
        raise AssertionError(f"{name} opened with a wrong password")
    except oxoffice.docx.DocxError:
        pass
restarted = oxoffice.docx.Document.open(d / "restarted.docx").paragraphs
assert [q.text for q in restarted] == ["Scope", "Findings", "Annex A", "Annex B"]
assert restarted[0].numbering is None and restarted[2].numbering == restarted[3].numbering is not None
with zipfile.ZipFile(d / "restarted.docx") as z:
    assert b"w:startOverride" in z.read("word/numbering.xml")
for name in ("embedded.docx", "embedded-py.docx"):
    font = next(f for f in oxoffice.docx.Document.open(d / name).fonts if f.name == "Aileron")
    assert [(e.kind, e.license.identity) for e in font.embedded_fonts] == [("regular", "CC0-1.0: Aileron")]
p = WORK / "pptx"
base = len(pptx.Presentation(p / "deck.pptx").slides)
assert [len(pptx.Presentation(p / n).slides) for n in ("merged.pptx", "appended.pptx", "merged-py.pptx")] == [
    base + 2, 2 * base, base + 2]
merged = oxoffice.pptx.Presentation(p / "merged-py.pptx")
assert [s.shapes.title.text for s in list(merged.slides)[base:]] == ["Appendix A", "Appendix B"]
chart = next(sh for sh in pptx.Presentation(p / "chart.pptx").slides[base].shapes if sh.has_chart).chart
assert list(chart.plots[0].categories) == ["Option A", "Option B", "Option C"]
assert list(chart.plots[0].series[0].values) == [236.0, 230.0, 251.0]
for name, password, date in (("locked.pptx", "correct horse", "9 April 2025"), ("relocked.pptx", "battery staple", "16 April 2025"), ("locked-py.pptx", "correct horse", "23 April 2025")):   # 0.13.0: protected decks
    assert (p / name).read_bytes()[:4] == b"\xd0\xcf\x11\xe0"
    protected = oxoffice.pptx.Presentation.open_encrypted(p / name, password)
    assert any(date in sh.text_frame.text for s in protected.slides for sh in s.shapes if sh.has_text_frame), name
    try:
        oxoffice.pptx.Presentation.open_encrypted(p / name, "wrong")
        raise AssertionError(f"{name} opened with a wrong password")
    except oxoffice.pptx.PptxError:
        pass
assert "\n# " in (p / "deck.md").read_text() and "<section" in (p / "deck.html").read_text()
for name in ("embedded.pptx", "embedded-py.pptx"):
    fonts = oxoffice.pptx.Presentation(p / name).embedded_fonts
    assert [(t.typeface, [f.format for f in t.faces]) for t in fonts] == [("Aileron", ["eot"])]
    assert oxoffice.pptx.Presentation(p / name).embed_true_type_fonts
frames = lambda name: [sh.text_frame for s in pptx.Presentation(p / name).slides for sh in s.shapes if sh.has_text_frame]
assert any("9 April 2025" in f.text for f in frames("dated.pptx")) and not any("2 April 2025" in f.text for f in frames("dated.pptx"))
works = next(f for f in frames("run-edited.pptx") if f.text.startswith("Works:")).paragraphs[0].runs[0]
assert works.text == "Works: EUR 188,000" and works.font.size is not None
with zipfile.ZipFile(p / "c3.pptx") as z:
    thread = b"".join(z.read(n) for n in z.namelist() if n.startswith("ppt/comments/"))
assert b"Source for the costs?" in thread and b"Framework rates, 2025." in thread and b'status="resolved"' in thread
with zipfile.ZipFile(p / "c3-google.pptx") as z:
    classic = b"".join(z.read(n) for n in z.namelist() if n.startswith("ppt/comments/"))
    assert not any("modernComment" in n for n in z.namelist())
assert b"p:cmLst" in classic and b"Source for the costs?" in classic and b"Framework rates, 2025." in classic
assert (p / "deck.pdf").read_bytes()[:5] == b"%PDF-"
assert (p / "thumb.png").read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
slides = json.loads((p / "deck.json").read_text())["slides"]
assert len(slides) == 7 and any("Three options" in json.dumps(s) for s in slides)
assert [f.name for f in (p / "slide-5").iterdir()] == ["deck_slide5.png"]
texts = "\n".join(sh.text_frame.text for s in pptx.Presentation(p / "edited.pptx").slides for sh in s.shapes if sh.has_text_frame)
assert "EUR 236,000" in texts and "eight weeks" in texts
shapes = pptx.Presentation(p / "shapes.pptx").slides[3].shapes
badge = next(sh for sh in shapes if sh.has_text_frame and sh.text_frame.text == "Decision")
assert str(badge.fill.fore_color.rgb) == "7B1E3A"
styled = pptx.Presentation(p / "styled.pptx").slides[4].shapes
card, arrow = styled[len(styled) - 2], styled[len(styled) - 1]
assert card.auto_shape_type == pptx.enum.shapes.MSO_SHAPE.RECTANGLE and str(card.fill.fore_color.rgb) == "F2F2F2"
assert card.shadow.inherit is False and b'<a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl"' in card._element.xml.encode()
assert arrow.line.dash_style == pptx.enum.dml.MSO_LINE_DASH_STYLE.DASH
assert b'<a:tailEnd type="triangle" w="lg" len="lg"/>' in arrow._element.xml.encode()
assert b'<a:effectRef idx="0">' in arrow._element.xml.encode()
imported, base = pptx.Presentation(p / "imported.pptx").slides, pptx.Presentation(p / "deck.pptx").slides
assert len(imported) == len(base) + 1 and imported[1].shapes.title.text == "Appendix: survey method"
assert imported[1].slide_layout.name == "Title Only"
def texts_of(shapes):
    for sh in shapes:
        yield from texts_of(sh.shapes) if sh.shape_type == 6 else [sh.text_frame.text if sh.has_text_frame else ""]
scoped = [" ".join(texts_of(s.shapes)) for s in pptx.Presentation(p / "scoped.pptx").slides]
assert "12 mm" in scoped[1] and "14 mm" in scoped[2] and "12 mm" not in scoped[2]
assert "Total: EUR 236,000" in scoped[5] and "EUR 230,000" in scoped[6]
re_deck = pptx.Presentation(p / "reordered.pptx")
assert re_deck.slides[2].notes_slide.notes_text_frame.text == "Mention the photo record for each defect."
assert re_deck.slides[-1].shapes.title.text == "Questions"
with zipfile.ZipFile(p / "from-template.pptx") as z:
    assert b"presentationml.presentation.main+xml" in z.read("[Content_Types].xml")
before, grown = pptx.Presentation(p / "deck.pptx").slides[3].shapes, pptx.Presentation(p / "grown.pptx").slides[3].shapes
table, old = next(sh.table for sh in grown if sh.has_table), next(sh.table for sh in before if sh.has_table)
assert len(table.rows) == len(old.rows) + 1 and table.cell(len(old.rows) - 1, 0).text == "Contingency"
assert table.cell(len(table.rows) - 1, 0).text == old.cell(len(old.rows) - 1, 0).text
assert table.rows[len(old.rows) - 1].height in (old.rows[len(old.rows) - 2].height, old.rows[len(old.rows) - 1].height)
group = grown[len(before)]
assert group.shape_type == 6 and [sh.has_text_frame and sh.text_frame.text for sh in group.shapes][1] == "Legend"
links = pptx.Presentation(p / "links.pptx")
option_b = next(sh for sh in links.slides[3].shapes if sh.has_text_frame and sh.text_frame.text.startswith("Option B"))
assert option_b.click_action.target_slide.slide_id == links.slides[4].slide_id
assert links.slides[0].shapes[3].click_action.hyperlink.address == "https://example.com/footbridge"
with zipfile.ZipFile(p / "links.pptx") as z:
    comment = b"".join(z.read(n) for n in z.namelist() if n.startswith("ppt/comments/"))
assert b"Which option did the board pick?" in comment and f'<ac:spMk id="{option_b.shape_id}"/>'.encode() in comment
one_shot = pptx.Presentation(p / "s5.pptx")
assert len(one_shot.slides) == 8 and one_shot.slides[7].notes_slide.notes_text_frame.text == "Questions from the board."
assert one_shot.core_properties.title == "Footbridge options" and one_shot.core_properties.author == "Claude"
footers = [sh.text_frame.text for s in list(one_shot.slides)[1:] for sh in s.placeholders
           if sh.placeholder_format.type == pptx.enum.shapes.PP_PLACEHOLDER.FOOTER]
assert footers == ["Riverton Footbridge"] * 7
assert json.loads((p / "fit.json").read_text())["overflow"] is True
branded = oxoffice.pptx.Presentation(p / "branded.pptx")
assert str(branded.slide_master.theme.colors["accent1"]) == "7B1E3A" and branded.slide_master.theme.fonts.major.latin == "Georgia"
assert branded.slide_master.shapes[len(branded.slide_master.shapes) - 1].alt_text == "Company logo"
assert {s.transition.type for s in branded.slides} == {"fade"} and branded.core_properties.title == "Footbridge options"
assert [s.header_footer.slide_number for s in branded.slides][:2] == [False, True]
steps = oxoffice.pptx.Presentation(p / "steps.pptx").slides[7].shapes
assert [para.auto_number for para in steps[1].text_frame.paragraphs] == ["arabicPeriod"] * 3
assert steps[1].text_frame.paragraphs[0].runs[0].font.size <= oxoffice.pptx.Pt(24) and steps[2].alt_text == "Survey"
assert b'<a:stCxn id="' in steps[4].xml and b"<a:endCxn" in steps[4].xml
raw = oxoffice.pptx.Presentation(p / "raw.pptx").slides[3].shapes
assert any('numCol="2"' in sh.text_frame.element.xml for sh in raw if sh.has_text_frame)
photo = (d / "photo.png").read_bytes()
assert any(pic.bytes == photo for pic in oxoffice.docx.Document.open(d / "picture-replaced.docx").pictures())
assert [pic.bytes == photo for pic in oxoffice.docx.Document.open(d / "picture-added.docx").pictures()] == [True]
replaced = next(sh for sh in pptx.Presentation(p / "picture.pptx").slides[0].shapes if sh.shape_type == 13)
assert replaced.image.blob == (p / "photo.png").read_bytes()
assert json.loads((p / "structure.json").read_text())["slide_details"][3]["shape_details"]
# ---- xlsx: read back with openpyxl (formulas, not cached values) and oxoffice
x = WORK / "xlsx"
read = lambda name: openpyxl.load_workbook(x / name)
source = zipfile.ZipFile(x / "budget.xlsx")
edited_book = read("edited.xlsx")
assert edited_book.sheetnames == ["Budget", "Q1 notes", "Summary"]
budget = edited_book["Budget"]
assert budget["C4"].value == 3 and budget["E4"].value == "=C4*D4" and budget["H4"].value == "Invoiced"
assert budget["I4"].value == '=IF(F4<DATE(2026,3,1),"yes","no")' and budget["H5"].value is None
assert budget["A3"].font.bold and budget["A3"].fill.fgColor.rgb.endswith("FFFF00") and budget.freeze_panes == "A4"
assert budget["D6"].comment is not None and budget["D6"].comment.text == "Quote from the designer, valid until March."
assert edited_book["Summary"]["B1"].value == "=SUM(Budget!E4:E11)"
assert [str(r) for r in budget.merged_cells.ranges] == ["A1:H1"]
for part in ("xl/theme/theme1.xml", "docProps/core.xml", "xl/comments1.xml"):   # parts no edit touches: same bytes
    assert zipfile.ZipFile(x / "edited.xlsx").read(part) == source.read(part), part
assert read("qty.xlsx")["Budget"]["C4"].value == 3
code = read("code.xlsx")["Budget"]["G4"]
assert code.value == "008" and code.data_type == "s"
written = read("written.xlsx")["Budget"]
assert written["G5"].value == "013" and written["F5"].value.date().isoformat() == "2026-02-27"
assert written["E14"].value == "=E12*0.1" and written["E15"].value is None and written["E14"].font.bold
assert written["J4"].value == "=_xlfn.XLOOKUP(A4,A4:A11,E4:E11)"
assert written.column_dimensions["A"].width >= 28 and written["A3"].alignment.horizontal == "center"
merged = read("merged.xlsx")["Q1 notes"]
assert [c.value for c in merged[7]][:2] == ["north", 12] and [c.value for c in merged[8]][:2] == ["south", "007"]
assert (x / "budget.tsv").read_text(encoding="utf-8").splitlines()[3].startswith("Survey of the river bank\tField\t2\t")
built = read("built.xlsx")
assert built.sheetnames == ["Data", "Notes", "Summary"]
assert built["Data"]["A1"].font.bold and built["Data"].freeze_panes == "A2" and built["Data"]["B2"].value == 1200.5
formatted = read("formatted.xlsx")
assert formatted["Data"]["B2"].number_format == "#,##0.00" and formatted["Data"].column_dimensions["A"].width >= 16
assert formatted["Data"].row_dimensions[1].height == 24 and formatted["Summary"]["B1"].value == "=SUM(Data!B2:B3)"
spilled = zipfile.ZipFile(x / "spilled.xlsx").read("xl/worksheets/sheet1.xml")
assert b't="array"' in spilled and b'ref="D1:D2"' in spilled
for name in ("spilled.xlsx", "edited.xlsx", "kept.xlsx", "dropped.xlsx"):
    oxoffice.xlsx.Workbook(x / name)               # still opens as a workbook
assert b"fullCalcOnLoad" not in zipfile.ZipFile(x / "budget.xlsx").read("xl/workbook.xml")   # the fixture is fresh
cached = lambda name: openpyxl.load_workbook(x / name, data_only=True)["Budget"]["E4"].value
assert cached("budget.xlsx") == 8400 and cached("kept.xlsx") == 12600 and cached("dropped.xlsx") is None   # calculated, or emptied
assert openpyxl.load_workbook(x / "dropped.xlsx")["Budget"]["E4"].value == "=C4*D4"          # the formula stays
assert read("edited.xlsx")["Summary"]["B2"].value == "='Q1 notes'!B2*2"
assert read("written.xlsx")["Budget"]["J5"].value == "='Q1 notes'!B2+E5"
# the 0.10.0 sections: structure, objects, notes, layout, compare, render
cell = lambda name, sheet, ref: read(name)[sheet][ref].value
assert read("renamed.xlsx").sheetnames == ["Budget", "Notes"] and read("hidden.xlsx")["Summary"].sheet_state == "hidden"
assert cell("inserted.xlsx", "Budget", "E14") == "=SUM(E4:E13)" and cell("inserted.xlsx", "Q1 notes", "B2").endswith("A4:E13,5,FALSE)")
assert cell("gone.xlsx", "Summary", "B2") == "=#REF!*2"
assert openpyxl.load_workbook(x / "gone.xlsx", data_only=True)["Summary"]["B2"].value == "#REF!"
objects = read("objects.xlsx")
assert sorted(objects.defined_names) == ["Lines", "TaxRate"] and list(objects["Budget"].tables) == ["Costs"]
assert len(objects["Budget"].data_validations.dataValidation) == 2 and len(objects["Budget"].conditional_formatting) == 2
orders = read("sales.xlsx")["Sales"]
assert list(orders.tables) == ["Orders"] and orders.tables["Orders"].totalsRowCount == 1 and orders["A5"].value == "Total"
assert orders["C5"].value == "=SUBTOTAL(109,Orders[Amount])"
comments = read("comments.xlsx")["Budget"]
assert comments["E12"].comment.text.endswith("signed budget.") and comments["D6"].comment.author == "Ada"
for name in ("repaired.xlsx", "repaired-cli.xlsx"):      # a thread for Excel again, its note copy in Google's form
    with zipfile.ZipFile(x / name) as z:
        assert any(n.startswith("xl/threadedComments/") for n in z.namelist())
    assert read(name)["Budget"]["E4"].comment.text.startswith("======") and read(name)["Budget"]["D6"].comment.author == "Ada"
assert read("note-edited.xlsx")["Budget"]["D6"].comment.text == "Quote valid until April."
assert "A13:D13" in [str(r) for r in read("merged-cells.xlsx")["Budget"].merged_cells.ranges]
assert read("frozen.xlsx")["Budget"].freeze_panes == "B4" and read("grouped.xlsx")["Budget"].row_dimensions[4].outlineLevel == 1
assert read("layout.xlsx")["Budget"].auto_filter.ref == "A3:H11" and read("layout.xlsx")["Budget"].freeze_panes == "B4"
assert (x / "budget.pdf").read_bytes().startswith(b"%PDF") and (x / "page.png").read_bytes()[1:4] == b"PNG"
# the 0.11.0 section: hyperlinks, rich text, grid lines, tab colour, page setup; a render of a file without values
for name in ("look.xlsx", "look-py.xlsx"):
    look = openpyxl.load_workbook(x / name, rich_text=True)["Budget"]
    assert look.sheet_view.showGridLines is False and look.sheet_properties.tabColor.rgb == "FF1F77B4"
assert read("look.xlsx")["Budget"]["A4"].hyperlink.target == "https://example.org/survey"
assert read("look.xlsx")["Budget"]["J4"].hyperlink.location == "'Q1 notes'!A1"
page = read("look.xlsx")["Budget"]
assert page.page_setup.paperSize == 9 and page.page_setup.orientation == "landscape" and page.sheet_properties.pageSetUpPr.fitToPage
assert page.page_setup.fitToWidth == 1 and page.page_setup.fitToHeight == 0
rich = openpyxl.load_workbook(x / "look.xlsx", rich_text=True)["Budget"]["J5"].value
assert str(rich) == "Due soon" and rich[1].font.b and rich[1].font.color.rgb == "FFC00000"
copy = read("look-py.xlsx")["Budget"]
assert copy["A5"].hyperlink.target == "mailto:ann@example.org" and copy["A6"].hyperlink is None
assert copy.page_setup.scale == 80 and copy.page_setup.paperSize == 1 and not copy.sheet_properties.pageSetUpPr.fitToPage
assert (x / "dropped-page.png").read_bytes()[1:4] == b"PNG"
# the 0.11.2 section: borders by side, copied styles, headers, print area and titles, active sheet, document properties
sheet = read("print.xlsx")
total = sheet["Budget"]["A12"].border
assert (total.top.style, total.bottom.style, total.bottom.color.rgb, total.left.style) == ("thin", "double", "FF1F3864", None)
assert sheet["Budget"]["A4"].alignment.indent == 1 and sheet["Budget"]["J3"].alignment.textRotation == 45
assert sheet["Budget"].oddFooter.right.text == "Page &P of &N" and sheet["Budget"].oddHeader.center.text == "Footbridge budget"
assert sheet["Budget"].print_area == "'Budget'!$A$1:$H$14" and sheet["Budget"].print_title_rows == "$1:$3"
assert sheet.active.title == "Q1 notes" and sheet.properties.title == "Footbridge budget" and sheet.properties.creator == "Ada"
assert [p.name for p in sheet.custom_doc_props.props] == ["Project"] and sheet.custom_doc_props.props[0].value == "Falcon"
assert b"<Company>Acme</Company>" in zipfile.ZipFile(x / "print.xlsx").read("docProps/app.xml")
copy = read("print-py.xlsx")
assert copy["Budget"].print_area == "'Budget'!$A$1:$H$14,'Budget'!$J$1:$L$14" and copy["Budget"].print_title_cols == "$A:$A"
assert copy["Budget"].HeaderFooter.differentFirst and copy["Budget"]["B4"].alignment.indent == 2 and copy.active.title == "Q1 notes"
# the 0.13.0 section: calculated spills, protected workbooks
split = oxoffice.xlsx.Workbook(x / "split.xlsx").sheet("Data")
assert split.cell("F1").array_range == "F1:H1" and split.values("F1:H1") == [["a", "b", "c"]]
assert oxoffice.xlsx.Workbook(x / "split-py.xlsx").sheet("Data").values("F3:G4") == [[1.0, 2.0], [2.0, 4.0]]
for name, password, cell in (("locked.xlsx", "correct horse", "D5"), ("relocked.xlsx", "battery staple", "D6"), ("locked-py.xlsx", "correct horse", "D7")):
    assert (x / name).read_bytes()[:4] == b"\xd0\xcf\x11\xe0"
    assert oxoffice.xlsx.Workbook.open_encrypted(x / name, password).sheet("Data").cell(cell).value in (7.0, 8.0, 9.0), name
    try:
        oxoffice.xlsx.Workbook.open_encrypted(x / name, "wrong")
        raise AssertionError(f"{name} opened with a wrong password")
    except oxoffice.xlsx.XlsxError:
        pass
# the core calls of the xlsx SKILL.md and its recipes (references/recipes.md), run in a folder of their own
r = WORK / "xlsx-skill"
open_ledger = lambda name: oxoffice.xlsx.Workbook(r / name).sheet("Ledger")
core = oxoffice.xlsx.Workbook(r / "core.xlsx").sheet("Budget")
assert core.cell("E14").formula == "SUM(E4:E10)" and core.cell("E14").value == 56221.0 and core.cell("A5").value == "Deck design"   # rows 5-6 gone, a copy of row 4 at 6, the sum follows
assert [(c.ref, c.text, [x.text for x in c.replies]) for c in core.comments if c.kind == "thread"] == [("C3", "Which source?", ["The ledger."])]   # add_thread, reply
assert core.cell("A6").value == "Survey of the river bank" and core.cell("E6").formula == "C6*D6"          # copy_rows: a copy with its formula moved
row = open_ledger("ledger-row.xlsx")
assert row.values("A11:H12")[1][:4] == ["Bridge lighting", "Build", 2.0, 1200.0] and row.cell("E12").formula == "C12*D12" and row.cell("E12").value == 2400.0
assert row.cell("G12").value == "044" and row.cell("F12").text == "2026-07-03" and row.cell("A11").value == "Site cleanup"      # the last line stays
assert row.cell("E12").style.number_format == row.cell("E11").style.number_format == "#,##0.00"      # the formats of the row copied
assert [(v.range, v.type) for v in row.validations] == [("H4:H12", "list")]                         # the rules cover the copy
assert [c.range for c in row.conditional_formats] == ["E4:E12"]
assert [row.cell(f"I{k}").formula for k in (4, 5, 11, 12)] == ["E4", "I4+E5", "I10+E11", "I11+E12"]  # the running balance follows, below
assert row.cell("I12").value == row.cell("I11").value + 2400.0 == 64047.0
assert (row.cell("C13").formula, row.cell("E13").formula, row.cell("E13").value) == ("SUM(C4:C12)", "SUM(E4:E12)", 64047.0)   # the totals widened
assert {rd.row for rd in row.row_dimensions} == set(range(3, 12))                                     # 0-based rows 4-12 keep 18 points
block = open_ledger("ledger-block.xlsx")
assert [v.range for v in block.validations] == ["H4:H11 H16:H23"] and [c.range for c in block.conditional_formats] == ["E4:E11 E16:E23"]
assert block.cell("E16").formula == "C16*D16" and block.cell("E24").formula == "SUM(E16:E23)" and block.cell("G16").value == "007"
assert block.cell("A15").style.fill.foreground.rgb == "D9E1F2" and block.cell("F16").text == "2026-02-06"
assert sorted((rd.row, rd.height) for rd in block.row_dimensions if rd.row > 12) == [(k, 18.0) for k in range(15, 23)]
assert block.cell("E26").formula == 'SUMIFS(E16:E23,B16:B23,"Build")' and block.cell("E26").value == 13846.0
compact = [json.loads(line.strip().rstrip(",")) for line in (r / "_block04.log").read_text().splitlines() if line.strip().startswith('{"ref"')]
assert [c["ref"] for c in compact][:3] == ["A3", "B3", "C3"] and compact[0]["style"] == {
    "bold": True, "border": "thin", "fill": "D9E1F2", "font_name": "Calibri", "font_size": 11.0}   # one cell per line, the style flat
assert all(None not in c.values() and None not in c["style"].values() for c in compact)              # no null keys
log = (r / "_block05.log").read_text()
assert "A3 General {'bold': True, 'border': 'thin', 'fill': 'D9E1F2', 'font_name': 'Calibri', 'font_size': 11.0}" in log
assert "D4 #,##0.00 {'font_name': 'Calibri', 'font_size': 11.0, 'number_format': '#,##0.00'}" in log
assert open_ledger("ledger.xlsx").cell("C4").value == 3.0 and not (r / "ledger.new.xlsx").exists()   # replaced in place
assert (r / "look" / "ledger.new_page1.png").read_bytes()[:4] == b"\x89PNG"
# the core calls of the docx SKILL.md and its recipes (references/recipes.md), run in a folder of their own
q = WORK / "docx-skill"
body_texts = lambda name: [t.text for t in oxoffice.docx.Document.open(q / name).paragraphs]
core = oxoffice.docx.Document.open(q / "core.docx")
assert core.paragraphs[-1].text == "Done." and [c.text for c in core.comments] == ["Which reference?", "Checked."] and core.comments[0].resolved
assert "Issue C, for review" in body_texts("edited.docx") and "Issue B, for review" not in body_texts("edited.docx")
for name in ("replaced.docx", "replaced-py.docx"):
    lines = body_texts(name)
    assert "Issue C, for review" in lines and any("two points lower" in t for t in lines) and not any("three points lower" in t for t in lines), name
assert (q / "look" / "edited_page1.png").read_bytes()[:4] == b"\x89PNG" and (q / "look-new" / "report.new_page1.png").exists()
assert not (q / "report.new.docx").exists()                                                   # replaced in place
assert any("two points lower" in t for t in body_texts("report.docx")) and not any("three points lower" in t for t in body_texts("report.docx"))
# the core calls of the pptx SKILL.md and its recipes (references/recipes.md), run in a folder of their own
k = WORK / "pptx-skill"
slide_texts = lambda name: "\n".join(sh.text_frame.text for s in pptx.Presentation(k / name).slides for sh in s.shapes if sh.has_text_frame)
assert "9 April 2025" in slide_texts("dated.pptx") and "EUR 236,000" in slide_texts("core.pptx")
assert [(c.text, [x.text for x in c.replies]) for c in oxoffice.pptx.Presentation(k / "core.pptx").slides[1].comments] == [("Source?", ["Framework rates."])]   # the core calls' comment and its reply
assert "eight weeks" in slide_texts("pass.pptx") and (k / "pass-slide4.png").read_bytes()[:4] == b"\x89PNG"
blank = pptx.Presentation(k / "blank.pptx").slides
assert len(blank) == len(pptx.Presentation(k / "core.pptx").slides) + 1 and len(blank[len(blank) - 1].shapes) == 0
cards = pptx.Presentation(k / "cards.pptx").slides
assert [sh.text_frame.text for sh in cards[3].shapes if sh.name == "Card"] == ["Option A", "Option B"]
assert [sh.text_frame.text for sh in cards[2].shapes if sh.name == "Card"] == ["Option A"]
assert not (k / "deck.new.pptx").exists() and "14 mm" in slide_texts("deck.pptx")                  # replaced in place
assert (k / "look" / "dated_slide1.png").exists() and (k / "look" / "deck.new_slide3.png").exists()
print("every example output as described")
