# pptx recipes

Tasks that take more than one call. Every block runs on each push (`tests/README.md`), against the fixture
`deck.pptx`, which stands for the user's deck. Blocks run in order in one folder; the last one replaces `deck.pptx`.
`ox` and `oxpy` are the shell functions of SKILL.md's Setup.

**Check the fit once per pass.** `text_layout()`, `fit_report()` and every render lay the whole deck out at each
call, pictures included: on a deck of thirty slides with many pictures, a `text_layout()` can take seconds, the
same for one slide as for all. Make every text edit of a pass first, then one `fit_report()` (overflow and the font
scale each frame needs, table cells, layouts and notes too), fix what overflows, and check again once. Call
`text_layout()` only when the line breaks themselves matter, once per pass; render the touched slides in one call.

```python
import oxoffice.pptx
from oxoffice.pptx.util import Pt
prs = oxoffice.pptx.Presentation("deck.pptx")
prs.replace_all([("seven weeks", "eight weeks", 1)])         # every edit of the pass first
over = [f for f in prs.fit_report().frames if f.overflow]    # one layout of the deck, not one per slide
for f in over:
    u = f.update                                             # slide_index (None on a layout, master, notes), shape_id, name
    print(u.owner_part, u.name, f.needed_scale)
    if u.slide_index is not None and u.cell is None:
        frame = next(sh for _, sh in prs.slides[u.slide_index].shapes.walk() if sh.shape_id == u.shape_id).text_frame
        frame.fit_text(max_size=18)                          # or shorten the text, or widen the box
assert not [f for f in prs.fit_report().frames if f.overflow and f.update.slide_index is not None and f.update.cell is None]
pages = prs.render_slides(slides=[3], dpi=80)               # the slides touched, in one call: look at them
open("pass-slide4.png", "wb").write(pages[0])
prs.save("pass.pptx")
```

**A blank slide**: add it on the deck's own `Blank` layout, which has no placeholder; a deck without one takes a
layout's placeholders, removed after.

```python
import oxoffice.pptx
prs = oxoffice.pptx.Presentation("deck.pptx")
blank = next((lay for lay in prs.slide_layouts if lay.name == "Blank"), None)
slide = prs.slides.add_slide(blank or prs.slide_layouts[-1])
while [sh for sh in slide.shapes if sh.is_placeholder]:      # nothing to remove on Blank
    slide.shapes.remove(next(sh for sh in slide.shapes if sh.is_placeholder))
    slide = prs.slides[len(prs.slides) - 1]                  # removing retires the handles: fetch again
assert len(slide.shapes) == 0
prs.save("blank.pptx")
```

**Before Google Slides.** A deck the user will open in Google Slides: list what it shows differently
(`interop.md`), then tell the user in one line, or replace it (a PNG for an EMF picture, the notes for comments).

```python
import re, zipfile
with zipfile.ZipFile("deck.pptx") as z:
    names = z.namelist()
    slides = {n: z.read(n).decode("utf-8") for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)}
found = {
    "EMF or WMF pictures": [n for n in names if n.lower().endswith((".emf", ".wmf"))],
    "modern comments": [n for n in names if "modernComment" in n],
    "equations": [n for n, x in slides.items() if "<a14:m" in x or "<m:oMath" in x],
    "picture effects": [n for n, x in slides.items() if re.search(r"<a:(softEdge|glow|reflection)\b|<a14:imgEffect", x)],
}
print({k: v for k, v in found.items() if v} or "nothing Google Slides shows differently")
```

**Update the user's deck in place**, only when they ask for that file. Each round of corrections opens the last
file saved and changes what the user asked for; rebuilding the whole deck from an earlier version at every round
repeats every step and every layout check. Save to `NAME.new.pptx`, compare, validate, render the touched slides,
look, then replace.

```bash
oxpy - <<'EOF'
import oxoffice.pptx
prs = oxoffice.pptx.Presentation("deck.pptx")
prs.slides[2].try_replace_text("12 mm", "14 mm", expect=1, notes=False)
prs.save("deck.new.pptx")
EOF
ox pptx diff deck.pptx deck.new.pptx
ox pptx validate deck.new.pptx
ox pptx render deck.new.pptx -o look --slide 3 --dpi 80
mv deck.new.pptx deck.pptx
```
