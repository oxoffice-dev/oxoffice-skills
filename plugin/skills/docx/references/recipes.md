# docx recipes

Two tasks that take more than one call. Every block runs on each push (`tests/README.md`), against the fixture
`report.docx`, which stands for the user's document. Blocks run in order in one folder; the last one replaces
`report.docx`. `ox` and `oxpy` are the shell functions of SKILL.md's Setup.

**Counted replacements.** Each pair declares how many times it must match, and a wrong count writes nothing. `ox docx
count` says where a text occurs (body, headers, notes; comments apart) and so how many to expect.

```bash
ox docx count report.docx "Issue B"                      # body 1, header 1: expect 2
cat > pairs.json <<'JSON'
[
  {"placeholder": "Issue B", "value": "Issue C", "expect": 2},
  {"placeholder": "three points lower", "value": "two points lower", "expect": 1}
]
JSON
ox docx replace report.docx --map pairs.json -o replaced.docx --json     # pairs[].count; exit 1 and no file when a count differs
```

```python
from oxoffice.docx import Document, ReplacementCountError
doc = Document.open("report.docx")
print(doc.replace_all([("Issue B", "Issue C", 2), ("three points lower", "two points lower", 1)]))   # (2, 1)
try:
    doc.replace_all([("Issue C", "Issue D", 5)])         # refused, nothing changed
except ReplacementCountError as error:
    print(error)
doc.save("replaced-py.docx")
```

**Update the user's own document in place**, only when they ask for that file itself: write to a temporary path,
check it, then replace the original. Render the page that holds the change (`ox docx layout --json F` gives the page
of each block).

```python
from oxoffice.docx import Document
doc = Document.open("report.docx")
doc.replace_all([("three points lower", "two points lower", 1)])
doc.save("report.new.docx")
```

```bash
ox docx diff report.docx report.new.docx                 # exactly the paragraphs meant? (text only, not formatting)
ox docx validate report.new.docx
ox docx render report.new.docx -o look-new --pages 1 --dpi 60      # look at the PNG
mv report.new.docx report.docx                           # when all three are right
```
