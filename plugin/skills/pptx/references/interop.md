# pptx: decks opened elsewhere

What other applications do with a deck oxoffice saved. Edit in place, keep placeholders and layouts, and say in one
line to the user what the application they named will show differently.

## Google Slides

- **Comments** (seen): only classic comments (`ppt/comments/comment1.xml`, PowerPoint 2007 to 2019) are shown.
  oxoffice writes modern comments (`ppt/comments/modernComment_*.xml`, PowerPoint 365), which Google Slides does not
  show: put the remarks in the speaker notes, or list them in the reply.

To check, not confirmed yet (`ox pptx shapes --json` and the raw XML of the slides show them):

- **EMF and WMF pictures** may not show: a PNG of them instead (`shape.replace_image(file)` keeps the position,
  size and crop).
- **Equations** (PowerPoint's equation editor) may show as their fallback picture, not editable.
- **Picture effects** (soft edges, glow, reflection, artistic effects) may be dropped.

## PowerPoint for Mac

It drops embedded fonts when it saves a deck: embed the fonts last (`operations.md`, "Embedded fonts").
