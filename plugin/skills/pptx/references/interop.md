# pptx: decks opened elsewhere

What other applications do with a deck oxoffice saved. Edit in place, keep placeholders and layouts, and say in one
line to the user what the application they named will show differently. The check is a recipe (`recipes.md`,
"Before Google Slides").

## Google Slides

Seen on decks opened in Google Slides (upload or import):

- **Comments**: only classic comments (`ppt/comments/comment1.xml`, PowerPoint 2007 to 2019) are shown. oxoffice
  writes modern comments (`ppt/comments/modernComment_*.xml`, PowerPoint 365), which Google Slides does not show:
  put the remarks in the speaker notes, or list them in the reply.
- **EMF and WMF pictures** may not show: give a PNG of them instead (`shape.replace_image(file)` keeps the position,
  size and crop).
- **Equations** (PowerPoint's equation editor) show as their fallback picture, not editable, or not at all when the
  deck has none.
- **Picture effects** (soft edges, glow, reflection, artistic effects) are dropped: the plain picture shows.

## PowerPoint for Mac

It drops embedded fonts when it saves a deck: embed the fonts last (`operations.md`, "Embedded fonts").
