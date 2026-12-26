# Slide decks and Office files

## Slide decks

For a presentation, write a Markdown file named `*.slides.md` (`index.slides.md` in a folder). The server renders real slides: 16:9, text sized to the slide, page turning by keys, swipe and buttons, an overview grid, speaker notes, full screen and print to PDF, light and dark. Do not render slides to images or hand-build a slide viewer in HTML; the text would not be selectable, searchable or diffable.

- One slide per line of `---` (inside fenced code it stays code). Speaker notes go after a `???` line, up to the next `---`.
- Layouts follow the content: slide 1 is the cover when it opens with a `#` heading, a slide with only headings is a section divider, anything else is title plus body. `|||` lines split the body into columns under the slide title. Name one with `<!-- layout: cover|section|center|default -->` on the slide.
- Everything Markdown pages support works on slides: highlighted code, tables, ```` ```mermaid ```` diagrams (they fill the room left on the slide), images as published files.
- Keep a slide to a title plus about six lines. Text shrinks to fit down to 55%; a slide still too full lands in `node "$A" errors` as 「第 N 頁內容太多」, so split it.
- Link to one slide with `#<number>` on the viewer URL.
- The user can edit a deck in the viewer (「編輯」, saved as a new version labelled 瀏覽器編輯) when it declares no capabilities. Before revising a deck, `checkout` it so you work from their edits, not your local copy.
- `node "$A" export <id> [--out file.pptx]` saves the deck as PowerPoint (text stays editable; layout close to the web deck, not identical; diagrams are SVG, which PowerPoint 2019 and Microsoft 365 show; Keynote, macOS preview and Google Slides show a broken-picture placeholder instead). Readers get the same from the 「PPTX」 button and print to PDF from the deck's 「PDF」 button.

## PowerPoint, Word and Excel files

When the user already has the file (a company template, a deck someone sent, a report, a spreadsheet), publish it as it is: `node "$A" publish deck.pptx` (or `.docx`, `.xlsx`). The server draws it from the file's own masters, layouts, styles, theme, fonts and backgrounds, so any template keeps its look; text stays selectable and searchable. Do not convert it to Markdown, images or PDF first.

- `.pptx` shows as a deck at the file's own slide size: paging, overview, speaker notes, full screen and PDF as for Markdown decks; 「PPTX」 downloads the published file unchanged.
- `.docx` shows as one continuous document page (no pagination; header once at the top, footer and footnotes at the end). `.xlsx` shows every visible sheet as a tab with an Excel-like grid; `#sheet-N` on the viewer URL opens sheet N; formulas show the value saved in the file. Both have a download button named after the file's extension (「DOCX」, 「XLSX」, 「XLSM」…) that returns the file unchanged.
- Macro-enabled files, slide shows and templates (`.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`, `.docm`, `.dotx`, `.dotm`, `.xlsm`, `.xltx`, `.xltm`) show the same way; their macros never run. The old binary formats (`.ppt`, `.doc`, `.xls`) and password-protected files publish, but their page only says they cannot be opened here and offers the download; to view one, save it as `.pptx`/`.docx`/`.xlsx` without a password and publish that.
- Shapes, tables, pictures and charts (bar, column, line, area, pie, doughnut, scatter, radar, bubble and combinations of them) draw in all three formats. Excel sparklines (line, column, win/loss) draw in their cells. What a browser cannot draw (EMF/WMF/TIFF pictures, video, OLE objects, SmartArt in Word and Excel, the newer Excel chart types such as waterfall or treemap) shows as a labelled box; a missing or externally linked picture says so. Very large sheets show their first 2000 rows × 200 columns and say so; every sheet of a workbook shows at least its first 200 rows.
- Fonts come from the reader's device: a font it lacks (Calibri, 微軟正黑體 on a Mac) is replaced by a similar one, so line breaks can differ slightly from Office.
- To change one, edit it in Office and publish the file again (same URL, new version). A server configured with self-hosted ONLYOFFICE also offers 「編輯」 for the latest capability-free `.pptx`: edits save as new versions, and a conflict offers the edited file for download rather than overwriting. Other Office formats remain read-only. `node "$A" read <id> --out FILE` saves the published file.
- An Office file may be up to 64 MB (other files 16 MB; one publish at most 64 MB and 511 files; assets and uploads 15 MB). An Office file that unpacks past 256 MB or 20,000 parts still publishes, but its page says it is too large to show.
