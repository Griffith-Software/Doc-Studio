# Doc Studio and Word: Hands-On Comparison

Compared on 2026-12-10 on the owner's PC: Microsoft Word for Windows (desktop app, version 16.0, build
16.0.17932.21140) and Doc Studio 1.2.0 (the build installed for testing, not yet released). Word for the web was
not tried; only the desktop app is installed.

The project was the owner's own kind of document: printable worksheets for a child. Three real files were used,
always as copies:

- **Kids Writing Practice Lines.docx**: one page of handwriting lines, made as a 24-row table whose borders draw
  the lines (solid top and bottom lines, a dashed middle line), in 0.2" × 0.3" margins.
- **Kids Writing - Sentence Practice.docx**: the same lines with the sentence as a picture floating over
  the first line.
- **Learning Day Worksheets.docx**: 11 pages of reading, writing and math worksheets: 18 tables, 79
  pictures (traced words, shapes, faces), thick-bordered boxes, grey answer boxes, a shaded "For the grown-up" box.

## 1. Viewing the Same Files

| File | Word | Doc Studio |
|---|---|---|
| Practice Lines | 1 page | Same: 1 page, same lines, dashed middles |
| Sentence practice | 1 page, sentence on the first line | **2 pages**: the floating sentence picture is drawn after the table, on a page of its own |
| Learning Day worksheets | 11 pages | **15 pages**: every page's content is right, but spacing is taller, so content spills: page 1's "For the grown-up" box, page 5's drawing box and the last line of "Writing 2" each end up alone on an extra page |

Why the Learning Day worksheets grow: Word uses two things docx-preview (the renderer Doc Studio uses) ignores:

- **Exact row heights.** The page 1 checklist is one table whose rows alternate between 0.54" rows and thin
  spacer rows with an *exact* height. A web page never makes a row shorter than its text, so each spacer row
  becomes a full line tall.
- **The font size of empty paragraphs.** Word sizes an empty paragraph by its paragraph mark (this file uses 1 pt
  and 2 pt spacer lines). docx-preview ignores that size, so every spacer line is 12 pt tall.

Other viewing differences:

- (Corrected: an earlier draft said small-gap dashed borders show as solid lines. The lines in question were double
  lines, set by mistake through Word's scripting, and Doc Studio drew them correctly.)
- The page thumbnails garble a line or two of large text (pages 4 and 5); the pages themselves are fine.
- Line spacing in the reading pages is slightly taller than Word's (about 10% on the large-print pages).

## 2. Making the Same Sheet in Each

The task: a new handwriting sheet from a blank document (narrow margins, 24 lines with dashed middles, a sentence
on the first line), saved and checked in the other program. Then the faster route: open the owner's lines
template, add a sentence and save as a new file.

### From a Blank Document

| Step | Word | Doc Studio |
|---|---|---|
| New document | Ctrl+N | Home > Document (opens straight in Edit) |
| Margins 0.2" / 0.3" | Layout > Margins > Custom Margins, 4 boxes | Format > Page setup, 4 boxes (no Narrow/Wide presets) |
| 24-row, 1-column table | Insert > Table > Insert Table, type 1 and 24 | The toolbar table button **does nothing** (bug, below). Insert > Table picker goes up to 10 rows, then Tab in the last row 14 times (each Tab redraws the page) |
| Row height | Table Layout > Height: one box for all rows | **Not possible** except dragging each row's border, one row at a time |
| Dashed middle lines | Table Design > pen style dashed, Border Painter, click 12 lines | **Not possible**: borders are solid only (Border Colour, no style or width) |
| Keep it to one page | Set the paragraph after the table to 1 pt (Word adds a blank page otherwise) | Same need; no blank page appeared here |
| Sentence at 28 pt | Font size 28, type | Size 28 before typing, type (works in 1.2.0) |
| Save | Ctrl+S | Ctrl+S |
| Result in the other program | Opens in Doc Studio on 1 page, the same as in Word | Opens in Word on 1 page with 24 rows (plain lines, no dashes) |

Word needed about 25 actions for the finished sheet. In Doc Studio the same sheet can't be finished: no row height
and no dashed lines.

### From the Owner's Template

Both programs: open the lines file, click the first line, pick 28 pt, type the sentence, Save As.

- In Doc Studio, Edit opened scrolled partway down the page instead of at the top.
- The template's rows are an exact 1 pt-font height. Doc Studio shows the 28 pt sentence spilling above the row,
  readable. **Word clips it to a sliver**, so the sheet made in Doc Studio prints differently from what Doc Studio
  showed. (Word users avoid this with a floating picture, which Doc Studio can't place.)

## 3. Comparison

### Features

| | Word | Doc Studio |
|---|---|---|
| Tables | Any size dialog, row height (at least/exact), column width, cell margins, alignment, styles gallery, border styles (dash, dot, double, widths, per side), Border Painter, shading, merge/split, repeat header rows, sort | Picker up to 10 × 10, Tab adds rows, merge/unmerge, cell colour, border colour (solid only), drag borders to resize, right-click menu |
| Pictures | Wrap text, in front of/behind text, drag anywhere, align, rotate, picture styles | Inline only: size, crop, alt text; paste from the clipboard |
| Shapes and text boxes | Shapes, text boxes, WordArt, icons | None (Insert > Drawing makes a picture) |
| Floating content in existing files | Shown where it was placed | Shown after the paragraph it's anchored to |
| Page setup | Presets (Normal, Narrow, Wide…), custom, gutters, sections | Custom only; size, orientation, margins, columns, page colour |
| Printing | Print preview beside the settings | Windows print dialog; it says "This app doesn't support print preview" |
| Templates | Template gallery, save as template | None; open a file and Save As |
| Fonts | Every installed font in the list | 13 fonts in the list |
| Other | Styles pane, track changes, references, mail merge | Comments, suggestions, footnotes, table of contents, equations, version history, convert to any format, PDF tools, OCR, phone transfer, all in the same app |

### How They Work

Word keeps every table setting in two ribbon tabs (Table Design, Table Layout) that appear when the cursor is in
a table. Doc Studio spreads table commands across the right-click menu, Format > Table and the toolbar, and has
no place for row height, column width or border style. Word applies table formatting to a selection of rows in one
step; Doc Studio redraws the whole page after each table change (about a second each).

### Limits

| | Word | Doc Studio |
|---|---|---|
| Cost and account | Paid (Microsoft 365 subscription or an Office licence); signed in | Free, no account |
| Internet | Not needed for editing; some features (designer, cloud) need it | Not needed (dictionary lookups only) |
| File types | .docx, .doc, .rtf, .odt, .pdf (opens as editable), templates | .docx, .doc, .rtf, .odt, plus spreadsheets, slides, PDF, Markdown, pictures in the same app |
| Table size | No practical limit | Picker 10 × 10 (more rows with Tab or Insert Row) |

### Layout

Word: ribbon with tabs, contextual tabs for tables and pictures, status bar with page count and zoom, rulers on
request. Doc Studio: two toolbar rows (main tools, then the menu bar and the rest), thumbnails on the right, the
sidebar on the left (Home, tools). Doc Studio's thumbnails stayed blank while the table was built (they update
on the next View).

### Usability

- Word: about 25 actions for the sheet. Dialogs show their values and have presets.
- Doc Studio: the toolbar table button silently does nothing; the Insert menu lists both "Table…" and "Insert
  table", and both "Comment…" and "Add comment"; some menu items and dialog titles aren't in title case ("Page
  setup", "Insert table", "Borders and shading").

### What Doc Studio Already Does Better (Keep)

- Free, no account, nothing leaves the PC.
- One app for documents, spreadsheets, slides, PDFs and Markdown, with View and Edit looking the same.
- Opening a file shows it read-only first, so a worksheet can't be changed by accident.
- Tab in the last row adds a row, right-click table menu and picture paste work as in Word.
- Choosing the size before typing works, and the colour buttons are one click.
- Convert, PDF export, merge, OCR and the phone transfer are built in.
- Version history and recovery of unsaved work.

## 4. Changes to Make Doc Studio a Real Alternative

All 17 were worked on in 1.2.0 (2026-12-10; number 12 only in part, see the table), with tests in `tests/word-layout-test.js`.

Most important first.

| # | Change | Priority | Size | In 1.2.0 |
|---|---|---|---|---|
| 1 | Fix the toolbar table button: it ignores the rows and columns picked, so nothing is inserted | Must-have | Small | Done: the button inserts the table picked |
| 2 | Exact row heights and the size of empty paragraphs (paragraph marks), in View and Edit, so pages match Word's page count (Learning Day worksheets: 15 pages instead of 11) | Must-have | Medium | Done: the Learning Day worksheets's worksheet is 11 pages, as in Word |
| 3 | Floating pictures, text boxes and shapes in existing files, shown where Word puts them (wrap, in front of/behind text, page or paragraph position) | Must-have | Large | Done: floating pictures placed on the page; shapes and text boxes drawn (View and Edit) |
| 4 | Table Properties: row height (at least or exactly), column width, cell margins and vertical alignment for the selected rows or cells | Must-have | Medium | Done: Table Properties (right-click, Format > Table) |
| 5 | Border styles: dashed, dotted, double, small-gap dash; widths; per side (top, bottom, inside lines) for cells, rows and the table; draw small-gap dashes in View | Must-have | Medium | Done: Table Borders (style, width, colour, lines) |
| 6 | Insert Table with any number of rows and columns (a dialog, like Word's, besides the 10 × 10 picker) | Must-have | Small | Done: Insert Table… under the picker |
| 7 | What Edit shows must match print: clip text in exact-height rows as Word does | Must-have | Small | Done: exact rows cut off their text, as Word prints it |
| 8 | Print preview before printing (the print dialog has none) | Must-have | Medium | Done: Print shows a preview first |
| 9 | Pictures: wrap text and in front of text, drag to place | Nice-to-have | Large (with 3) | Done: Wrap Text in Picture or Shape Options; drag a floating one |
| 10 | Margin presets (Normal, Narrow, Moderate, Wide) in Page setup | Nice-to-have | Small | Done: Normal, Narrow, Moderate, Wide |
| 11 | Edit opens at the same place as View, not scrolled down | Nice-to-have | Small | Done: View and Edit keep the place |
| 12 | Thumbnails update while editing; fix the garbled lines in thumbnails | Nice-to-have | Small | Partly: thumbnails follow edits. The garbled lines are pictures of text (the worksheet's sentences are pictures) shrunk to thumbnail size; not changed |
| 13 | Insert menu: remove the duplicate items, and title case for menu items and dialog titles | Nice-to-have | Small | Done: duplicates gone; title case in menus and dialogs |
| 14 | Simple shapes (line, box, circle) for worksheets | Nice-to-have | Large | Done: Insert > Shape… and Text Box… |
| 15 | Templates: New From Template and Save as Template | Nice-to-have | Medium | Done: Save as Template, New From Template |
| 16 | All installed fonts in the font list | Nice-to-have | Small | Done: every installed font after the common ones |
| 17 | Line spacing on large-print pages about 10% taller than Word's | Nice-to-have | Small | Done: the app's 1.45 spacing no longer leaks into Word pages |

## 5. Word's Own Templates

Checked on 2026-12-10: five free templates from Word's template gallery (File > New), saved as copies and opened in
both. Word's pages were taken from Word's own PDF of each file; Doc Studio's in View and in Edit.

| Template | Before | Now |
|---|---|---|
| Modern resume | Name, contact lines and the timeline text missing (content controls in table cells); text 12 pt instead of 10 pt | Matches Word: cream page, red rounded frame, timeline circles, same line breaks |
| Modern cover letter | Same as the resume | Matches Word |
| Blue spheres cover letter | Photo, round icons and header decoration missing; shapes in Office's colours instead of the file's own; table not indented | Matches Word: header spheres (see-through blends), photo in a circle, icons, indented table |
| Pearlescent business cards | Letter spacing lost; picture backgrounds missing | Matches Word |
| Snapshot calendar | Picture frame and shadow missing | Matches Word, except the picture's slight 3D edge (bevel), which is not drawn |

Saving after an edit keeps each file as it was apart from the edit (content controls, styles and letter spacing
are untouched; the changes above are made only to the copy shown), and Word opens all five saved files without
repairing them. Word's PDF draws pages about 5% larger than Doc Studio at 100%; the layout and line breaks are the
same.

## 6. A Filled-In Business Plan

Checked on 2026-12-10: Word's "Home business plan" template (File > New), filled in through Word with a made-up
bakery (company details, start-up costs table, 12-month profit and loss tables, SWOT table and chart), then compared
page by page with Word's own PDF of the file, in View.

| | Before | Now |
|---|---|---|
| Pages | 22 (4 blank) | 20, each section on the same page as in Word |
| Headers and footers | Only on the cover and the landscape pages; page numbers were the ones saved in the file | On every page, with the right number |
| Table of contents | Page numbers right after each entry, entries underlined | Page numbers lined up on the right, as in Word |
| Fonts (Avenir Next LT Pro, not installed) | Times New Roman | A similar sans-serif with Avenir Next's line height and width |
| Tables | Text 11 pt instead of 9 pt; a long table moved whole to a new page | Same sizes as Word; long tables continue across pages |
| SWOT chart | Missing (blank space) | Drawn: doughnut, colours, percentages and legend |
| Cover | Grey band missing; footer shown over it | As Word |
| Photo beside the table of contents | Shifted right | As Word |

Still different: lines can break a word earlier or later than Word's where the stand-in font's letters differ from
Avenir Next's, and the footers read "Sand + Polish Contractors" because the template's footers weren't changed when
it was filled in. Edit had none of these fixes at first: it showed this file as 25 pages, with some tables running past the bottom of
the page and headers missing on some pages. It now shows the same 20 pages as View and Word, with each page's header,
footer and number, the table of contents lined up, and long tables carrying on across pages with their heading rows
repeated (the rows added for that are not saved). Tests: `tests/word-pages-test.js`.
