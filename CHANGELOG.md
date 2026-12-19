# Changelog

All notable changes to Doc Studio by Griffith Software. Versions before 1.0.1 were not released publicly (1.0.0 was
withdrawn before anyone downloaded it; its notes are included below).

## 1.2.1 - unreleased

### Changed

- Print opens one Print box: the preview, with the printer, copies, orientation, pages, colour, paper size and
  two-sided printing beside it. Print sends the pages straight to the printer; More Settings… opens Windows' print
  dialog for anything else. (Windows' own dialog can't show a preview of the pages for Doc Studio.) The printer and
  settings you choose are remembered.
- Markdown is scaled to fit the paper when you print it or export it as a PDF: wide tables and code stay inside
  half-inch borders, a table that fits on one page isn't split over two, and every page uses the same text size.
  Export as PDF uses the paper size chosen in the Print box, or this PC's usual one.

### Fixed

- Printing a Word document no longer adds an extra sheet after every page (a 14-page document printed on 28
  sheets). Word pages now print one per sheet at the document's own page size, in Print and in Export as PDF.
- Printing in the dark theme no longer prints a dark frame in the page margins.
- Save as Template works when the document is open in View (it stopped with an error before).

## 1.2.0 - 2026-12-10

### Added

- Word tables in Edit: Tab and Shift+Tab move between cells, and Tab in the last cell adds a row. Drag across cells
  to select them and change their font, size, bold or colour together. Right-click in a table for inserting and
  deleting rows and columns, Merge Cells, Unmerge Cells, Cell Colour and Border Colour (also in Format > Table).
  Drag a column or row border to resize it.
- Tables paste as tables (copied in Doc Studio, Word, Excel or a web page), keeping bold, colours and cell colours
  where the copy includes them.
- Ctrl+V pastes a picture from the clipboard, such as a screenshot.
- Text and highlight colour buttons: one click applies the current colour; the arrow opens a palette of simple
  colours, with More Colours.
- Insert > Header and Insert > Footer take you into the header or footer, with a Header & Footer bar: Page
  Numbers, Different First Page, and Close Header and Footer.
- Help > Search the Menus (Alt+/) opens a search box over every command, and everyday words find commands
  ("margins" finds Page setup, "merge" finds Merge Cells).
- Table Properties (right-click in a table, or Format > Table): row height (at least, or exactly), column width,
  cell margins and where text sits in the cell.
- Table borders: solid, dashed, small dashes, dotted or double, in widths from ¼ to 4½ pt and any colour, on all
  lines, the outside, the inside, or one side (such as a dashed middle line on handwriting practice sheets).
- Insert Table… (at the bottom of the table picker) makes a table of any size, not only up to 10 × 10.
- Shapes and text boxes: Insert > Shape… (rectangle, rounded rectangle, oval, line, arrow, block arrow, triangle,
  star) and Insert > Text Box…, with fill and outline colours and text inside. They are saved as Word shapes.
- Pictures and shapes can be in line with the text, have text wrap around them, sit on their own lines, or float in
  front of or behind the text (Picture or Shape Options). Drag a floating one to move it.
- Print shows a preview of the pages first, with Print… and Save as PDF….
- Page Setup has Word's margin presets: Normal, Narrow, Moderate and Wide.
- Templates: File > Save as Template keeps a document as a template; File > New > From Template (also on Home under
  More Types) starts a new document from one of them, or from any .dotx or .docx file.
- The font list includes every font installed on the PC, after the common ones.

### Changed

- The font size or font picked with nothing selected applies to what you type next, and a size, font or colour
  picked for selected text applies to all of it, even text that had its own size (such as text from a table).
- Enter on an empty list item ends the list, and Backspace at the start of an item removes its number or bullet
  first, as in Word.
- The top search box says it searches documents and commands.
- Menu items, dialog titles and their labels are in title case, and the Insert menu no longer lists the same command
  twice (such as Table… and Insert table).
- Switching between View and Edit keeps your place in the document instead of jumping down the page.
- The page thumbnails follow your edits while you work.

### Fixed

- Word documents open closer to Word: list text lines up at the list's indent after the number or letter, list
  items have no extra space between them when Word's "Don't add space between paragraphs of the same style" is on,
  table cells have Word's inner padding, and single, 1.5 and double line spacing use the font's own line height
  (lines were too close together, so pages also broke in different places).
- Printing showed nothing with some printers (such as network printers using Windows' own driver), because they
  don't report a paper size. Doc Studio now gives one (Letter or A4, by country), and says so if printing fails.
- Pasting a table turned every cell into its own line.
- Word documents now have the same number of pages as in Word: rows with an exact height are exactly that tall (text
  that doesn't fit is cut off, as Word prints it), and spacer lines as small as 1 pt stay that small. A worksheet
  that is 11 pages in Word showed as 15.
- Pictures that float in front of or behind the text are placed where Word puts them on the page; one could end up
  on a page of its own. Shapes and text boxes in Word files are shown (they were missing, or shown only from the
  older copy some files carry).
- Word documents in View, checked against a 20-page business plan made from Word's own template, now show the same
  pages as Word:
  - Every page has its header and footer, with the right page number. Sections without their own header or footer
    use the previous section's, a section's first page can have its own, and page numbering can restart or use
    Roman numerals or letters, as in Word. The page count field shows the number of pages.
  - Tab stops come from the paragraph's style as well as the paragraph, so tables of contents and footers line up
    their page numbers on the right, with dot leaders where the file has them. Table of contents entries show in
    the contents style, not as underlined links.
  - Long tables continue on the next page instead of moving whole to a new page, repeating their heading rows.
    Empty lines left over at the bottom of a page no longer make a blank page.
  - Text in a table cell takes its size and colour from its paragraph style before the table's style, as in Word
    (table text could be too large and headings too small).
  - Empty lines are a full line tall, as in Word.
  - Fonts Office downloads when needed (such as Aptos and Avenir Next LT Pro) are shown in a similar installed font
    (sans-serif, serif or fixed width) with the missing font's line height and width, so lines and pages break
    where Word's do. The measurements come from Office's own font cache when it is on the PC.
  - Pie, doughnut, bar, column, line and area charts are drawn, from the values Word saved with the chart.
  - A cropped picture shows the part Word shows (it was shifted when more was cut from one side than the other).
  - Headers and footers sit at the section's own distance from the page edge, and under pictures that are behind
    the text, as in Word.
- Edit shows Word documents with the same pages as View: each page's header and footer (as Word picks them, with the
  page's own number), tab stops from the paragraph's style, long tables carrying on to the next page between rows
  with their heading rows repeated, and no blank pages from empty lines at the end of a section or a line holding
  only a page break. The 20-page business plan showed as 25 pages in Edit. Only the document's own text and rows are
  saved; what the layout adds isn't.
- Text in Word documents without a line spacing of its own was spaced at 1.45 lines (the app's own spacing) instead
  of single.
- The Insert Table button on the toolbar did nothing.
- Word's own templates (a resume, two cover letters, business cards and a photo calendar, tried from Word's
  template gallery) now look as they do in Word, in View and Edit:
  - Text in content controls inside tables (the boxes templates use for "[Your Name]" and similar) was missing.
  - Shapes use the document's own theme colours, see-through and lighter or darker shades, colour blends (straight
    and round), picture fills (such as a photo cut to a circle), freehand outlines, grouped shapes, rounded corners
    of the right size and flipped shapes.
  - Shapes in headers and footers are drawn, behind the page's text, on every page.
  - Pictures keep their frame and shadow, also when cropped.
  - Letter spacing (such as spaced-out names on business cards) is kept.
  - Text with no style of its own uses the document's Normal style (it was 12 pt instead of, say, 10 pt).
  - Tables indented from the margin are indented.
  - The cursor starts in the first paragraph in Edit, instead of beside a table the document starts with.

## 1.1.0 - 2026-11-02

### Added

- Support This App: a support banner on Home (under the welcome), a Support This App button in About and in Settings, and
  Help > Support This App. Each opens Griffith Software's support address
  (`https://griffith.software/support?app=doc-studio`) in your web browser; nothing is counted or stored.

### Changed

- Spreadsheets open in View: the same grid, read-only (select cells, whole rows and columns, copy, find, switch
  sheets). Edit unlocks it, with the editing toolbar and menus.
- CSV and TSV files open in the spreadsheet grid too (View and Edit), with a Text mode for the raw lines. Saving
  keeps values exactly as written (leading and trailing zeros, such as ZIP codes and 1.50) and the file's line
  endings.
- Word documents in Edit show real pages, the same as View: page-sized sheets with the document's margins, its header
  and footer on every page, and text that moves on to the next page as you type. Word page breaks start a new page
  in Edit as they do in View.
- Copying or cutting spreadsheet cells marks them with a moving dashed border, as in Excel and Google Sheets, until
  you press Esc, start typing in a cell or paste a cut.

### Fixed

- Word documents broke onto a new page too early in View (the page height was read in the wrong unit), leaving
  empty space at the bottom of each page; pages now fill as they should.
- Lines in View were slightly taller than in Edit, so pages could break in different places.

## 1.0.1 - 2026-10-26

First public release. Licensed under Apache License 2.0 with the Commons Clause (source-available: free to use, modify
and share, not to sell).

### Added

- Open, view, edit and save documents (.docx, .doc, .rtf, .odt), spreadsheets (.xlsx, .xls, .xlsb, .ods, .csv),
  presentations (.pptx, .ppt, .odp), PDFs, Markdown, text, web pages, EPUB books, JSON, XML and pictures, keeping
  each file's own formatting. Markdown has Edit, Split and Preview modes.
- Create new Markdown, .docx, .xlsx, .pptx, PDF, .odt, .ods, .odp, .rtf, text, web page, CSV and JSON files from Home,
  the + tab button or File > New.
- Tools: Convert (one file or many), OCR (scan to text, using the text recognition built into Windows), Compare,
  Merge into one PDF, Split a PDF, Compress, Scan (from a scanner connected to the PC), and Phone (send photos and
  files between a phone and the PC over the home network with a QR code).
- Picture editor: crop, rotate, adjust, filters, draw, text, resize, remove background (on this PC), and saving as
  PNG, JPEG, WebP or BMP.
- Split view, pop-out windows, tabs, search across documents and menus, starred and recent files, light and dark
  themes, keyboard shortcuts.
- Version history (a copy at every save, newest 40 per file), backups before a file is first overwritten (newest
  50), and recovery of unsaved work after a crash or power cut (copied every 5 seconds).
- File associations for 35 document types, an "Open with Doc Studio" right-click entry, Settings > Default apps,
  and per-type file icons.
- AI assistants (optional, off until switched on): Claude Code, Claude Desktop, Gemini CLI and OpenAI Codex can use
  Doc Studio through its MCP server. They create new files only and never delete anything.
- Dictionary lookup (Tools > Dictionary, online).

### Changed (release preparation)

- AI assistants are now off until switched on in Settings > AI assistants, and nothing listens for them while they
  are off.
- Converting a document to PDF or pictures no longer loads pictures the document links to on the internet.
- The Dictionary always shows the word and says it is sent to dictionaryapi.dev before looking it up.
- The Phone window explains which firewall choice to make if Windows asks.
- Doc Studio removes its temporary folders when it closes, and no longer changes files in its install folder while
  running.
- Installer: shows the license, offers a desktop shortcut (unticked), and the Installed apps entry shows the name,
  website and support links. Uninstalling asks whether to keep your Doc Studio data (kept unless you choose to
  delete it) and removes the file-type icons and temporary folders Doc Studio made.
- The installer always installs for the current Windows user, with no administrator prompt (the "Anyone who uses
  this computer" choice is gone: file types and icons are registered per user).
- License: Apache License 2.0 with the Commons Clause instead of MIT, with a NOTICE file. LICENSE, NOTICE and
  THIRD_PARTY_NOTICES.md are installed next to Doc Studio.exe.
