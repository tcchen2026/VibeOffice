# Quire — Web Edition

A Word 2003–style word processor written in plain HTML and vanilla JavaScript (no build step, no
libraries). It reads and writes Office Open XML (`.docx`, `.docm`, `.dotx`, `.dotm`) files.
In the suite's Paper 2016 look (Themes on the Start Center, or Tools ▸ Options ▸ General ▸ Theme) a
ribbon with Word 2016's tabs (Home, Insert, Design, Layout, References, Mailings, Review, View and
the tool tabs) takes the place of the menus and toolbars.

## Using it

Choose **Cast to TV** from **File** or beside **Print Preview** on the Standard toolbar. In the web edition, the dialog explains casting and offers **Download** for the desktop app or **Later** to return to the document.

The desktop app shows the visible document pages or text on a local DLNA MediaRenderer. Scrolling, zooming and editing update the picture six times a second with **Direct stream (MPEG-TS)**. Clear it to use HLS at two pictures per second if your TV cannot play the direct stream. Click the red **Casting to TV Now** bar above the menus in the sending window to reopen the controls. Check **Freeze picture** to keep the current page view on the TV while editing. The bar adds **· Picture frozen** until you clear the checkbox. Choose **Stop casting** to end the session.

Open https://vibeoffice.work/quire/. The app is `public/quire/`; every path below is relative to it.
Everything runs in the browser: there is no back end, no account and no network service behind any
feature. The proofing dictionaries are fetched at run time from `../common/dict/` (shared with Ledger),
so the site is served rather than opened from disk (a `file://` page cannot fetch them; editing still
works, but spelling and the thesaurus stay off). To run it locally, see [testing.md](testing.md).
The metric-compatible fonts (see *Rendering notes*) are served with the site from `public/fonts/`.
Zoom with the slider at the right of the status bar (with the view buttons), View › Zoom or Ctrl+wheel
(docs/suite.md, The status bar). A hyperlink is never opened from the document: Ctrl+click and Open Hyperlink show its address to copy
(docs/suite.md, Hyperlinks); `#bookmark` links go to the bookmark.
A page break (Ctrl+Enter, Insert ▸ Break) ends its paragraph, as in Word 2013 and later: the text after
it starts a paragraph of its own in the same style, so a heading applied on the new page leaves the text
before the break as it was. A document that reaches a state that is saved again, by Undo or Redo, has
no changes to save: closing it asks nothing, and the unsaved version kept for recovery is dropped
(`D.markSaved`, `D.markChanged` for a change Undo does not take back, such as Track Changes, a password or
the layout mode of Tools ▸ Options ▸ Compatibility, which now changes with OK and not while the dialog is open,
so Cancel leaves it; a mode the list does not have, which shows as the first entry, is left as the file has it
unless another is chosen).
A paragraph that leaves its list (Enter on an empty item, Backspace before the first character) says nothing
about numbering afterwards, as in Word, unless its style numbers by itself: only then is "no list"
(`w:numId` 0) written; before, that stayed on the paragraph and on every paragraph typed after it.
The Picture, LettersArt and Header and Footer toolbars float over the page area, as in Word 2003, so the
page stays where it is when they come and go; closing the Header and Footer toolbar leaves the header,
and it comes below the header or footer that is being edited, not over it (docs/suite.md, Toolbars).
A table shows Word's move handle at its top left while the pointer is over it (Print and Web Layout):
a click selects the table, a right-click opens its menu, a drag moves it, making it a floating table
where it is dropped (`w:tblpPr` as Word writes one after a drag: 0.125" from the text, from the margin
and the paragraph there; one undo step; Esc cancels). The square at its bottom right resizes it: the
columns by the width it is given, the rows by the height (each then at least its share, as Word sets
them). Table Properties ▸ Text wrapping does the same (Around) or puts it back in the text (None).
With a whole table selected (its handle, Table ▸ Select ▸ Table), Ctrl+X cuts the table and Backspace
deletes it, while Delete empties its cells, as in Word; with Track Changes on, both empty the cells.
A shape takes text as in Word: right-click ▸ Add Text (Edit Text once it has some), or select it and type,
and the typing goes to the end of its text; a shape's first text is centred both ways, as Word starts it,
and it is saved as a shape with text (`wps:cNvSpPr` without `txBox`, which marks text boxes only; Quire
used to write every shape it had edited as a text box). A click in the empty part of a shape's or text
box's text area puts the caret in its nearest line. The right-click menu of a selected object is Word's:
Add Text, Grouping (Regroup puts back the shapes ungrouped last; Group needs several objects selected,
which Quire doesn't do), Order, Text Wrapping, Set AutoShape Defaults, Caption, Format AutoShape / Picture
/ Text Box, Hyperlink; it opens on the object's handles too. On text it adds Synonyms (the thesaurus' words
for the one at the caret) and New Comment; in a table, Text Direction, AutoFit and Caption. Word's Select
Text with Similar Formatting needs a selection of several separate pieces, which Quire doesn't have.

Blank documents, Start Center templates and the sample use the [UI language’s default font](i18n.md#defaults-for-new-documents)
for headings, body text, placeholders and tables. Templates keep their sizes, emphasis,
spacing and margins. Applying or removing a theme changes colours and keeps your fonts.

Copy or Cut a rectangle of table cells to send just those cells to another document or spreadsheet.
The clipboard includes a formatted table and tab-separated text. To replace existing cells, select
an equally sized rectangle of unmerged cells and paste. Quire keeps the destination widths and
borders. One Undo restores the previous contents. To insert a new table, paste at a text caret.
The Paste button and Edit ▸ Paste read the system clipboard. If the browser blocks access, use Ctrl+V.

Copying a footnote, endnote or comment includes its text and formatting. Paste and Insert ▸ File give the copies their own identifiers, including within the same document. Undo removes the pasted text and its notes together. When an older file has two marks for one note, opening it gives each mark an independent copy of the available text. Word 2016 refused both damaged paste samples and opened both corrected copies with their citations. A scan of 2,867 readable Word packages found 735 footnote and endnote references, four missing footnote bodies in two documents and no repeated references.

In one Insert File sample with two commented endnote references, Word 2016 printed both endnote texts. LibreOffice Writer printed only their numbers. In a comparison copy with the comment markers removed, Writer printed both texts.

Editing punctuation next to a field keeps the field live. With Track Changes off,
deleting a whole result removes its field. Editing part of a result keeps the field
and F9 can recalculate it. To make a lasting change to a cross-reference, edit the
bookmarked text and update the reference.

With Track Changes on, inserting, pasting or deleting a whole field records
its code along with its displayed text. Accepting a deletion or rejecting
an insertion removes the field, so F9 cannot bring its old text back.
F9 leaves pending edits inside a result for review. A newly inserted
caption can still receive its number as part of the insertion.

When you replace text in a bookmark or comment, the range includes the
replacement, even if you select the entire title. Typing beside the range
leaves its boundaries alone. If you replace a larger passage, a range
covering just part of it keeps the surviving text.

F9 keeps comments, bookmarks and formatting on unchanged portions of a
reference. If a bookmark is missing, Quire keeps the saved reference text
and reports how many references could not be refreshed. Check those values
before relying on them. Quire also keeps saved results for instructions it
cannot evaluate, including a condition that embeds another field or picture.

Copying an entire field gives each pasted instance an independent field.
Copying part of its result copies just that text, including any complete
fields within the selection. If the selection includes an entire bookmark
and a direct REF, PAGEREF or NOTEREF to it, the pasted reference follows the
new bookmark. A reference copied alone keeps its original target.

With Track Changes off, moving text within a document by dragging or by
Cut and Paste moves its complete bookmarks and comments. Existing references
follow the move. Pasting again makes a copy, as does holding Ctrl while
dragging the selected text. A Ctrl+click selects a sentence.

To refresh a table of contents, click inside an entry's title and press F9. **Update TOC**
refreshes the tables of contents in the document. Quire reads the heading numbers and
recalculates page numbers after laying out the new entries. The caret follows the entry's
bookmark when earlier headings move it. One Undo restores the previous table.
For selection by style, `\o` uses the [style's outline level](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/68f1577f-0efe-453b-bad9-cfd69f740b30).
The `\u` switch also includes levels set on individual paragraphs.

Quire keeps a saved table when it cannot find matching entries, when the table is locked
or when the result includes content it cannot regenerate, such as pending revisions,
footnotes or chapter sequence fields. If no selected field could be updated, the status
bar says so.

Find and Highlight All follow the revision view. Final hides deletions and Original hides insertions. Replace edits live text and preserves any tracked deletion between matching characters.
To change just the formatting of a match, set the replacement format and leave
**Replace with** empty or enter `^&`. Quire applies the format to the existing
text, keeping fields, index entries and other formatting intact.

File ▸ Print ▸ Selection prints the selected text, including its footnotes and selected portions of table cells. Document showing markup includes the revisions visible in that selection.

Mail merge previews and merged documents advance to the next included recipient at a NEXT field. NEXTIF advances when its comparison succeeds. SKIPIF omits that template copy. Fields beyond the last recipient are empty. In table formulas, a cell containing `20.00%` contributes `0.2`. Word's numeric field picture `0%` appends a percent sign to the result.

## Proofing tools (offline)

| Feature | How it works |
| --- | --- |
| Spelling (as you type and Tools ▸ Spelling and Grammar) | Word lists for English (U.S.) and English (U.K.) in `common/dict/en_US.words` and `common/dict/en_GB.words`: SCOWL's own lists at size 60 (the ones its Hunspell en_US and en_GB-ise dictionaries are made from; `tools/dict.py` rebuilds the British one), ranked by word frequency so suggestions come out in a sensible order. Unknown words get red wavy underlines (CSS Custom Highlight API); right-click for suggestions, Ignore All and Add to Dictionary. Underlines are off when a document opens (and the dictionary is not loaded): click the spelling icon in the status bar to check that document as you type, click again to stop. |
| Grammar | A rule checker for the mistakes Word 2003 flagged most often: repeated words, a/an, capitalisation at sentence start, spacing around punctuation, commonly confused words, simple subject–verb agreement. Green wavy underlines. |
| Thesaurus and Research pane | `common/dict/en.thes`, built from the WordNet-based thesaurus LibreOffice ships (`th_en_US_v2`, MyThes format), with meanings grouped by part of speech, related words, antonyms and a Back history. "Search This Document" finds the word in the open document. |
| Custom dictionary | Tools ▸ Options ▸ Spelling & Grammar; words you add are stored in the browser. |
| Readability statistics | Tools ▸ Options ▸ Spelling & Grammar ▸ Readability Statistics (counts, Flesch Reading Ease, Flesch–Kincaid Grade Level, passive sentences). |

Licences for the word lists are in `public/common/dict/LICENSES.txt`.

## Rendering notes

- Layout follows Word's own rules where they differ from CSS: space before/after collapses to the
  larger of the two (unless the document asks for HTML-style spacing), space before is dropped at the
  top of a page reached by overflow, by "page break before", by a manual page break that ended the
  paragraph before or (Word 2013+ documents) by a section break, a line with "multiple" line spacing only needs its single-spaced height to fit at the bottom
  of a page, and Word 2013+ justified text may squeeze spaces by up to 20% to fit a word on a line.
- Measured in Word 2016's prints of test documents (2026-11-06): an empty paragraph that only holds a section break,
  the next section going on continuously on the same paper, takes no room at all, neither its line (however large its
  mark) nor its spacing, in every compatibility mode; spacing collapses across a continuous section break as between
  any two paragraphs, and the next section starts right below the text (Quire left a pixel). Auto spacing (HTML's)
  stays out from between two paragraphs whose numbering goes on from one to the next, at any level and through
  another numbering of the same list, but not between two lists or where the numbering restarts. Paragraphs with the
  same borders share one box when neither has an indent (they were drawn as separate boxes), and Liberation Sans,
  Serif and Mono, Arimo, Tinos, Cousine, Carlito and Caladea are as tall as the fonts they stand in for. Of the
  2,290 Word-saved corpus files, 2,147 now show Word's stored page count (2,140 before); 9 moved toward it, and one
  with overlapping floating tables, wrong before as well, moved away. A section break's mark (with formatting marks
  shown) is named by how the next section starts, as in Word (it named the section it ends).
- Paragraphs kept with the next one go to the next page together, and a table stays in such a chain when its last
  row keeps with the next paragraph (its first cell's first paragraph does, whatever the other cells say, as Word 2016
  prints it); a chain that starts at the top of a page is laid out from there. Quire ended every chain at a table, so a
  contract whose paragraphs all keep with the next took 181 pages to Word's 177 (180 now).
- When deleting a note changes the numbering, Quire refreshes later references and note bodies
  even if the page breaks stay the same. Undo and Redo also refresh the endnotes.
- A footnote that doesn't fit below its reference goes on to the next page, as Word 2016 prints it: the reference's line
  stays, the note fills the rest of the page (between its paragraphs or inside one) and goes on at the top of the next
  page's notes under a full-width line, and the text after the reference waits for that page; a note whose first
  paragraph keeps its lines together, or with no room for a line, takes its reference's line along. Quire moved the
  reference to the next page whenever its note didn't fit whole, and let a note longer than a page run off it. The line
  above the notes is the file's own separator paragraph, so it takes Word's room (Quire's was 7 pt shorter); two
  corpus files now show Word 2016's page count (stress008, stress018). A note referenced in a table cell goes to the
  page's notes as well, and on to the next page from its row as from a paragraph (Quire left such notes out, and let a
  table run into the notes above it: POI's form_footnotes.docx now has Word's 3 pages).
- A gutter at the top of the page (Page Setup's Gutter position: Top, `w:gutterAtTop`) adds to the top margin, as in
  Word (Quire added it on the left and Page Setup showed Left), and Strict files' "auto" line spacing given as a
  measure (`w:line="12.95pt"`, 259 twips) is read as lines (Quire read 12.95 twips, so the SDK's Strict01.docx had its
  lines on top of each other: 8 pages to Word 2016's 13; Quire 13 now).
- Single line spacing is as tall as Word 2016 prints it: a little more than the fonts' metrics give (Times New Roman
  and Arial 1.1502 times the font size, Calibri 1.2209, Cambria 1.1727, Courier New 1.1331, measured at 10 to 12 pt),
  and the browser's line, which it cuts down to a 64th of a pixel, comes to the nearest 64th (R.lhNum): 12 pt Times
  New Roman lines are 13.80 pt apart, not 13.78, which over a page decides whether a last line or a footnote's fits.
- A font this computer lacks and the suite has no stand-in for is drawn with the font table's alternate name (`w:altName`), else
  a face of its kind (Times New Roman for `w:family="roman"`, Courier New for fixed pitch), as Word substitutes, not
  Arial (POI's bug59058.docx now shows Word's 52 pages).
- Word 2010's text effects on text are drawn (`w14:textFill`, `textOutline`, `shadow`, `glow`): a solid fill with its
  transparency (w14's alpha is a transparency, not DrawingML's opacity), a gradient through the letters, the outline
  (behind the letters, a double or triple one as one thin line), shadow and glow; they are saved as they came, and a
  colour set here replaces the fill, as in Word. Quire drew such text in its plain colour (a library calendar's cover
  title, orange with a shadow in Word, was black). A reflection and 3-D effects are not drawn.
- Charts are read and drawn as Lectern and Ledger draw them (`common/chart-read.js`, `chart-draw.js`): their own colours
  and markers, secondary axes (a deleted one leaves its series on the primary scale, as Word plots them), fixed axis
  bounds, blanks as gaps, data labels in their number formats (11%, not 0.112676), 3-D, exploded pies, radar and
  bubble charts, a chart area without formatting white with a grey border as in Word, and the categories of the axis
  the series stand on. All 127 charts of the 74 corpus documents that have them are read so; three documents printed
  by Word 2016 agree in their scales, series, markers, labels and borders.
  The chart datasheet accepts a rectangular paste of tab-separated cells. If the
  range does not fit or a numeric cell contains invalid text, the entire paste
  is declined and the existing data stays in place.
  Scatter and bubble charts keep each series' X values when you edit the title,
  formatting or Y values. Editing a column heading changes that X value for
  series that share the header. Doughnut charts show and save one ring per
  series, starting with the innermost ring.
  Insert ▸ Chart opens the datasheet on sample data and the chart arrives with OK, as
  one undo step; Cancel leaves the document alone. Edit Chart changes a chart's data,
  type, title, legend and colours. (Until 2026-12-18 OK discarded every change, so a
  chart in Quire could only ever hold the sample data.) A chart that came from a file
  travels unchanged, with its workbook and style parts, until it is edited here; from
  then on it is written from the model by the writer Lectern uses
  (`common/chart-write.js`), keeping its type, colours, labels, axis settings, axis
  titles (their text, size, weight, colour and direction; they were dropped until
  2026-12-18, `tests/chart-write.test.mjs`) and gap
  width, and the save says that its other chart-specific formatting was replaced.
  Word 2016 opened a document with seven charts made here (column, line, pie, scatter,
  100 % stacked bar, radar, bubble) and six corpus documents whose first chart was
  edited here, none with a repair prompt, and printed the new titles and values; and
  three more whose charts have axis titles, with the titles where they were.
  Against Quire's writer before, a chart made here differs in five ways, each as
  Lectern has written it for PowerPoint: data labels have no box of their own, the
  text properties name Arial (the font the chart is drawn in here), markers carry
  their fill and outline, an area or scatter chart's value axis crosses at the
  categories (`midCat`), and a scatter chart whose categories are not numbers takes
  1, 2, 3… for x, where every point had x = 0.
- Drawings take the room Word gives them, measured in Word 2016's prints of documents made for the purpose
  (2026-11-07; `tests/quire/drawn-as-word.test.mjs`): the room an object keeps for its effects (`wp:effectExtent`: a
  shadow, a glow, a turned picture's corners) is a margin around it in its line and adds to a floating object's
  distance from the text; a picture in line with text wider than its line sticks out past the right edge on its one
  line (Quire gave it a second, empty line); a text box that fits its text is fitted again on opening, shrunk as well
  as grown (a box saved 200 pt tall around two lines is 34.5 pt); a line with nothing on it but anchors goes below an
  object text can't go beside, as any line; floating objects stack by every step of their z-order (Word's VML
  z-index counts by one); a float placed from its paragraph stands by the paragraph where it ends up, in a cell
  centred vertically while its content was still short as on a page aligned to the middle (Quire left it where the
  paragraph first stood, and a cell laid out twice drew its floats twice: fdo77887.docx's logo). VML freeforms and polylines are drawn from their paths and points (they were rectangles),
  each SmartArt diagram from its own drawing part (a document with several drew the first each time) with its
  text's bullets, a WMF whose header has empty bounds to its window, and percentage shading as that share of the
  pattern colour over the fill (pct25 auto on auto is light grey; Quire drew it dark grey with white text). STYLEREF
  finds a style by the name Word shows with its aliases ("Product Head,ph") or by one alias, and the first paragraph
  in that style on the page gives its text even when it is empty, as Word prints it. A `v:rect` with a textpath is
  the text box it holds (Word draws no WordArt for it), and "Don't use HTML paragraph auto spacing" adds space after
  and space before together only up to compatibility mode 14: in mode 15 Word 2016 takes the larger even so (Quire
  added them, and LibreOffice's tdf145716_nonHTMLspacing.docx ran to a second page). Measured with
  `tools/quire-pictures.mjs` against Word 2016's PDFs of 320 Word-made corpus documents (374 pages): the summed
  difference of the pages went from 1011 to 888; the SmartArt document from 27.7 to 1.9, a table shaded pct25 from
  40.4 to 4.5, the VML stars from 43.8 to 5.3; three pages moved away from Word's by more than 1 (a picture whose
  line was already lower than Word's moved 1.5 pt further, by its effects' room).
- A table style comes between the document defaults and the paragraph style, the Normal style included: what Normal
  sets itself (size, colour, spacing, line spacing, shading) wins over the table style in Word 2016's prints in every
  compatibility mode, with overrideTableStyleFontSizeAndJustification on or off, and a toggle Normal turns off (b=0)
  leaves the table style's bold on (`tests/quire/table-style-precedence.test.mjs`). Below mode 15, unless that setting
  is on, Normal's own "left" gives way to the table style's justification ([MS-DOCX]); its rule for 11 and 12 pt
  sizes Word 2016 follows only in part (Normal's 12 pt gave way over 8 pt defaults and held over 11 pt ones), so
  Normal's size is kept. Quire let the table style override all of Normal's own settings (LibreOffice's
  tdf90906_colAutoB.docx lost its 12 pt text and red shading in the cells). Of the 2,289 Word-saved corpus files,
  2,146 show Word's stored page count (2,145 before); one moved away (tdf81100.docx: its rows now as tall as Word's,
  a tall row Word splits across the page goes whole to the next).
- More of Word's own habits: a right or centred tab stop placed beyond the right indent lets the page
  number of a table of contents run out to it; superscripts and footnote references do not push their
  line down; table rows are as tall as Word makes them even though the browser draws hairline borders a
  whole pixel wide; East Asian documents with a line grid snap their lines to it (below); a "next column"
  section break in a one-column layout starts a new page; "page break before" on the first paragraph
  of a table breaks before the table; after a manual page break, space before follows Word 2016's prints of the four places a break
  can stand, in Word 2007, 2010 and 2013 layout (`tests/quire/page-breaks.test.mjs`): a paragraph that
  starts the new page has none in any of them, whether the break ended the paragraph before or had one
  to itself (Quire kept it in the two older layouts, the layout of its own new documents, so a heading
  after a page break stood lower than in Word); a paragraph that begins with the break has it above its
  text on the new page in the older layouts (Quire had it above the break) and none in Word 2013's
  (24 documents with such breaks as Quire saved them, among them the test's four forms in the three
  layouts, open in Word 2016 without repair; of the 2,289 Word-saved corpus files, one changes its page
  count, from 7 to Word's 6, and 2,146 show Word's stored count, 2,145 before); a page laid out again by itself
  after an edit starts as it did when the whole document was laid out (the pages before it say how it was reached):
  typing on a page that the text had run over to, or that a page break had started, brought its first paragraph's
  space before back, and the page's text jumped down by that much until the next full layout;
  Word 2010+ documents keep the paragraph mark of a page break that ends a section's last paragraph on
  the page of the break (older ones carry it over to a page of its own); an empty paragraph holding only
  a section break makes no page of its own when the next section starts on a new page anyway: pushed off
  a full page, or past a page break unless it has "page break before" of its own, it stays at the foot
  of that page. Of 153 Word-saved corpus files with such a paragraph, 3 more now show Word's stored page
  count (113), and none moves away from it; for issue 20, of the 57 Word 2007/2010 files with a page
  break and a section break or a break at their end, 4 more show it (42 in all), one more comes closer,
  and none moves away. A centred table wider than its column overhangs both margins evenly, a
  right-aligned one the left margin.
- Floating tables (`w:tblpPr`, Table Properties ▸ Text wrapping ▸ Around) stand where their anchors put
  them, with the text wrapping beside them: horizontally from the column, the margin or the page, by an
  offset or an alignment; vertically from their paragraph (`vertAnchor="text"`), the margin (the default
  Word leaves out) or the page. One longer than the page goes on at the top of the next page's body, the
  text after it beside its last part, as in Word. In files of Word 2010 and before, the cells' text, not
  the border, stands at the offset, as for tables in the text. Limits: text goes on the wider side only
  (Word fills both sides of a narrow table where there is room; Quire's pictures also take one side), and
  Word sometimes starts a table on the next page where Quire still fits a row. Measured on the 170
  Word-saved corpus files with floating tables (all LibreOffice test files): 136 show Word's stored page
  count, as before, 9 come closer to it and 8 move away (`tools/quire-pages.mjs`); Word 2016 PDFs of five
  of them and three of our own (2026-11-05) agree on the tables' positions. Of the 74 files with frames,
  only one, which also has a floating table, changes page count (`tests/quire/float-tables.test.mjs`).
  Tables moved by the handle (an inline one, a floating one, a Word 2016 file's) and one floated by
  Table Properties open in Word 2016 without repair, each saved with only `w:tblpPr` added or changed
  against its unedited save, and Word draws them where Quire does (2026-11-05, 7 files); two tables
  resized by the square open without repair and as large as in Quire (4 files with their unedited saves).
- Inline pictures wider than a column are clipped halfway across the gap to the next column,
  preserving their size and crop in the document. The outside page margins stay available to
  negative indents; floating pictures and inline AutoShapes can cross columns. Checked against
  Word 2016 PDFs of six controls (equal/unequal columns, single column, floats, rotation/flips,
  AutoShapes) and issue #5's three-page document (`tests/from-issues/5/`). Both its original and
  Quire's save open without repair prompts; this display fix changes no saved DOCX part.
- East Asian text is drawn with the run's East Asian font (`w:eastAsia`, or the theme's for the
  document's East Asian language) and marked with its East Asian language, and takes that font's line
  height where it is the taller ([i18n.md](i18n.md), Fonts). A new document follows the UI's language:
  A4, Office's margins, and Japanese or Chinese line grids and fonts (i18n.md, Defaults). Where East
  Asian text is typed (`A.typingEA`), the Font box and the status bar show the East Asian font and
  language, and an East Asian font chosen there is for all the text, a Western one for Latin text only.
- Each line is as tall as what it holds, as Word sizes lines (`js/portions.js`, after Apache OpenOffice
  Writer's line portions): a line with text by its text, a picture alone in its line exactly the
  picture's height (Quire added the text's descent below it, 3 to 7pt), a large first word no longer
  makes every line of its paragraph that tall, and blanks and tabs don't raise a line. A line holding
  nothing that counts takes the paragraph mark's font, or that of the line break that ends it; with
  exact spacing every line is the value, whatever sizes its text has; a Symbol or Wingdings bullet's
  line is as tall as that font makes it, though it is drawn in Arial. A Word-saved 19-page walkthrough
  that made 20 pages (two pictures pushed a page break onto a page of its own) now breaks where Word's
  PDF does on every page, and two lines that follow each other there are as far apart as in Word
  within 0.51pt (`tests/quire/lines.test.mjs`); 15 synthetic cases match LibreOffice within 0.2pt. Of
  2,289 Word-saved corpus files, 2,136 show Word's stored page count (2,127 before); the 10 whose count
  changed all moved toward Word's, none away (`tools/quire-pages.mjs`).
  Not covered yet: a picture in a line with exact spacing or a rotated inline picture (Word clips
  these vertically to the line), a picture alone
  with multiple spacing or on a grid, a line of only a small picture (Quire follows LibreOffice: the
  mark's line, the picture at its foot), and a large paragraph mark after small text (matched to
  LibreOffice only).
- On a document line grid (East Asian documents) a line is the grid pitch times its "multiple"
  spacing, and at least the whole pitches its text needs: 1.5 lines on the usual 15.6pt grid are
  23.4pt, and 14pt text at 1.7 lines takes two pitches, 31.2pt (issue #11). Word centres the text in
  its line, and at the foot of a page only the space below the text may run into the margin. Against
  Word's PDF of 90 cases (`tools/linegrid.py`: 10.5 to 28pt text, 0.8 to 3 lines, 15.6pt and 18pt
  grids, English and Chinese), all 90 line heights match, and pages 1 to 5 and the 18pt grid's pages
  break where Word's do. Of the 135 Word-saved corpus files with a grid, 126 show Word's stored page
  count, as before.
- Page and section totals are filled in once pagination is complete, and tabbed text around them
  is measured again. Pages are laid out again only from the first page where a new total changes a
  paragraph's height (a line wraps, a footer grows), so a long document with "Page X of Y" opens in
  one layout pass (181 pages: 330 ms, was 600 ms with a second full pass). This handles changes such
  as 9 to 10 or 99 to 100 pages, including when deleting pages reduces the count again.
- Running titles can show a heading's number (`STYLEREF "Heading 1" \n`) alongside its text
  (`STYLEREF "Heading 1"`). A list level can [name the paragraph style it numbers](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.paragraphstyleidinlevel?view=openxml-3.0.1),
  so a subheading such as A.1 leaves the next appendix at B. In Microsoft's
  [C# Language Specification](https://www.microsoft.com/en-us/download/details.aspx?id=7029)
  (527 pages in Chromium), editing the title of chapter 8 updated 15 running titles. Typing in
  the body refreshed all 512 STYLEREF fields using the current paragraph index, avoiding 952
  index rebuilds per keystroke. Typing on the first page, undoing and redoing can also reuse
  subsequent pages once the page breaks match. During full pagination WebKit measures running
  titles one page at a time and sets completed pages aside. Pages with document or section
  totals get their fields updated once all pages are back in order.
- Formatting symbols are drawn over the text without changing run shaping, line wrapping or
  paragraph heights. The symbols are omitted from PDF and print output. Showing hidden text can
  still reveal additional content and affect layout. Marks follow rotated text boxes, zoom,
  right-to-left paragraphs and vertical table text.
- Encoded carriage returns (`&#13;`) inside DOCX text runs render as line breaks; CRLF pairs render
  as one break, including pairs split by formatting, bookmarks or inline content controls.
  Their original text characters and editing offsets survive save and reopen. Forced lines
  are counted during pagination even when a centered or right-aligned line starts farther right.
  This reproduces the line-break symptom in issue #1 with a synthetic fixture; the reporter's
  original document has not been available to confirm that it uses the same encoding.
- Equations (Office Math, `m:oMath`) are rendered as MathML: fractions, scripts, radicals, delimiters,
  n-ary operators, accents, matrices and equation arrays. They are kept unchanged when saving.
- Text in the Symbol font shows its Greek letters and signs (`q` is θ), typed or in Word's private-use
  form, with or without the font on your computer; so do Symbol bullets and the Symbol text in old
  Equation Editor pictures. The file keeps the characters as they were.
- A picture's brightness and contrast are drawn as Word draws them: measured in Word 2016 on a grey ramp
  under 13 settings (VML and DrawingML, Washout among them), Quire's greys agree within 1 of 255. The
  same holds for Lectern against PowerPoint 2016 (7 settings). A picture's borders set per side (Word
  97-2003) are drawn, and a frame with no vertical position stands beside its own paragraph, as in Word.
- Content controls bound to custom XML or to the document properties show the bound values, as Word
  does when it opens a file. Linked text boxes continue their story from one box to the next.
- SmartArt is drawn from the picture Word stores with it; files saved without that picture (Word 2007
  and some generators) get a simple diagram built from the SmartArt data.
- Fonts are drawn with the fonts installed on your computer. When a document uses a font you don't
  have, Quire substitutes a metric-compatible one where one exists (Carlito for Calibri, Caladea for
  Cambria and Gelasio for Georgia, served with the site; Liberation or Tinos/Arimo/Cousine for Times New
  Roman/Arial/Courier New where installed; TeX Gyre
  fonts for Palatino, Bookman, Century Schoolbook and Century Gothic), so line breaks and page counts
  stay close to Word's.

## File formats

| Format | Open | Save |
| --- | --- | --- |
| Word Document `.docx` / `.docm` | yes | yes |
| Strict Open XML `.docx` | yes | standard Transitional OOXML (recorded, not shown) |
| Word Template `.dotx` / `.dotm` | yes | yes |
| Web Page `.htm` / `.html` | yes | yes (single file, images inlined, with its own security policy: no scripts) |
| Rich Text Format `.rtf` | yes | yes |
| Plain Text `.txt` | yes | yes |
| Markdown `.md` / `.markdown` (GitHub flavour) | yes | yes |
| Markdown with pictures `.zip` (a `.md` and its picture files) | yes | yes |
| PDF | — | yes: page pictures with text you can find, select and copy, clickable links and heading bookmarks (File ▸ Print, or Save As ▸ PDF) |
| Word 97-2003 Document `.doc`, Template `.dot` | yes: converted on opening to the `.docx` Word would write (text, styles, lists, sections, headers and footers, notes, tables, fields and form fields, bookmarks, comments and tracked changes, pictures, drawings and text boxes; embedded objects as their pictures); a message names what wasn't converted, and Save asks for a `.docx` name (`.docm`, or `.dotm` for a template, when it has macros: its VBA project is kept byte for byte with its commands and document events, never run; all 8 in the corpus). A document with a password to open asks for it (XOR obfuscation, RC4 and RC4 CryptoAPI encryption, as Word 97-2003 wrote them) and is saved encrypted with it, as Word keeps it on Save As | no |
| Password-protected `.docx` | yes (Word 2007 "standard" and Word 2010+ "agile" encryption) | yes: Tools ▸ Options ▸ Security ▸ Password to open (AES-256, as Word 2013+) |

Encryption and decryption happen in the browser (WebCrypto for hashing, so the page must be served over
https or from localhost). A document opened with its password keeps that password when saved.

PDF pages use the document's fonts at 300 dpi, reduced for pages above 40 megapixels.
An invisible text layer follows the displayed words, including tables, headers, footers,
notes, equations and DrawingML LettersArt. Hidden or fully clipped text is omitted.
Selection within a word is approximate; rotated and bent text has approximate selection boxes.
Older VML LettersArt and text inside pictures remain pictures, and equations copy as linear text.

Hyperlinks keep their visible areas, with separate areas for wrapped lines. Internal
links and cross-references go to the bookmark's page and text position; a target
outside the exported page range is omitted. The PDF sidebar nests headings by their
outline level, and the PDF records the document's language when available.
Navigation checks (2026-11-09) cover six Word controls, compared with Word 2016 and
LibreOffice, including a relative file link: all 13 pages retain identical pictures
and extracted text. Internal and external links and nested bookmarks work in the
native Chromium and Firefox PDF viewers.

Checked on 12 public corpus documents, the sample and an exact-height table control
(2026-11-07): all 194 page pictures and rendered PDF pages match the picture-only export.
The 180-page control takes 17.14 s versus 16.22 s; collecting its text takes 0.72 s.
Chromium copies a selected line and finds text on page 2. Poppler joins one narrow word
space in the long control; Chromium's PDFium preserves it. Acrobat Reader and macOS
Preview checks are pending user review.

## Markdown

Quire reads and writes the Markdown GitHub uses: CommonMark plus tables, task lists, strikethrough,
extended autolinks, footnotes and alerts (`> [!NOTE]`).

| In the file | In Quire | Written back as |
| --- | --- | --- |
| `#` … `######` headings | Heading 1–6 | `#` headings (Title as `#`, Subtitle as `##`) |
| `**bold**`, `*italic*`, `~~strike~~`, `` `code` `` | Bold, italic, strikethrough, the HTML Code character style | The same; where a delimiter could not open or close, `<strong>`, `<em>`, `<del>` |
| Links, autolinks, `[text](#heading)` | Hyperlinks (titles as tips); `#heading` follows GitHub's heading anchors | The same |
| `-` / `1.` lists, nested, tight or loose | Bullets and numbering per list level (List Paragraph) | `-` and `1.`; tight unless the items have space between them |
| `- [ ]` / `- [x]` task lists | Check boxes that tick on click | `[ ]` / `[x]` |
| `>` quotes, nested; `> [!NOTE]` and the other four alerts | Quote style with a bar per level; alerts with their title and colour | `>` and `[!KIND]` |
| Fenced and indented code | HTML Preformatted paragraphs, the language kept | Fenced code with the language |
| Pipe tables with alignment | Tables (Markdown Table style: header row, banded rows) | Pipe tables; merged cells or several paragraphs in a cell as an HTML `<table>` |
| `---` | A paragraph with a bottom border | `---` |
| `[^label]` footnotes | Footnotes | `[^label]` and its definition |
| Pictures | Pictures from `data:` URLs, or from the `.zip`; others as a box with the alt text, the address kept | `![alt](path)`; a resized picture as `<img width>`; new pictures go into the `.zip` as `images/…` |
| `$…$` math, emoji `:shortcodes:`, Mermaid and other diagram code | Kept as written (math in the Markdown Source character style, diagrams as code) | Unchanged |
| Inline HTML GitHub allows (`<sub>`, `<sup>`, `<ins>`, `<kbd>`, `<br>`, `<img>`, `<a href>`, `<a name>`) | Subscript, superscript, underline, HTML Keyboard style, line break, picture, link, bookmark | The same tags |
| HTML blocks, YAML front matter, link reference definitions, comments | Blocks through the HTML reader; front matter, definitions and comments are kept but not shown | Unchanged unless edited |

Saving keeps the file as it was where it was not edited: each block of the file remembers its lines,
and a block whose content is unchanged is written back byte for byte (line endings, a byte-order mark,
`*` or `_`, setext headings, reference links and line wrapping included). Edited and new blocks are
written in one style. What Markdown cannot express (fonts, colours, alignment, page setup, headers and
footers) is not saved; a `.md` file cannot hold pictures, so saving one that has new pictures offers
the `.zip` form instead. A `.zip` is saved with every other file it held, unchanged. Unsaved versions
of a Markdown document (autosave, Document Recovery) are kept as Markdown.

Checks (tools in docs/testing.md):

| Check | Result |
| --- | --- |
| Reader against the CommonMark 0.31.2 spec examples (rendered as the reference implementation renders) | 652 of 652 |
| Reader against the GFM spec's extension examples (tables, task lists, strikethrough, autolinks, disallowed raw HTML) | 22 of 22 |
| Spec examples opened, every block rewritten, saved and read again, same HTML | 559 of 652; 507 of the 544 without raw HTML (the rest: nested emphasis of the same kind, `*a *b**`, which a document cannot hold; empty links; a quote that starts inside a list item's first line) |
| 24 real files (READMEs of React, Node.js, VS Code, Rust, Kubernetes, TensorFlow, Vue, Deno, Astro, Express, Go, TypeScript, cmark-gfm, markdown-it, awesome, public-apis, free-programming-books, the Airbnb style guide, GitHub's own formatting docs) saved unchanged | 24 of 24 byte for byte |
| The same files with one paragraph edited | Only the edited block's lines change in all 24 |
| The same files with every block rewritten, same HTML | 7 of 24; all 5 without raw HTML (the others turn logos, `<picture>` and centred `<p align>` blocks into formatting) |
| Opening time | 300 kB (public-apis): 80 ms; the spec examples twenty times over (300 kB): 70 ms to parse and render |

## What a save keeps, converts and drops

Quire keeps package dependencies, control boundaries, text/section properties and opaque object XML beside
its editable model. Save and drafts retain DOCX/DOCM/DOTX/DOTM and encryption. The Compatibility
Checker shows, before a user download, only the losses that cost the user content or a working
feature (see docs/suite.md, What the user is told). Drafts retain notices silently, and cancelling a conversion does not leave its notice on a later preserving save.

The current pinned **2,902-file** run uses frozen writer `984eaf3`, including section and numbering
preservation. **2,880 save/reopen and draft-recovery attempts complete**, with **22 failures** in each
scenario. Text edit/save/undo/redo completes in **2,281**, with **599 exclusions and 22 failures**.
Protected, malformed and mislabeled inputs remain explicit failures.

Across **19,028 emitted/attempted states**, package/SDK comparison reports **18,056 OK, 373 failed
and 599 excluded**, with no added diagnostics. Save/reopen alone has **2,828 OK and 74 failed**;
unvalidatable originals remain failures. Comment, formatting, compatibility-attribute, drawing-ID,
break-recovery and structure-loss notice corrections are included in this full run. Two initial text
timeouts pass focused retries; the original failed attempts remain recorded alongside those results.
Retained content properties normalize known invalid order, redundant identical properties and
unambiguous color spelling, with one recorded notice per affected source part.
Styles, conflicting values and unknown Word children remain intact. A corpus scan found 74 candidate
files; all save/reopen, and all 71 with validatable originals add no package/SDK errors. The three
unvalidatable originals remain failures. Independent previous-writer comparisons find only the
declared formatting repairs and generated timestamps; other content and opaque bytes are unchanged.
All six regression saves open in LibreOffice with unchanged page counts. Diagnostic matching follows
style IDs and unchanged property content when positions move, while retaining occurrence counts.
Newly generated drawings reserve both document drawing IDs and part-local shape IDs, so converting
one object cannot collide with the identity of an unrelated retained group.
An Office-found comment repair is also fixed: pre-release comment extensions retain their original
namespace and unchanged bytes, and a comment is written with one reference. Removing a duplicate
reference records a loss entry. The pinned scan finds one saved file with excess
anchors and 55 automatic extension-namespace promotions; the corrected point-comment save and a
current-format reply control both pass Word. The current full run includes these corrections.

Rewritten parts now hoist fragment namespaces and `mc:Ignorable` to the root. On the same 400-file
size sample, main XML shrinks from **22,183,474 to 4,770,570 bytes**, against **5,373,347 bytes** in
the originals. Independent expanded-XML comparisons preserve all content in **1,845 changed parts**;
there are no new package issues or inner-`mc:Ignorable` convention signatures. The compact Word
sample passes Word, SDK and LibreOffice. Opaque parts retain their bytes. This is an isolated
serialization measurement on existing saves, with fresh app saves for Office, not a new full corpus run.

The feature inventory compares **2,864 readable pairs**, with **38 failed attempts**. It retains
**776,207 of 776,869 counted words**; **2,811 documents** keep every counted word. Data-bound values,
malformed input, unreferenced stories and unsupported markup remain exceptions.

| Status | Feature | Current measured result / limit |
|---|---|---|
| Kept, with approved Strict conversions | Package metadata, custom XML and templates | 965/965 custom-XML graphs and property dependencies (960 exact, 5 namespace conversions); 353/353 typed custom-property bags, 102/102 template links (one namespace conversion), 17/17 VBA and 1/1 label relationships |
| Kept, with source exceptions | Glossary, embedded fonts and identity metadata | 193/195 glossary relationships (two missing original dependencies), 20/20 referenced fonts, 95/95 people and 15/15 comment-identity relationships; 3 orphan font parts are not reattached |
| Kept, with a remaining exception | Content controls | 2,675/2,676 wrappers; inline, block, row and cell controls retain properties and scalar bindings |
| Kept | OLE, SmartArt, charts and embedded documents | 516/516 OLE/object inventory nodes, 39/39 SmartArt data parts, 133/133 chart parts and 4/4 altChunk blocks; geometry edits retain payloads |
| Kept | Text effects, pictures in page backgrounds and drawing properties while untouched | 205/205 Word 2010 effect entries, 62/62 backgrounds, 1,054/1,054 text boxes and 1,803/1,803 DrawingML shape entries |
| Kept, with a reported source exception | Section properties, their alternatives and header/footer dependencies | 3,404/3,405 section entries and 175/175 multi-column sections; 48 focused states cover property edits, commands, copies, history and drafts without added package/SDK diagnostics. Malformed `tdf108849` has two final section definitions; one is omitted with a notice |
| Kept; Office samples accepted | Picture bullets, including unused definitions, image dependencies and imported identities | 81/81 definitions and 106/106 references in the full inventory. The 36-input focused sweep retains image bytes and identities through edits, copies, history and drafts; `tdf149089` keeps its original two pages |
| Kept; Office samples accepted | Numbering identities, definition/level metadata, legacy settings and format alternatives | 9,202/9,202 definitions, 8,923/8,923 list identities, 8,910/8,910 template entries, 232/232 legacy settings and 103/103 cleanup entries. List commands, history, drafts and independent copies pass 72 assertions across 33 distinct saved states |
| Kept, with range/story exceptions | Comments, notes, bookmarks and permissions | 1,404/1,421 comments, 674/684 footnotes, 57/57 endnotes, 4,870/4,965 bookmarks and 50/54 permission ranges |
| Kept, with remaining losses | Revisions, fields, pictures and tables | 1,385/1,427 insertions/deletions, 1,087/1,103 formatting revisions, 2,590/2,711 fields, 1,239/1,242 pictures and 1,605/1,606 tables |
| Converted when edited | Unsupported contents inside an opaque frame; typed/complex controls | Edited or ungrouped converted content uses the model representation; incompatible typed-control edits unbind and report the conversion |
| Normalized, with a notice | Invalid paragraph/run formatting that edits can duplicate | Six regression files / 36 emitted states pass; 74-file candidate scan checked, with 34 saves changing formatting; conflicting or unknown source properties remain intact |
| Recovered, with a notice | Missing/incomplete table grids, conflicting default styles and misplaced page/line breaks | The writer reports reconstructed column widths, normalized defaults and breaks moved into valid paragraphs/runs. Removing recovered content clears its save notice; undo/drafts restore it. Grid/default recovery can change pagination; retaining misplaced breaks restores the affected four-page document |
| Mostly converted, with a notice | Smart tags and inline custom-XML markup | 18/519 original wrappers remain; their text is represented as ordinary content |
| Dropped, with a notice | Extra document bodies in malformed input | `MultipleBodyBug` contains three bodies; the first remains and the other two are omitted. Their content loss is explicitly reported before Save |
| Kept; Office accepted | Per-property drawing edits, row/cell alternatives and watermarks | 62 focused checks and 48 save/edit/history/draft states pass; full corpus completed; 14 original batch-2 files pass Office and the comment repair has a confirmed correction |

Package counts verify bytes, types, rIds and targets; unreferenced parts have separate loss entries.
The prepared-save audit reports missing wrappers, fields, move/revision markup, controls, bookmarks,
permissions and notes/comments. Editing an imported chart records its formatting conversion.
UTF-16 XML parts use the shared decoder. The final full run includes these reporting changes.
The raw carry audit reports 2,795 exact passes and 107 findings: 38 failed driver/package reads,
67 approved Strict conversions and two incomplete glossary graphs. An independent namespace-aware
comparison confirms that the converted graphs retain their other content and targets. All 2,653
web-settings relationships survive (2,586 exact and 67 converted).
The edited inventory compares 2,270 readable pairs and retains 2,505/2,505 control wrappers,
809/809 text boxes and 1,046/1,046 DrawingML shape entries. Its 632 missing/unreadable copies include
the driver's 599 deliberately excluded edits; they are not counted as successful comparisons.
The user accepted the bound-text, formatted-effects, resized-SmartArt, pasted-OLE, macro and namespace
samples in Office batch 1. All 15 batch 2 files open in LibreOffice with unchanged counts. Strict
conversion passes **67 documents / 268 emitted states** against original package/SDK diagnostics and
keeps its notice through draft recovery; its Office review is included in batch 2.
Current full reports and exceptions: `/work/corpora/results/quire-final-7c25bd7/`. Earlier focused
measurements and failed attempts remain in the report directories linked by its README. Section,
numbering and picture-bullet corrections are included in the full run. Missing table grids and
conflicting default styles have save notices; these recoveries can still change pagination.
Office batch 5 files 01–05 now cover picture bullets, custom formats, edited/copied style-linked
lists and section settings. All five add no package/SDK diagnostics and retain their LibreOffice
page counts; their previous-writer differences are reviewed. The user accepted all five in Word.
A fresh LibreOffice check of the exact accepted files also passes; hashes and results are in
`/work/corpora/results/office-accepted-2026-10-09/`.
The pinned inventory finds numbering parts in 810 inputs. The writer keeps their source level counts,
including absent defaults, rather than serializing all nine levels used internally for layout.
Independent list copies now also receive fresh eight-digit `nsid` identities. Two command fixtures
pass 44 assertions and 23 package/SDK comparisons, including repeated imports, undo/redo and drafts.
Multi-column index insertion keeps the original section start before the index and makes the index
and remainder continuous; two fixtures pass 18 assertions and 14 package/SDK comparisons through
undo/redo and draft recovery. All four selected saves open in LibreOffice with unchanged counts.
These corrections passed Word in Office batch 7 files 01–02 and are included in the full refresh. Focused evidence:
`/work/corpora/results/lossless-evening-review-2026-10-09/`.
The render review also found seven misplaced breaks in `tdf108714`, which the reader previously
skipped. Recovering them in valid paragraphs/runs retains all four pages on save and text edit,
with a recorded notice. The pinned scan finds one affected readable input and
records 33 archive/XML read failures separately. Seven command states and seven corpus
save/edit/history/draft states add no package/SDK diagnostics; 25 browser assertions and all 27
Quire unit tests pass. All seven emitted corpus states retain four LibreOffice pages.
Reports: `/work/corpora/results/quire-break-recovery-2026-10-09/`.
Office batch 6 file 05 checks that correction in Word; its package/SDK and four-page LibreOffice
comparisons pass, and the user accepted it in Word.

The full LibreOffice pass renders **2,869/2,880 unedited saves**. Every unsuccessful saved render
also fails or times out in its original. With the break correction included, **12** readable
unedited pairs change page count. Across all **19,028** states, the paired render/count results are
**18,000 OK, 429 failed and 599 excluded**. Missing outputs, unrenderable originals, saved conversion
failures and count differences remain separate in the reports; these are not lossless-save percentages.
The current run and explicit retry results are retained in `/work/corpora/results/lossless-final-984eaf3/`.
The twelve remaining pairs are listed in its `consolidated/render-exceptions.json`; known source defects and
unresolved reflow are distinguished. Malformed extra-body/final-section notices cover two readable
corpus inputs: six save/edit/draft attempts and 14 package/SDK states pass, as do all 29 Quire unit
tests. All emitted package content matches the frozen saves except generated metadata timestamps,
so the existing layout evidence applies. The scope scan retains 35 failed archive/main-XML reads
separately. Evidence: `/work/corpora/results/quire-structure-notices-2026-10-09/`.

The issue #1 regressions pass all **4 browser checks**, each of which fails on the previous
commit. The full save/reopen recheck completes **2,880/2,902 inputs**, with the same **22 failures**
reproduced on the previous commit. Nine independently authored page-field documents save with
byte-identical package contents under both writers and add no package/SDK diagnostics.
LibreOffice opens **8 original/saved pairs** with matching page counts; the remaining original
fails to load. The generated carriage-return fixtures also pass package/SDK checks and retain
their separate lines in LibreOffice. Reports: `/work/corpora/results/issue-1-2026-10-11/`.

Review of that fix adds **5 edge-case regression groups**, all failing on the first fix and
passing after correction: protected fill destinations, split CRLF pairs through formatting and
save/reopen, forced-line pagination, mark placement in rotated, RTL and vertical text at
three zoom levels, and omission of all formatting symbols from print/PDF rendering.
The original four groups still pass, as do **79 Ledger and 29 Quire unit
tests**. Three split-CRLF packages pass package/SDK validation without diagnostics and retain
their line count in LibreOffice. Reports: `/work/corpora/results/issue-1-review-2026-10-11/`.

The convention scan has 193 signatures, unchanged from the preceding full writer. The earlier
scoped MC rules and Strict list-alignment entries retain their reviewed source properties.
No new package/SDK diagnostic accompanies them. Office batches 1–2, including the
comment repair and all namespace follow-ups, are accepted. Batch 5's section/numbering samples
are also accepted.
The Office checklist is `tmp/lossless/office-batch-2/CHECKLIST.md`; file 12 records its
original repair and links the accepted corrected save. Both samples in
`tmp/lossless/office-batch-2-comment-fix/` pass Word, package/SDK checks and LibreOffice,
with unchanged page counts.

### Content controls: edit behavior

| Edit | Save behavior |
|---|---|
| Text inside plain/rich controls | Keep the wrapper; update scalar custom-XML XPath targets, including attributes |
| Date/list value command or checkbox click | Keep typed properties and update the bound value |
| Ordinary typing inside a date/list/checkbox control | Convert to unbound text and report it |
| Formatting | Keep control properties; content locks prevent forbidden changes |
| Enter in a whole-paragraph control | Promote boundaries to a block control with the same identity |
| Enter in a partial-paragraph control | Split into unbound controls and report the conversion |
| Join across a multi-paragraph control boundary | Convert the affected wrapper to ordinary content and report it |
| Delete one boundary | Balance the remaining content and report conversion; deletion/content locks roll back the whole forbidden transaction |
| Copy/paste | Remap complete control/bookmark identities; carry XML stores and glossary dependencies; foreign copies receive separate store identities |
| Undo/redo and drafts | Restore boundaries, binding updates and pending conversions |

The context menu offers **Content Control Value…** for dates, lists and checkboxes. Complex XML/Flat
OPC bindings remain intact while untouched; editing them unbinds and reports the conversion. Copying
a built-in document-property binding into another document also unbinds it and reports it.

### Text properties, ranges and backgrounds: edit behavior

| Edit | Save behavior |
|---|---|
| Type or change an unrelated property | Keep the original property XML, compatibility alternatives and dependencies |
| Change font, colour, shadow, spacing or another modeled property | Replace that property; retain unrelated extensions and attributes in schema order |
| Clear all formatting | Remove direct formatting, including retained extensions |
| Open a file from Word in another language (styles under ids of its own: `berschrift1` for heading 1, `Textkrper2` for Body Text 2) | Save its styles without a second built-in of the same name; Heading 1, a table of contents, an index, a footnote or a comment, and anything else that asks for a built-in, uses the file's own style of that name, as Word does |
| Copy a bookmark/permission range | Remap both endpoints; incomplete copies omit the markers |
| Delete one range endpoint | Omit the incomplete pair on save and report it |
| Open a range whose boundary sits between table rows or cells, or after a story's last paragraph | Keep it: a start belongs to the next cell's first paragraph, an end to the previous cell's last one, a boundary after the last paragraph to that paragraph (as Word reads them) |
| Save a field whose code holds nested fields or a picture (`{ IF { PAGE } = 1 "logo" }`) | Write its instruction runs back as they were while the field code is unchanged; an edited code is saved as plain text with a notice. A code Word wouldn't write that way (all in one run, across paragraphs, around a bookmark) is saved as plain text with a notice naming the field |
| Save text in explicit direction wrappers (`w:dir`, `w:bdo`) | Save it as ordinary text and say so: mixed right-to-left and left-to-right text may change order |
| Set a page colour | Replace the original background; other edits keep its fill/picture |
| Change a page size, margin, numbering or grid setting | Change its owned attributes; keep other section settings, revision metadata and compatibility branches |
| Change page-number format or starting number | Keep the existing chapter heading level and separator unless chapter numbering is explicitly disabled |
| Insert a section, apply page setup/columns forward, build a multi-column index or merge letters | Allocate independent retained revision IDs for new sections; keep identities when reusing an existing boundary |
| Edit text or list alignment/spacing around a picture bullet | Keep its picture definition and image bytes; undo and drafts restore its metadata |
| Replace a picture bullet with another symbol/number format | Convert that level to the chosen symbol, remove its picture reference and report the conversion; unused original definitions remain available |
| Insert a file containing picture bullets | Carry its referenced definitions and image parts, allocating identities that do not collide with the current document |
| Change a list's alignment, starting value or number format | Replace its owned property; retain IDs, template metadata, legacy attributes and other compatibility alternatives. Unknown/custom formats remain selected when only alignment is changed |
| Create a new list from an existing definition or insert another document | Allocate independent list identities and remap retained references; keep every original definition's identity |
| Edit a list delegated to a numbering style | Give that list direct levels, retain the former style and its other users, and report the conversion; undo restores the link |
| Copy malformed list-symbol highlighting | Remove redundant `none` highlighting or convert its color to supported shading, with a compatibility notice; untouched originals remain intact |
| Edit body text or save without changing section settings | Keep original section XML, including absent defaults and header/footer references |
| Undo/redo or drafts | Restore property fragments and range metadata |

### Opaque objects and compatibility alternatives: edit behavior

| Edit | Save behavior |
|---|---|
| Edit surrounding text | Keep the original DrawingML/VML, OLE, ActiveX, SmartArt or altChunk fragment and dependencies |
| Move, resize, rotate or flip one object | Update its anchor/transform in both compatibility branches |
| Resize a SmartArt preview group | Keep diagram data with scaled children or a changed outer extent |
| Edit or ungroup converted contents; replace a picture | Write the model representation and report conversion |
| Change picture crop, border, brightness/contrast, grayscale or opacity | Replace that property; retain recolouring, effects, blip extensions and sibling properties |
| Change shape fill, line, shadow or text-box layout | Merge the owning properties in schema order; a shadow edit keeps glow, reflection, soft edges and 3-D siblings |
| Change DrawingML wrapping or anchor reference mode | Merge anchor properties; changing inline/floating status retains the original graphic and identities |
| Change a complex VML fill, VML geometry/text layout, or a shadow in an effect graph | Convert the affected frame and report it |
| Duplicate or paste into another document | Carry preview and payload bytes; remap definitions and references together, including SmartArt's implicit drawing link |
| Delete all or part of a multi-member compatibility wrapper | Never resurrect deleted content; convert surviving members and report it when the wrapper is incomplete |
| Undo and drafts | Restore frame/dependency identities |

Embedded documents and objects without a usable preview display a placeholder. Run, inline, block,
row and cell alternatives are captured before normalization and emitted once. Empty table choices
remain attached to adjacent members, retaining their fallback without adding a visible row or cell.
Moving one of several drawings owned by a single wrapper currently converts that wrapper.

Original text/picture watermarks stay in their own header/footer locations with their XML and
relationships. Editing the watermark replaces those originals; removing it omits them. Undo restores
the originals, and drafts retain the current state. Eight focused cases cover drawing properties,
row/cell alternatives (including empty choices) and watermarks: **62 checks and 48 emitted states**
pass, with no added package/SDK diagnostics. The two watermark inputs retain all six original VML
watermark elements byte for byte before editing. The relevant Office batch-2 samples are accepted.

### Package and file identity: edit behavior

| Edit | Save behavior |
|---|---|
| Change settings, custom properties or font use | Merge owned properties; retain unrelated settings, property types/pids and referenced embedding metadata |
| Save as a macro-free variant | Report removed VBA before download; cancellation keeps the original filename/type and acknowledgements |
| Recover an encrypted or macro-enabled draft | Keep its main-part variant, password and pending loss entries |
| Save an invalid original dependency or orphaned part | Report unavailable/unreferenced content instead of silently claiming it was retained |

## Compatibility testing

The reproducible OOXML run uses the pinned LibreOffice, Apache POI and Open XML SDK inputs from
`tools/corpora.sh`. Quire runs in Chromium through CDP; independent package checks, SDK diagnostics
and LibreOffice compare the saved file with its original. Page counts, Word's saved page-break markers
and reference PDFs help diagnose layout. Missing fonts, tight wrapping around irregular pictures,
vertical text and complex data bindings remain known differences.

The 2026-12-21 table of contents check used F9 inside an entry in 60 corpus DOCX files
and Update TOC in five more. Before the fix, 53 lost a table when updated and saved.
After the fix, Quire rebuilt tables in 46 files and kept the saved results in 19. Fifteen
had no matching source entries, two had pending revisions, one used chapter sequences
and one was protected. All 71 TOC fields survived save and reopen. The Open XML SDK found
no new diagnostics against unedited saves. LibreOffice opened all 65 and exported them
to PDF. Six had duplicate shape IDs both before and after the update.
In the C# specification, refreshing the 656 saved entries produced 667 entries from the
current headings. All 667 pointed to the expected headings and page numbers in Chromium.
See `tests/quire/toc.test.mjs` for repeated updates, nested fields, history and save/reopen.

The 2026-12-20 STYLEREF check covered 77 Word-saved DOCX files with at least eight stored pages
or a STYLEREF in a header or footer (17 files). All opened in Chromium with the same page counts
as before the change, and 48 matched Word's stored count. In the C# specification, a body edit
and a chapter rename survived save and reopen with all six STYLEREF instructions and 1,829
bookmark names intact. LibreOffice also displayed the revised running title.

With the whole 527-page C# specification selected and its table of contents
already updated, F9 took a median 5.99 seconds, down from 11.12 seconds on `6b79bbc`
(three alternating runs per version in Chromium 156 on Linux). The 1,281
references shared one bookmark lookup. Quire rebuilds it when an update
can move a bookmark. All 667 table entries matched their headings and page
numbers. In a separate save comparison, all 43 package parts matched.

The 2026-12-21 tracked-field check compared unedited saves against `7b13e10`
on 2,902 Word documents and templates. Both versions saved 2,881 inputs and
had the same 21 read failures, including nine password prompts. Of the saved
packages, 2,878 matched byte for byte. The three differences restored original
spacing or formatting in deleted field instructions. The Open XML SDK found
no new diagnostics in those files. In 12 inputs with revisions on field
markers, F9 kept all 42 revised markers through save and reopen. Accept All
and Reject All left no unpaired field markers in the 24 resulting copies.

The 2026-12-13 package comparison against `f4e2936` covered 2,902 documents and templates.
Outcomes matched in all 20,314 save, repeat and edit attempts, including 147 existing failures
and 5,368 exclusions. Of 35,754 saved packages, 30 changed, all from two inputs with duplicate
relationship IDs. In `tdf93284.docx`, both affected pictures now point to the original image bytes
in all 12 saves. A damaged test file with competing hyperlink targets keeps the first explicit
relationship. One further damaged input changed only a path separator in a diagnostic.

**Word 97-2003 documents** (the converter's whole corpus, 2026-11-06, `tests/legacy/`): of 524 `.doc`/`.dot` files, 409
convert (one of them an Excel workbook named `.doc`, which Quire refuses and Ledger opens) and 115 are refused with a
message saying why (Word 6.0/95 and older files, damaged files, unknown passwords); none fails otherwise. All 408
converted documents pass the Open XML SDK and the 39 tried in Word 2016 open without a repair prompt. Their text
agrees with the original's in 393 of 406 and with LibreOffice's conversion in 375 of 400; of the 266 with a page count
Word stored, 236 show that count in Quire, and all open.

In Word 2016 (`16.0.4266.1003`, 2026-11-03), the unedited saves of the corpus's 2,310 distinct Word files (made at
6e697db) **open without repair in 2,287**; 3 stop at a prompt Word shows for the original too (a mail merge's
database query); the other 20 are damaged originals that Word also repairs (8) or refuses (12, two of them broken
ZIP files). One of those, `tdf92157-1-minimized`, Word repairs as an original and refuses as a save. The later save
changes (8753823, f8f2a1a) passed batches of their own.

Markdown checks remain separate: **24/24 unchanged documents save byte for byte**, edits stay inside
the edited block in **24/24**, and CommonMark/GFM specifications pass **652/652 and 22/22** cases.
Commands and comparison policies are in [testing.md](testing.md); earlier broad-corpus layout and
compatibility results are archived with the run history rather than mixed into current save numbers.

## Source layout

| File | What it does |
| --- | --- |
| `index.html` | Window chrome and page CSS, script order |
| `../common/core.js`, `../common/zip.js` | Utilities, colour maths, storage, ZIP reader/writer, PDF entry point, downloads |
| `../common/pdf.js`, `../common/pdftext.js` | Loaded on PDF export: page pictures, generated invisible text font, DOM word/link geometry, heading destinations and document language |
| `../common/xml.js`, `../common/opc.js`, `../common/opc-order.js` | Shared OOXML package lookup and preservation, relationship ID repair, identity reservations, AlternateContent capture and schema-order merges |
| `../common/sha.js`, `../common/crypto.js` | Password-protected documents: compound-file reader/writer, AES, ECMA-376 agile and standard encryption |
| `js/dmodel.js`, `js/ops.js` | Document model (paragraphs, runs, tables, sections, styles, numbering), undo history, editing operations. `D.revive` restores dictionaries keyed by document IDs after a snapshot or undo. |
| `js/render.js`, `js/layout.js` | Paragraph/run rendering, pagination, headers/footers, footnotes, columns, floats |
| `js/portions.js` | How tall each line is, from what it holds (after Apache OpenOffice Writer's line portions) |
| `js/editor.js` | contentEditable bridge: selection mapping, typing, IME, clipboard, keyboard |
| `js/preserve.js` | Quire's ownership rules for the shared writer, merges, picture and chart usage, controls and XML bindings, property and range preservation, opaque frames, compatibility alternatives and clipboard dependencies |
| `js/preserve-drawing.js` | Property-level DrawingML/VML merges, including compatibility choices, picture effects and anchor edits |
| `js/docx-read.js`, `js/docx-write.js`, `../common/dml.js` | `.docx` import/export, DrawingML/VML shapes, charts, themes |
| `js/rtf.js`, `js/htmlio.js` | RTF and HTML import/export |
| `js/markdown.js`, `js/mdio.js` | Markdown reader (CommonMark + GitHub extensions, with source lines; also loads in Node) and Markdown/`.zip` import and export |
| `js/fields.js` | Field engine (PAGE, DATE, REF, SEQ, TOC, INDEX, IF, formulas, …), footnotes and endnotes |
| `js/review.js` | Track changes, comments, balloons, Reviewing pane, compare documents |
| `js/tables.js` | Tables and Borders toolbar, table styles, draw/erase, merge/split, sort, formulas |
| `js/drawing.js`, `js/drawtool.js`, `../common/geometry.js`, `../common/charts.js`, `../common/chart-read.js`, `../common/chart-draw.js`, `../common/chart-write.js`, `../common/numfmt.js`, `../common/metafile.js`, `../common/clipart.js` | Pictures, AutoShapes, LettersArt (WordArt) and text boxes bent by a warp (drawn from their laid-out lines as Lectern bends text: docs/lectern.md), diagrams, charts (read and drawn as Lectern and Ledger do), WMF/EMF, clip art |
| `js/autocorrect.js`, `../common/spell.js`, `js/spell.js` | AutoCorrect, AutoFormat as you type, AutoText; the shared spelling engine and Quire's Spelling and Grammar (offline) |
| `js/omml.js` | Office Math (OMML) to MathML for equations |
| `../common/dict/` | Spelling word lists, thesaurus, licences (shared with Ledger) |
| `js/outline.js`, `js/rulers.js`, `js/panes.js` | Outline view, rulers, task panes (Research/Thesaurus, Clip Art, Styles…; Picture, Drawing or Table Tools for a selected object, Header & Footer Tools while one is edited, docs/suite.md), Document Map, thumbnails, Print Preview, Reading Layout |
| `js/mailmerge.js`, `js/templates.js` | Mail Merge wizard and toolbar, document templates |
| `../common/ui.js`, `../common/search.js`, `../common/icons.js`, `../common/looks.css`, `../common/ui.css` | Menus, toolbars, dialogs, colour pickers, Search commands, original 16×16 icon set, the looks (shared) |
| `js/commands.js`, `js/dialogs*.js`, `js/find.js`, `js/app.js` | Command registry, all dialogs, Find and Replace, application controller |
| `js/ribbon.js`, `../common/ribbon.js` | The Paper 2016 look's ribbon: Word's tabs and groups over Quire's commands ([suite.md](suite.md#the-ribbon)) |
| `../common/scout/` | Scout, the assistant: Help ▸ Show the Assistant ([suite.md](suite.md#the-assistant-scout)) |

Quire is an independent program. Microsoft, Word and Office are trademarks of Microsoft Corporation;
Quire is not affiliated with Microsoft. More in the README (Legal).
