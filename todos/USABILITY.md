# VibeOffice usability

## Quire editing around fields (2026-12-21)

Reproduced on `4af7857` in Chromium on Linux. The regression checks are in
`tests/quire/field-boundaries.test.mjs`.

- [x] **P0. Edit punctuation after a reference.** In the C# language
  specification, delete the comma after §4.7, undo, redo, save and reopen.
  The reference to `_Ref248144300` stays live. In a smaller DOCX, change
  the bookmarked heading after reopening and use Ctrl+A, F9. Both references
  update. AutoCorrect leaves a field displaying `teh` alone on Space and Enter.
- [x] **P0. Replace All.** Changing `, §` to `; §` in 18 places previously
  lost 15 REF fields. Replacing `).` with itself in 571 places lost 359 REF
  and four XE fields. Both saved copies keep all 1,281 REF, 656 PAGEREF and
  79 XE fields and all 1,829 bookmarks. Formatting a match keeps hidden
  deletions and other run formatting.
- [x] **Select across fields.** Replace part of a result or join parts of
  two results across paragraphs. Only whole selected fields disappear.
  Check the delimiters after Undo, Redo and a DOCX round trip.
- [x] **P0. Copy and unlink a reference.** Paste the same reference twice,
  then press Ctrl+Shift+F9 inside the second instance. Only that instance
  turns into plain text. Selecting just the punctuation between fields
  leaves both live. A partial copy carries no unmatched field delimiter.
- [x] **Copy a reference with its target.** In the C# specification, copy
  the paragraph referring to "Values of expressions" together with that
  heading. Compared with the same paste on `de91860`, the only XML change
  is the pasted REF instruction pointing to the new bookmark. The original
  reference and both switches stay intact after saving and reopening.
- [x] **P0. Replace the source of a reference.** Select a bookmarked and
  commented title and type a new one. On `7530d11` the bookmark and comment
  both collapsed to a point and F9 emptied the reference. Now both cover
  the new text through Undo, Redo, accepting a tracked replacement and a
  DOCX round trip. LibreOffice also shows the updated reference. Replacing
  "Values of expressions" in the C# specification kept both full-title
  bookmarks around the replacement. A bookmark covering just the deleted
  prefix collapsed to the start. See `tests/quire/range-editing.test.mjs`.
- [x] **P0. Move a heading.** Cut a bookmarked and commented heading, add
  a paragraph, paste, undo and redo. The original cross-reference follows
  the heading and the comment appears once. Pasting twice or undoing the
  cut before pasting creates an independent copy. Moving "Values of
  expressions" kept all 1,829 bookmarks in the C# specification and moved
  the three on that heading. Previously the originals collapsed to points
  and the document gained three new bookmarks.
- [x] **Drag a selection.** Dragging the whole annotated phrase moves its
  comment. Dragging part keeps a complete comment range at each location.
  Ctrl+drag copies just the selection. Ctrl+click still selects a sentence.
  See `tests/ui/quire.test.mjs`.
- [x] **P0. Review changes to a live reference.** With Track Changes on,
  replace the whole result, save, reopen and press F9 before accepting or
  rejecting. On `7b13e10` an accepted replacement could show both the
  new text and the old result after F9. The deletion now covers the
  instruction and all delimiters. Accepting keeps just the new text and
  rejecting restores the live field in both Quire and LibreOffice.
  Rejecting a saved deletion of an IF field also restores the nested PAGE
  field and its image bytes. See `tests/quire/field-instructions.test.mjs`.
- [x] **P0. Refresh a field with annotations.** Change the year in a title,
  then refresh a reference with mixed formatting and a comment on its last
  word. The comment follows the word and the bookmark still covers the
  result. In 29 external documents, F9 used to lose bookmark endpoints or
  nested fields in eight and introduce 19 bookmark errors in seven.
  Neither happened after the fix. Four inputs already had unmatched bookmark
  starts, which were also absent after an unedited save.
- [x] **Missing reference targets.** Eight references in the C# specification
  have saved section numbers but point to three missing bookmarks. Ctrl+A,
  F9 keeps the numbers and reports the number of references it could not
  refresh. On a narrow window the notice appears above the status bar.
- [x] **Refresh a long document.** Watch for references that move a later
  bookmark as their results grow. The next reference reads the new location.
  With the 527-page C# specification selected, the median F9 time fell from
  11.12 to 5.99 seconds. All 43 parts of the two saved packages matched.

## Quire field updates and note numbering (2026-12-21)

Verified in Chromium 156 on Linux. The checks are in `tests/quire/toc.test.mjs`
and `tests/quire/editing.test.mjs`.

- [x] **P0. Update an imported table of contents.** Rename a heading, put
  the caret inside a TOC entry's title and press F9 twice. Check the
  page numbers, undo, redo and reopen a saved copy. The field markers, nested
  page references, bookmarks, section break and surrounding text survive.
  The caret follows the same entry when a new heading moves it down the page.
  In the C# specification, chapter 8 moves from the cached page 231 to the
  current page 233. Before the fix, updating erased the table and all 656 page
  references. In the corpus, 53 of the 60 tables reached with F9 lost their
  field before the fix and none afterward.
- [x] **Insert a table of contents.** Start with one Heading 1 paragraph.
  Add two headings, update the table, remove the headings and update again.
  A single entry replaces the previous result and a multi-page table shows
  its final page numbers immediately. The TOC encloses its entries in the DOCX.
- [x] **Keep saved results that cannot be rebuilt.** Try Ctrl+A and F9
  with locked tables, pending revisions, missing source styles and nested sequence fields.
  The existing results stay intact while other selected fields can update.
- [x] **Renumber notes.** Delete the first or third of five footnotes or
  endnotes on separate pages. Later references and note bodies match a fresh
  layout after Delete, Undo and Redo.

## Chart data and filtered paste (2026-12-20)

Three P0 issues reproduced on `59dab76` in Chromium 156 on Linux.

| Check | Verified result |
| --- | --- |
| Change only the title of a scatter or bubble chart with X values [1, 2] and [30, 40]. Save and reopen. | Both X rows and the bubble sizes survive. Changing the first header to 12 updates the series sharing that row and leaves [30, 40] intact. |
| Edit a two-ring chart in Quire and insert a three-ring chart in Lectern. | DOCX keeps both series and PPTX keeps all three. The first series is the innermost ring in the preview, the reopened file and LibreOffice. |
| Filter A1:A5 to hide row 3, then paste four amounts at B2. B6 contains `=SUM(B2:B5)`. | Ledger warns and leaves all cells and history unchanged. Three amounts fit in B2, B4 and B5. Saving and reopening keeps B3 and the formula in B6. |

The tests are in `tests/quire/editing.test.mjs`, `tests/lectern/editing.test.mjs`
and `tests/ledger/editing.test.js`. A fourth check in `tests/chart-write.test.mjs`
covers a series with implicit X positions beside one with explicit coordinates.
Nine files (four DOCX, two PPTX and three XLSX) passed the package checker
and opened in LibreOffice for PDF export.
Desktop Word, PowerPoint and Excel remain unverified.

## Ledger and Quire

Reviewed on 2026-12-13 and 2026-12-14 in Chromium 156 on Linux. The weekly report
trial used eight fictional service tickets, a linked summary sheet and a two-page
brief. Both P0 issues and all four P1 issues are fixed.

### Repeatable checks

| Priority | Action | Expected result |
| --- | --- | --- |
| P0 | In Ledger, select G2 with `=D2*E2`, rename the sheet with Enter and click another cell. | G2 still evaluates to 855. The total is 3,965. One Undo reverts the rename. |
| P1 | Filter to Open, select C3:C9, delete, undo, paste five owners, save and reopen. | The five visible owners change in order. Show All reveals the original three closed tickets. A paste that would run past the filtered data leaves the totals intact. |
| P1 | Add a ninth ticket for 140, select D2:D10 and sort by hours. | Sort Warning offers A1:G10 by default. Sorting whole records keeps the total at 4,105 through Undo, Redo and reopening. Sorting D2:D10 alone requires an explicit choice. Esc leaves the selection and history intact. |
| P2 | In Ledger, change D3 from 8 to 10 and press Ctrl+S before pressing Enter. Repeat in the formula bar. | Reopen the saved workbook. D3 contains the new entry and the cost at 85 per hour is 850. The selection stayed on D3 during the save. |
| P0 | In Quire, drag across two regions and owners in a six-row, seven-column table. Copy into Ledger and a new paragraph in Quire. Repeat with Table ▸ Select ▸ Row. | Both destinations receive four cells, or seven for the selected row. Plain text, HTML and the rich copy agree. Unselected notes stay out of the clipboard. |
| P1 | Copy a two-by-two block in Ledger, select four cells in reverse order in Quire and paste. Undo, redo, save and reopen. | Four cells change in place. The widths, surrounding cells and second table stay intact. There is no nested table. Incompatible selections leave the document unchanged. |
| P1 | Copy a Quire title, then a Ledger summary. Paste with Ctrl+V, undo and click Paste. | Both commands insert the latest summary. If clipboard access is denied, the button suggests Ctrl+V and leaves the document unchanged. |

Ten regression tests reproduced the original failures on `9463df8`. The follow-up
Ctrl+S test failed on `0585ff0` and now checks the saved XLSX and its formula results.
The sort checks failed on `684e0e9`. Before the fix, sorting just the hours silently
changed the total from 4,105 to 4,080. After expanding, all nine records and their
cost formulas stayed together in the saved XLSX and the summary still showed 4,105.
The checks live in
`tests/ledger/editing.test.js`, `tests/ui/ledger.test.mjs` and `tests/quire/editing.test.mjs`.
The two original workbooks, the sorted workbook and the brief passed package and
Open XML SDK validation. LibreOffice opened all four and exported them to PDF.
Desktop Excel and Word remain unverified.

### P2 items, closed on 2026-12-18 (Lead)

- [x] In Quire, applying a heading after a manual page break leaves the preceding note unchanged.
  A page break now ends its paragraph (Ctrl+Enter and Insert ▸ Break), as in Word 2013 and later.
  Check: type a note, press Ctrl+Enter, type a title and apply Heading 1. Only the title changes.
  Three Undos bring back the note alone.
- [x] Both apps clear the modified flag when Undo or Redo returns to the saved state, and so does
  the unsaved version kept for recovery (it held changes the document no longer has; Lectern left
  that one behind too). Check in each app: edit, undo, close: no question. Edit, save, edit, undo:
  clean. Undo once more: changed again. Redo: clean. A change Undo does not take back (Track
  Changes, a password, protection) keeps the document changed whatever the history does.

### Found on the way (2026-12-18), all fixed

| Priority | Failure | Now |
| --- | --- | --- |
| P1 | In Quire, OK in the chart dialog discarded every change since the first commit: a chart could only ever hold the sample data. | Data, type, title, legend and colours are applied and saved. A chart from a file can be edited too and is then written from the model, by the writer Lectern uses (now `common/chart-write.js`). |
| P2 | Insert ▸ Chart followed by Cancel left a sample chart behind, in Quire as in Lectern. | The chart arrives with OK, as one undo step. |
| P2 | A new chart set to Radar, Filled Radar, Bubble, 100% Stacked Bar or 100% Stacked Area was drawn as clustered columns until the file was saved and opened again, in both apps. Quire also saved those types as columns. | Choosing one of them moves the new chart to the model of charts from files, which draws and saves the type. |
| P2 | In Quire, a paragraph with space before stood too low after a manual page break in Word 2007 and 2010 layout, which is the layout of Quire's own new documents: 12 pt for a Heading 1. A paragraph that begins with the break had the opposite fault. | Follows Word 2016's prints of the four places a break can stand, in three layout modes (`tests/quire/page-breaks.test.mjs`). |
| P2 | In Quire, setting a password to open did not mark the document as changed (`A().dirty` never existed), so closing lost it without a question. | It does (`D.markChanged`). |

Word 2016 on the test VM opened every file of this round without a repair prompt: a document
with seven charts made in Quire, six corpus documents whose first chart was edited in Quire, and
24 page-break documents. LibreOffice converted the chart documents too. The Open XML SDK
validator was not run: there is no .NET runtime on this machine any more.

- [x] The chart writer did not write axis titles, so a chart from a file lost them when it was
  edited, in Quire as in Lectern. It writes them now, as the file had them (text, size, weight,
  colour, direction); Word 2016 opened three edited corpus documents with their axis titles in place.
- [x] ~~Quire's Heading 1 block is about 2.6 pt shorter than Word 2016's in the page-break prints.~~
  Not so: the 93.4 pt was the top of Quire's letters and the 95.98 pt the top of Word's text box,
  which stands 2.6 pt lower on every line of 12 pt Times New Roman. Measured from the first line of
  a page, as the page-break test measures, the paragraph after a Heading 1 stands 21.40 pt down in
  Quire and 21.38 pt in Word.

The page counts of the Word-saved corpus before and after the page-break change
(`tools/quire-pages.mjs --compare`): 2,289 files counted both times, one changed, from 7 pages to
Word's 6. 2,146 now show Word's stored count (2,145 before).

### Keyboard trials (2026-12-18, Lead)

Everyday tasks done with real keys and clicks only: a sales table with totals, formats, a filter
and a chart in Ledger; a letter with a list, a table, a header and page numbers in Quire.

| Priority | Failure | Now |
| --- | --- | --- |
| P1 | In Ledger, a record typed along a row with Tab and ended with Enter left the pointer under the last column, so every new row began with Home or the mouse. | Enter after tabbing starts the next row in the column where the tabbing began, as in Excel. |
| P1 | In Quire, after Replace All and its message the keyboard was in the page, not in the dialog: the first letter of the next search replaced the selected text. | The dialog has the keyboard again. |
| P2 | A dialog that opens on a drop-down did nothing on Enter (Insert ▸ Page Numbers; any dialog while a drop-down had the keyboard), in all three apps. | Enter presses the default button, as in Office. With the drop-down's list open it picks from the list. |
| P1 | In Ledger, a click on a cell while a chart was selected took the cell two rows below: the Chart toolbar left at the press and the sheet moved up under the pointer. A double-click on a cell of a list from outside it did not open the cell: the List toolbar came between the two clicks. | The toolbars that follow the selection wait for the press (and a double-click's time after a click), in Ledger and Quire as in Lectern. |
| P1 | In Quire, a click in the text while a picture was selected could put the caret a line or two lower, or at the end of the document, and a double-click selected another word. | The same wait. |
| P1 | Ledger's Chart Wizard read a table with two columns of text (Item, Region, Units) as if Region were numbers: a series of zeros. A column of dates became a series of day numbers, an XY chart of two columns of numbers two series over 1, 2, 3, and of a multiple selection (labels and one value column picked with Ctrl) only the last area counted. | The wizard reads a range as Excel does, for the ranges measured on Excel 2016 (`tests/ledger/chart-range.cases.js`: 70 then, 82 after the review below; 22 of them were right before). Label columns of several levels are saved as Excel saves them. |

Excel 2016 on the test VM opened the four workbooks of the chart round without a repair prompt (label
columns of two levels, heading rows of two levels, dates as categories both ways, XY with numbers and
with text for X) and drew the levels as levels.

Checked and found right: the caret after Insert ▸ Page Numbers and after a paste, AutoComplete from
the column, AutoSum, the fill handle, a double-click on a column border, lists started by typing
`1.` or `*`, Tab between table cells and a new row from the last one.

- [x] The contextual toolbars still moved the document when they came and went, after the press. The
  decision was there already (todos/UI_MOUSE_LOGIC_IMPROVE.md, T1, the user on 2026-10-13: float
  them, as Office 2003 does). They float now, in all three apps (2026-12-19, docs/suite.md, Toolbars):
  the document stays where it is, and the last `todo` of the UI suite passes. (The RTL table test's
  failures in parallel runs had another cause: Lectern, Verification.)
- [ ] A chart's categories of several levels are drawn joined on one line ("2025 Q1"), not as levels.
- [ ] The Chart Wizard has no Series tab in step 2 (names, values and category labels per series).
- [x] In Quire, a list ended with Enter on an empty item left `num: { id: 0 }` on the paragraph as
  direct formatting, and on every paragraph typed after it, so each was saved with a "no list"
  (`w:numId` 0) that Word does not write there. A paragraph that leaves its list now says nothing,
  unless its style numbers by itself (`tests/quire/editing.test.mjs`).

### Review of the batch (2026-12-18 and 19, Lead with two read-only reviewers)

Two reviewers read the uncommitted diff of this batch; each finding was reproduced before it was
fixed. Two of the faults were older than the batch.

| Priority | Failure | Now |
| --- | --- | --- |
| P1 | In Quire, a letter typed on a page whose first paragraph has space before brought that space back: the whole page's text jumped down (24 pt in the trial) until the next full layout. On every page the text had run over to, in the last commit already; the page-break change of this batch added the pages a page break starts. | A page laid out again by itself starts as it did in the full layout (`tests/quire/page-breaks.test.mjs`). |
| P1 | On the web, the copy of a file in Recent Files could go back to what it was before a save: a picture of the page or an unsaved version that was being written during the save read the entry first and wrote it back afterwards. Older than the batch; the batch added one more such writer. | An entry is read and written in one transaction (`tests/desktop/host.test.mjs`). An unsaved version still under way at a save is dropped when it lands. |
| P2 | Print ▸ Options...: the keyboard stayed on the Options... button under the new dialog, so each Enter opened one more Options dialog. Any dialog that opens on a tab other than its first, in all three apps. Older than the batch. | A dialog opens with the keyboard in its first box that can take it, else on its default button. |
| P2 | In Ledger, a password to open set in Options no longer counted as a change once Undo came back to the saved cells (the batch's new modified flag). | It does. |
| P2 | In Quire, the layout mode in Options ▸ Compatibility changed while the dialog was open, so Cancel kept it; Undo then forgot it as a change. Removing the password to open marked nothing. | The mode changes with OK. Both are changes Undo does not take back. |
| P2 | In Ledger, a Tab run was still alive after the arrows went away and came back to the same cell: Enter then jumped to the column where the tabbing began. | Any change of the selection ends the run. |
| P2 | The Chart Wizard, with label columns picked apart (A and C, then the values): six categories for three points. | Excel's rule, measured: the labels are a block of the sheet from the first one on (A and B). 12 more ranges, 82 in all; Excel was asked again, 82 of 82. |
| P3 | A chart's point with its labels' first column hidden lost every label; a series of one value read any row or column of labels as the levels of its one point. | A hidden column takes one level away, a hidden row one point; with every label hidden the points are numbered. Labels are levels of one point only where they lead to the value. |
| P3 | The chart writer turned a vertical axis's title upwards also where the file had left it level (the simple model's `axTitleYHoriz`). | Written level. |

Not changed: found text in Lectern's notes is marked with the browser's highlight ranges, as found
text on a slide is, and shows nothing in a browser without them (none of today's).

### Second review (2026-12-19, Lead with two read-only reviewers)

Of what was written after the first review: the floating toolbars, and the fixes above. Each
finding was reproduced before it was fixed; three faults were older than the batch.

| Priority | Failure | Now |
| --- | --- | --- |
| P1 | In Ledger, the floating Chart and List toolbars could not be used: their layer hung inside the grid, which takes every press as one on a cell, so Chart Type deselected the chart and took the cell under the toolbar. From this batch's floating toolbars; no test pressed a button on one. | The layer hangs beside the grid's box (`tests/ui/ledger.test.mjs`). |
| P1 | In Lectern, a click on a table or a diagram as wide as the slide still moved the slide: the task pane that follows the selection came beside the slide where it would cover the object (since 2026-11-05). The default table and diagram on a 16:9 slide do that in a 1280 px window: the slide went 73 px left and 32 px down and shrank. | In Lectern and Quire no selection changes the size of the document's area: the pane comes only where it can float beside the object, and one beside the document stays when the object is no longer selected (`tests/ui/lectern.test.mjs`). Lead's reading of T1 in `UI_MOUSE_LOGIC_IMPROVE.md`, for the user to confirm. |
| P2 | Changes the user chose not to keep came back in Recent Files as a file never saved, when their unsaved version was being made at that moment. Older than the batch. | Not written (`tests/desktop/host.test.mjs`). |
| P2 | A floating toolbar that came while another showed lay over it (Picture over Header and Footer in a header, List over Chart). One that came in the ribbon look stood at the top left after the look went back. One for a table drawn taller than its frame stood over the table's lower rows, where it stopped a drag across the cells. | Each stands clear of the others and of the object as it is drawn, and finds its place again when the area changes; a drag across cells goes on under a toolbar. |
| P2 | In Ledger, a Tab run went on on another sheet: Enter there jumped to the column where the tabbing began on the first one. | The run belongs to its sheet. |
| P3 | Quire's Options closed with OK set a layout mode the list does not have to Word 2003. | Left as the file has it unless another is chosen. |
| P3 | In Lectern, a change in the speaker notes (typed, replaced, from Spelling) was not kept for recovery until something on a slide changed too. Typing: older than the batch. | Kept. |
| P3 | With "Task pane follows the selected object" off, a new diagram's pane came floating over the slide and never left. | It comes beside the slide, as before the batch. |
| P3 | The wheel over a floating toolbar did nothing, and with Ctrl zoomed the browser's page. In Quire's Full Screen the first toolbar lay under the Close Full Screen button, and at 75 % the Header and Footer toolbar lay over the header. | The wheel is for the document under it; the toolbar stands under the button, and below the header or footer that is being edited. |

Asked of Excel 2016 on the way: an XY chart from a range with two label columns (`c:xVal` with
`c:multiLvlStrRef`) opens without a repair.

Found, not changed:

- [ ] Ledger draws a bar chart's two axis titles the other way round from what it saves: `XC.toXml`
  gives `axTitleX` to the category axis, the drawing puts it under the plot. Older than the batch.
- [ ] In the lite edition Ledger's and Lectern's toolbars that come with the selection are not
  turned off in its settings as Quire's are (`desktop/src/settings.rs`), so they come there too,
  floating now where they took a row before. For the user to decide.

### What the batch was checked with (2026-12-19)

- The whole UI suite (`node tools/ui-full.mjs`, real input): 641 passed, 0 failed, 0 todo, on the
  working tree, which also held the Ledger Sort Warning change of another session, not committed with
  this batch (two of the 641 are its tests). `node tools/quick.mjs`: its nine UI groups passed; of its
  808 Node tests one failed, the RTL table test, for the reason under Lectern, Verification (the
  test's own, fixed there); with that fix the 808 passed three times running.
- Saves and models against the last commit over the corpora (`tools/unchanged.mjs`, on the tree
  before the floating toolbars, which touch no reader or writer): Quire 2,902 files and Ledger 951,
  no difference; Lectern 844 decks, every save the same, and 34 decks' models differ only by the
  placeholder link now kept on 146 tables and charts. Every 40th file again later: no difference.
- Excel 2016 on the test VM: the 82 chart ranges read as the cases say; the workbooks with label
  columns picked apart and with an XY chart over two label columns open without a repair. Word
  2016 and PowerPoint 2016: the files named in the sections above.
- Esc in a slide show in a headed Chromium, with real key presses (Lectern, P2 items).
- Not checked: full screen and Esc in the desktop hosts; the Open XML SDK validator (no .NET
  runtime on this machine); the lite edition (not built).

## Lectern

Reviewed on 2026-12-13 in Chromium 156 on Linux, using the Classic look.
The two editing trials found three P0 and five P1 issues. All eight are fixed.
The follow-up also fixed keyboard selection of multiple slides. Five P2 items remain.

### P2 items, closed on 2026-12-18 (Lead)

- [x] **Redo survives a Replace All that finds nothing.** The search runs first and records a
  step only when it finds the text, so the file stays clean and Redo stays.
- [x] **Cancelling chart insertion leaves no sample chart.** The chart arrives with OK, as one undo
  step, and takes the content placeholder's place when it was started from one. Cancel, Esc and the
  dialog's close box leave the slide, the placeholder, the selection and the history alone.
- [x] **Ctrl+M in the speaker notes gives the keyboard to the new slide.** The notes of the new
  slide stay empty. What is typed next is its title: with nothing selected, typing starts the first
  empty text placeholder of the slide, as in PowerPoint.
- [x] **The scope of Replace All is said.** Chart data stays out of it, as in PowerPoint: replacing
  there would turn a chart from a file into one written from Lectern's model. After Replace All the
  message says how many charts hold the text and where to change it (Edit Chart Data).
- [x] **Esc ends a full-screen show at the first press.** Chromium leaves Esc to the page in full
  screen (keyboard lock), so the show's own key handler gets it: the pen first, then the show.
  Where a browser takes the key to leave full screen, leaving full screen stands for it. With the
  key left to the page, a show brought out of full screen another way (F11, the browser's button)
  goes on in the window: the whole UI suite found that the first version ended it there too
  (`tests/ui/hyperlinks.test.mjs`, which `tools/quick.mjs` now runs after a change to the show).
  - [x] Seen in a headed Chromium 156 (2026-12-19; a virtual display with a window manager, the keys
    sent through the X server): the first short Esc ends the show and leaves full screen; with the
    pen out it puts the pen away and the next one ends the show; F11 leaves full screen and the
    show goes on in the window.
  - [ ] Still to see in the desktop host (WebView2, WKWebView, WebKitGTK).

### Found on the way (2026-12-18)

- [x] **P1: Replace All inside IntelliArt did not last.** It changed the drawn shapes but not the
  diagram's items, so the old text came back when the diagram was laid out again, and PowerPoint,
  which lays out from the data, showed the old text. Replace All now changes the items.
- [x] **P1: a second Enter in Find replaced the found word.** Find Next gave the keyboard to the
  slide's text, so the next Enter, meant as Find Next again, put a new line in place of the word
  just found. The dialog now keeps the keyboard, the found text is shown selected, and closing
  the dialog leaves it selected for typing.
- [x] **Find and Replace skipped speaker notes.** PowerPoint searches them, and Replace All in a deck
  that is reused each quarter left the old words in the notes without saying so. They are searched
  now, after each slide's shapes: a find is marked in the notes pane, Replace and Replace All keep the
  notes' formatting, and Ctrl+F and Ctrl+H work from the notes pane (the browser's own Find opened
  there).
  - [x] Spelling left the notes out. It goes on from a slide's text to its notes now (2026-12-19):
    the word is marked in the notes pane, and changed in its own formatting
    (`tests/lectern/editing.test.mjs`).
  - [x] From the review (2026-12-19): after the last Replace the message that nothing more was
    found gave the keyboard to the slide, so the next search was typed into the text; Find opened
    from the notes pane and closed on a place in a slide lost that selection; Find and then its
    Replace... button skipped the place just found in the notes. All three fixed
    (`tests/ui/lectern.test.mjs`).
- [x] **Ctrl+Enter did nothing while typing in a placeholder.** It only worked with the placeholder
  selected, so title, Ctrl+Enter, text needed Esc in between. It goes on to the next text
  placeholder now, and after the last one makes a new slide.
- [x] **After Insert ▸ Table the first words typed went nowhere.** The caret was put in the first
  cell and the closing dialog then gave the keyboard back to what had it before. A dialog whose
  button started typing in the document leaves the keyboard there.
- [x] A chart or a table in a content placeholder came back from a save as a loose object: the
  file kept its placeholder link, the reader dropped it. A change of layout then left it where it was
  and put an empty placeholder under it. They are read with their link now, as pictures are, and go
  along with the placeholder (40 corpus decks have such frames). PowerPoint 2016 opened a deck with a
  chart and a table in placeholders, also after a change to a text layout, without a repair prompt.

### Fixed in the two trials

| Priority | Original failure | Verified behaviour |
|---|---|---|
| P0 | Pasting a 3 × 4 block into a chart left eleven sample numbers | All twelve values survive reopening. Invalid or oversized blocks leave the datasheet untouched. |
| P0 | Inserting an Outline title shifted other titles away from drawings and notes | Existing slides keep their identities, bodies, notes and objects. |
| P0 | Delete immediately after a cross-slide paste removed the slide | The pasted object receives the keystroke. Undo restores the object. |
| P1 | Spreadsheet data filled only the first table cell | A rectangular paste fills logical cells, including a reverse selection. Undo and Redo restore the data and selection. |
| P1 | Switching from two columns to one and back lost formatting and stacked boxes | Populated slots survive the round trip, including a save between layout changes and a slide with only the right column filled. |
| P1 | Backspace after inserting a picture edited the obscured title | The picture takes focus and the title stays intact. |
| P1 | Cutting and pasting a destination slide broke links to it | A move in the same open presentation keeps the target. A further paste makes a separate copy. |
| P1 | Duplicating a body box flattened 32/28 pt bullets to 18 pt | Copies keep list styles. A matching empty slot receives a paste once, without an overlapping prompt. |

### Repeatable checks

Build a six-slide weekly review with a cover, highlights, a regional table,
a weekly chart, decisions with speaker notes and a screenshot. Link the
highlights title to the chart. Use a copy for each sequence.

1. **Slide identity and references.** Insert a title after Highlights in the
   Outline. Cut the chart slide and paste it after the cover. Undo and redo
   both operations, save and reopen. The chart moves from slide 4 to 5 to 2.
   Click the link during playback and check the notes and screenshot as well.
2. **Focus and selection.** Copy a picture, click another thumbnail, paste
   and press Delete. Check the slide count. Select several thumbnails with
   Shift+Down, shrink with Shift+Up, then copy and paste the range. The entire
   pasted group should remain selected.
3. **Formatting inheritance.** Type and change list levels at the start,
   middle and end of items. Join and split paragraphs, replace a cross-paragraph
   selection with an IME and edit a mixed-format line in the Outline. Compare
   the live text, toolbar and reopened file. In a crowded column, entering
   and leaving text editing without typing must preserve the saved font scale.

The initial text trials also covered imported slides whose local sizes differed
from the master. The new subitems matched their peers at 24 pt in `typical.pptx`
and 14 pt in `60810.pptx`. See [Lectern editing behaviour](../docs/lectern.md#editing-text).

### Verification

The baseline was `b2fbc10`. Run the focused checks from the repository root.

```sh
node --test --test-concurrency=1 tests/lectern/editing.test.mjs tests/ui/lectern.test.mjs
node --test --test-concurrency=1 tests/lectern/tables.test.mjs
```

- [x] All five groups in `node tools/quick.mjs` passed. The final focused runs
  passed 54 Lectern UI tests and 90 serial checks.
- [x] Five edited presentations passed the package checks and Open XML SDK
  validation. LibreOffice opened and exported all five to PDF.
- [x] The intermittent RTL table drag-selection failure in parallel runs of
  `tests/lectern/tables.test.mjs` (the expected rectangle was sometimes empty; the serial run
  passed), explained on 2026-12-19. The page is not the tab in front for long: when another test
  file opens its tab between the test's press and its release, the page loses the focus and is
  hidden, and a drag ends there by design (`ui.drag`: a lost focus cancels it). Opening a tab in
  the middle of the drag reproduced it every time. The test's tab now behaves as the one in front
  (`Emulation.setFocusEmulationEnabled`, as the UI tests' tabs do).
  Two more ways to the same failure turned up on the way, both in the app and both gone. The Tables
  and Borders toolbar comes 450 ms after the first click, between two of the test's steps when the
  machine is busy: in its row above the slide it moved the slide down, so the drag began a row off
  (it floats now). Floating, it stood clear of the table's frame only, and this table is drawn
  taller than its frame, so it lay over the second row, where the drag took its cell from the
  topmost element at the pointer (the toolbar stands clear of the table as drawn, and a drag across
  cells goes on under a toolbar). (One failure on 2026-12-18 had a fourth cause, in that day's
  batch: the shared press guard ran the held toolbar update before the drop. Fixed in `ui.pressOn`.)
- [ ] Check the edited presentations in desktop PowerPoint, including repair
  prompts, slide jumps, notes, list formatting and chart values.
