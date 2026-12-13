# VibeOffice usability

## Ledger and Quire

Reviewed on 2026-12-13 in Chromium 156 on Linux. The weekly report trial used eight
fictional service tickets, a linked summary sheet and a two-page brief. Both P0
issues and all three P1 issues are fixed.

### Repeatable checks

| Priority | Action | Expected result |
| --- | --- | --- |
| P0 | In Ledger, select G2 with `=D2*E2`, rename the sheet with Enter and click another cell. | G2 still evaluates to 855. The total is 3,965. One Undo reverts the rename. |
| P1 | Filter to Open, select C3:C9, delete, undo, paste five owners, save and reopen. | The five visible owners change in order. Show All reveals the original three closed tickets. A paste that would run past the filtered data leaves the totals intact. |
| P2 | In Ledger, change D3 from 8 to 10 and press Ctrl+S before pressing Enter. Repeat in the formula bar. | Reopen the saved workbook. D3 contains the new entry and the cost at 85 per hour is 850. The selection stayed on D3 during the save. |
| P0 | In Quire, drag across two regions and owners in a six-row, seven-column table. Copy into Ledger and a new paragraph in Quire. Repeat with Table ▸ Select ▸ Row. | Both destinations receive four cells, or seven for the selected row. Plain text, HTML and the rich copy agree. Unselected notes stay out of the clipboard. |
| P1 | Copy a two-by-two block in Ledger, select four cells in reverse order in Quire and paste. Undo, redo, save and reopen. | Four cells change in place. The widths, surrounding cells and second table stay intact. There is no nested table. Incompatible selections leave the document unchanged. |
| P1 | Copy a Quire title, then a Ledger summary. Paste with Ctrl+V, undo and click Paste. | Both commands insert the latest summary. If clipboard access is denied, the button suggests Ctrl+V and leaves the document unchanged. |

Ten regression tests reproduced the original failures on `9463df8`. The follow-up
Ctrl+S test failed on `0585ff0` and now checks the saved XLSX and its formula results.
The checks live in
`tests/ledger/editing.test.js`, `tests/ui/ledger.test.mjs` and `tests/quire/editing.test.mjs`.
Two saved workbooks and one saved brief passed package and Open XML SDK validation.
LibreOffice opened all three and exported them to PDF. Desktop Excel and Word remain unverified.

### Open P2 items

- [ ] Ledger should warn before sorting a single column within a larger record set.
- [ ] In Quire, applying a heading after a manual page break should leave the preceding note unchanged.
- [ ] Both apps should clear the modified flag when Undo or Redo returns to the saved state.

## Lectern

Reviewed on 2026-12-13 in Chromium 156 on Linux, using the Classic look.
The two editing trials found three P0 and five P1 issues. All eight are fixed.
The follow-up also fixed keyboard selection of multiple slides. Five P2 items remain.

### Open P2 items

- [ ] **Preserve Redo when Replace All finds nothing.** Save, make an edit, undo it,
  then replace a term that is absent. The file becomes dirty and the redo stack
  disappears. Check that the file stays clean, Redo still restores the edit and
  opening another file does not prompt to save a change that never happened.
  Start in `public/lectern/js/dialogs.js` at `replaceAll`. Popping the undo entry
  after the search cannot recover the history cleared by `L.hist.push`.
- [ ] **Cancel chart insertion without leaving sample data.** On a saved slide,
  insert a chart and choose Cancel. Repeat with Esc. A sample chart remains.
  Check that both exits preserve the slide, any original placeholder, selection
  and history. Confirming the dialog should insert the chart in one undo step.
- [ ] **Move focus out of speaker notes on Ctrl+M.** Type in the notes pane,
  press Ctrl+M and type the next title. It currently goes into the new slide's
  notes. Check that the new slide gets the keyboard and its notes stay empty.
- [ ] **Clarify the scope of Replace All.** Use the same region name in a table
  and a chart series. Replace All changes the table and leaves the legend alone.
  Decide whether to include chart data or explicitly describe the search scope.
  If chart data is included, verify the saved series, Undo and Redo, including
  the existing conversion notice for edited imported charts.
- [ ] **Check Esc in a fullscreen show.** Start with F5 and Shift+F5. In the
  Chromium trial, the first Esc left fullscreen and the second ended the show.
  Recheck in a headed browser and the desktop host. Verify that leaving a show
  restores the current slide and that Esc can still cancel the pen or a menu.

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
- [ ] Investigate the intermittent RTL table drag-selection failure in parallel
  runs of `tests/lectern/tables.test.mjs`. The expected rectangle was sometimes
  empty. The serial run passed.
- [ ] Check the edited presentations in desktop PowerPoint, including repair
  prompts, slide jumps, notes, list formatting and chart values.
