# Lectern — Web Edition

A presentation editor modeled on PowerPoint 2003, written in plain HTML and vanilla JavaScript with no frameworks and no build step. It opens and saves real `.pptx` files. In the suite's Paper 2016 look (Themes on the Start Center, or Tools ▸ Options ▸ General ▸ Theme) a ribbon with PowerPoint 2016's tabs (Home, Insert, Design, Transitions, Animations, Slide Show, Review, View and the tool tabs) takes the place of the menus and toolbars.

Open https://vibeoffice.work/lectern/ (to run it locally, see [testing.md](testing.md)). The app is `public/lectern/`; every path below is relative to it, except `tools/`. It runs in any modern browser (Chrome, Edge, Firefox, Safari). Everything runs locally; nothing is uploaded, including the passwords of protected presentations.

Choose **Cast to TV** from **File**, beside **Print Preview** on the Standard toolbar, or just below **View Show** in the **Slide Show** menu. In Paper 2016 it is also on the **Slide Show** tab in **Start Slide Show**. During a show, use the slide show popup menu. In the web edition the command explains casting and offers **Download** for the desktop app or **Later** to return to the presentation.

The desktop app fits the whole slide into a centred 1280 × 720 picture on a local DLNA MediaRenderer, regardless of editor zoom. **Direct stream (MPEG-TS)** sends six pictures per second. Clear it to use HLS if your TV cannot play the direct stream. During **F5** it follows the audience view, including slide changes, ink and the black or white screen. **Esc** returns the TV to the slide being edited. The red **Casting to TV Now** bar stays at the top of the presenter’s window in both views. Click the bar to reopen the controls. Check **Freeze picture** to hold the last TV picture through edits and slide changes. The bar adds **· Picture frozen** until you clear the checkbox. Speaker notes, toolbars and dialogs stay on the presenter’s screen. Choose **Stop casting** when finished.

## What's in the box

| File | Responsibility |
|---|---|
| `index.html` | Window chrome CSS, slide rendering styles, script order |
| `../common/core.js` | Utilities, colors, fonts, file I/O, media store, PDF entry point (shared, see docs/suite.md) |
| `../common/pdf.js`, `../common/pdftext.js` | Loaded on PDF export: writer, word/link geometry with transforms, slide destinations and title bookmarks |
| `../common/sha.js`, `../common/crypto.js` | Password-protected presentations: ECMA-376 Agile and Standard encryption (AES, SHA-1/SHA-2), read and write |
| `../common/zip.js` | ZIP reader/writer (CompressionStream with a pure-JS inflate fallback) |
| `../common/xml.js`, `../common/opc.js`, `../common/opc-order.js` | Shared OOXML part, relationship and content type lookup, preservation graph, identities, namespace capture and schema order |
| `../common/presets.js`, `../common/geometry.js` | AutoShapes: the 187 presets drawn from DrawingML's definitions, with their adjust handles and text rectangles; connectors; the 40 text warps (LettersArt); the 54 preset pattern fills (shared with Quire and Ledger) |
| `js/designs.js` | Imported master/layout library, selective design changes and independent design copies |
| `js/properties.js` | Shape/text properties, tags, actions and transitions retained until their owning property changes |
| `js/model.js` | Presentation model, 15 design templates, 21 slide layouts, undo history. `M.revive` and `M.reviveDesign` restore dictionaries keyed by design and layout IDs after copying or restoring a presentation. |
| `js/render.js` | DOM/SVG renderer for slides, fills, patterns, gradients, WordArt |
| `../common/metafile.js` | WMF/EMF player, so old clip art, logos and pasted Excel/Visio graphics display |
| `../common/numfmt.js` | Excel number formats (dates, currency, percentages, sections) for chart axes and data labels, including localized `aaa`/`aaaa` weekday names (docs/ledger.md, Formulas and calculation) |
| `../common/charts.js` | Chart model, the PowerPoint 2003 look for charts made here, datasheet and chart options dialog (17 chart types with `chart-draw.js`) |
| `../common/chart-write.js` | The chart part written from the chart model, for charts made or edited here (`L.chart.xml`), shared with Quire; `js/pptx-write.js` hands it Lectern's colour, fill and line writers |
| `../common/chart-read.js`, `../common/chart-draw.js` | Reading and drawing of charts that come from PowerPoint 2007 and later (see *Charts* below), shared with Ledger and Quire; `js/pptx-read.js` hands them Lectern's DrawingML readers and its colours, fills, dashes and theme fonts (`L.chart.paint`) |
| `../common/ui.js`, `../common/search.js`, `../common/icons.js`, `../common/clipart.js`, `../common/looks.css`, `../common/ui.css` | Menus, command bars, combo boxes, dialogs, color pickers, tooltips, Search commands |
| `js/ribbon.js`, `../common/ribbon.js` | The Paper 2016 look's ribbon: PowerPoint's tabs and groups over Lectern's commands ([suite.md](suite.md#the-ribbon)) |
| `../common/scout/` | Scout, the assistant: Help ▸ Show the Assistant ([suite.md](suite.md#the-assistant-scout)) |
| `js/editor.js` | Slide editing surface: select, move, resize, rotate, crop, draw, grid |
| `js/textedit.js` | Rich text editing, bullets, levels, AutoCorrect, tables |
| `js/dialogs.js` | Font, Bullets, Format AutoShape, Fill Effects, Header & Footer, Options (with Security), etc. |
| `js/panes.js` | Slides/Outline tab, notes, sorter, notes page, print preview, task panes (the selected object's Picture, Table or LettersArt Tools; docs/suite.md) |
| `js/slideshow.js` | Full-screen show, 58 transitions, 50+ entrance/emphasis/exit/motion-path effects, pen, rehearse timings; a hyperlink clicked in the show shows its address to copy, never opens (docs/suite.md, Hyperlinks) |
| `js/preserve.js` | Lectern's ownership rules for the shared writer, slide, media and tag usage, settings merges, playback, property invalidation and clipboard dependencies |
| `js/comments.js` | Legacy/modern comment ownership, author dependencies, copied identities and anchors |
| `js/diagram.js`, `js/smartart-io.js`, `../common/smartart.js` | IntelliArt (SmartArt): the diagram object, gallery, text pane, Diagram toolbar and SmartArt Tools; its SmartArt parts; the layout engine (see *IntelliArt (SmartArt)*) |
| `js/frames.js` | Opaque frame membership, geometry, diagram/VML dependencies and preview clipboard transport |
| `js/pptx-read.js` | PresentationML import (themes, masters, layouts, placeholders, table styles, charts, SmartArt, custom geometry, animations; repairs damaged packages) |
| `js/pptx-write.js` | PresentationML export (validated against the OOXML schema) |
| `js/commands.js` | Every menu/toolbar command |
| `js/app.js` | Application wiring, keyboard shortcuts, clipboard, sample deck (Harbor & Pine Coffee, 16:9 on the Evergreen design: a title picture drawn with shapes, figure cards, a chart, a table, a shape timeline, a Funnel, builds) |
| `js/templates.js` | Content templates (Project Status Report, Team Meeting, Lesson, Event Announcement) for the Start Center and File ▸ New |
| `tests/lectern/` | The real-file test harness described below |

## Opening

File ▸ Open, drag a file onto the window, or *Open a presentation* in the Getting Started pane. `.pptx`, `.pptm`, `.ppsx`, `.potx` and their macro variants open; Strict Open XML files open too. Damaged packages are repaired where possible. PowerPoint 97-2003 files (`.ppt`, `.pps`, `.pot`) are converted on opening to the `.pptx` PowerPoint would write (slides, masters and layouts, notes, colour schemes, text, pictures, shapes and connectors, tables, hyperlinks and actions, headers and footers, transitions, animations and paragraph builds, sounds and movies); a message names what wasn't converted, and Save asks for a `.pptx` name (`.pptm`, `.ppsm` or `.potm` when it has macros: its VBA project is kept whole, never run; both readable ones in the corpus). A presentation with a password to open asks for it (RC4 CryptoAPI encryption, as PowerPoint 97-2003 wrote it), again after a wrong one, and is saved encrypted with it, as PowerPoint keeps it on Save As.

Strict inputs save as standard Transitional OOXML (recorded, not shown). Same-format
saves retain the macro, template or slideshow variant and any opening password.

**Fit to Window** keeps the slide centred as the editing pane resizes, including on displays with fractional scaling. At a fixed zoom, each axis scrolls when the slide needs more room.

A picture's brightness and contrast (and Washout) are drawn as PowerPoint draws them: on a grey ramp
under 7 settings, Lectern's greys agree with PowerPoint 2016's within 1 of 255 (`L.lumFilter`, shared
with Quire).

East Asian text is drawn with the run's East Asian font (`a:ea`, or the theme's for the presentation's
language), and a run's font change keeps its `a:ea`. Blank presentations, templates and the
sample use the [UI language’s default font](i18n.md#defaults-for-new-documents) for both
headings and body text, including Latin letters and numbers. Changing the slide design
keeps the first selected slide's theme fonts and preserves direct text formatting.

**Password-protected presentations** ask for the password, as PowerPoint does, and say so when it is wrong. Decryption happens in the browser (Agile encryption from Office 2010 on, Standard encryption from Office 2007). A presentation opened with a password is saved with the same password; Tools ▸ Options ▸ Security sets, changes or removes it (AES-256 with SHA-512, the scheme PowerPoint 2013 and later use).

## Editing text

In a bulleted or numbered list, **Tab** moves the current item one level deeper and
**Shift+Tab** moves it back. Both work anywhere in the item and on selected paragraphs.
In the middle of plain text, Tab inserts a tab character and Shift+Tab removes one
immediately before the caret. In tables the keys move between cells.

**Enter** starts another paragraph and **Shift+Enter** adds a line break in the current
one. Joining two paragraphs keeps the first paragraph's level. When editing a list,
Lectern uses the master and the shape's list styles. Some imported slides specify
sizes on every run. If at least two distinct, uniformly sized paragraphs at a level
agree and no other uniform paragraph at that level disagrees, Lectern uses that size
for the level in this text box. Individual size overrides and emphasis stay on the
text. Changing levels in the Outline uses the same rules.

For placeholders set to shrink text on overflow, Lectern measures the wrapped lines
while you edit. It tries font scales in five percentage point steps down to 25%.
Opening and leaving a text box without editing it keeps the saved scale.

Copying text between slides in the same Lectern window keeps the runs, paragraph
breaks and soft breaks. Paste a list into an empty paragraph to keep all its levels.
Plain text pasted from another application uses the destination formatting.

Duplicating or copying a whole text placeholder keeps the source's list levels,
including bullets, indents and sizes. A paste into another slide fills a matching
empty slot at the same position and size. Otherwise it creates a standalone box.
When the new layout lacks a slot for an occupied column, Lectern keeps the boxes
in place. Switching back reuses them, including after saving and reopening.

In the Outline, **Enter** on a title inserts a slide without separating the existing
slides from their text, notes and drawings. Cutting and pasting a slide within the
same open presentation moves it and keeps links to it. Pasting again makes a copy.
After you paste an object or insert a picture, the keyboard acts on that object.
The toolbars that come with the selection (Picture, Tables and Borders, LettersArt, Diagram)
float over the slide area, as in PowerPoint 2003, so the slide stays where it is when they
come and go: drag one by its title, and it comes back where it was left
(docs/suite.md, Toolbars). A drag across a table's cells goes on under one.
The task pane that comes for a selected picture, table, LettersArt or diagram comes only where it can
float beside the object: a click on a table or a diagram as wide as the slide brought the pane beside
the slide, which moved and shrank under the pointer.
In the Slides pane, **Shift+Up** and **Shift+Down** extend or shrink the selection.
Pasting several slides selects them together.

With nothing selected on a slide, typing starts its first empty text placeholder, the
title of a new slide, as in PowerPoint: **Ctrl+M**, the title, **Ctrl+Enter**, the text.
Ctrl+Enter goes on to the next text placeholder while typing in one too, and after the
last one makes a new slide, so a deck can be typed without the mouse (in a text box or a
table cell the key does nothing).
Ctrl+M in the speaker notes gives the keyboard to the new slide, so the next words are
its title and its notes stay empty. Insert ▸ Table leaves the caret in the first cell.

## Text as PowerPoint draws it

Measured against PowerPoint 2016's PDFs (`tools/lectern-pictures.mjs`, `tools/lectern-vs-powerpoint.py`;
LibreOffice's TextFittingComparisonWithMSO decks, 2026-11-07, `tests/lectern/text-fitting.test.mjs`):
the space after a paragraph and the space before the next add up; a bullet doesn't make its line taller.
Shrink text on overflow (`normAutofit`) rounds the shrunk font sizes to whole points (36 pt at 92.5% is
drawn at 33 pt), takes the line spacing reduction off the percentage (90% less 20% is 70%), and leaves
spacing and indents given in points alone. Over the 134 slides of the 8 PowerPoint-made decks with shrunk
text whose sizes fall between whole points, the difference from PowerPoint's pictures fell by 41% (no slide
worse by more than 0.6 of a point of score); of 257 slides in 53 other PowerPoint-made decks, 19 came
closer and none moved away.

## Shapes and fills as PowerPoint draws them

Measured the same way over the 597 PowerPoint-made decks of the corpus that PowerPoint 2016 exports
(821 slides, 2026-11-07, `tests/lectern/drawn-as-powerpoint.test.mjs`): the summed difference from
PowerPoint's pictures fell by 11% (41 slides closer, 5 further, all SmartArt saved without its drawing, below).

* **Gradients:** a gradient of two colours (two opaque stops at 0 and 100%, or the first again around one at
  50%) blends in linear light along an S-curve, as PowerPoint's PDFs sample it (red to green is #BC8038
  halfway, not the browser's #805828); every other gradient blends straight from stop to stop, as browsers do.
  A linear gradient runs from corner to corner; a scaled one (`scaled="1"`) is laid in the unit square and
  stretched with it, so at 45° its colours change across the box's diagonal. Theme gradient fills
  (`fillRef`) stay gradients, and a theme's effect style (`effectRef`) draws its shadow.
* **Placeholders:** an empty one shows its fill and outline in thumbnails, the slide show and print, as
  PowerPoint prints a title bar left empty; one without geometry of its own takes its layout's (or master's),
  custom shapes and holes included. `numCol="1"` on a slide undoes its layout's columns.
* **Colour mapping:** a slide's own (`clrMapOvr`, a dark slide in a light deck) holds for all it shows, its
  master's background and shapes too; a chart keeps its own mapping over the slide's (LibreOffice's
  chart_pt_color_bg1 was drawn white with a black point: 317 → 0.6).
* **Outlines:** a gradient outline is drawn in its first colour, as opaque as its stops are on average (all
  clear: no line).
* **Freeforms** with several pieces fill even-odd, so holes stay holes.
* **Text warps** (`prstTxWarp`, WordArt's Transform; LettersArt here) are drawn from the standard's 40
  definitions as PowerPoint 2016 bends text (its PDF of `tools/shapes/warp-deck.py`'s 228 cells: every warp with
  one, two and three lines, small and long text, insets, anchoring and alignment). A warp fills the whole shape,
  whatever its insets and anchoring. Paths in pairs are bands (Inflate, Can Up, Plain…): the ink of their lines
  is stretched to fill each, across from the start of each path to its end and down from one to the other, the
  lines aligned within the widest. A path alone (Arch Up, Circle, Button's three) carries its lines at their size,
  as aligned along it, shrunk only when longer; it runs 0.19 em above the baseline of the line on the inside of its
  curve, the others stacked outward along parallel curves. Lines are dealt out among bands or paths as evenly as
  they go. Each glyph is bent in slices about 6 pt wide; right-to-left and joined scripts a run at a time. The
  text stays an ordinary text body, edited in place (shown straight while editing) and saved as it came; it was
  turned into one-line LettersArt before, with its sizes and colours lost. Against PowerPoint's cells, the
  differing share of painted pixels fell from 83% to 15% on average; on the 12 PowerPoint-made decks of the corpus
  with warped text, the slides' difference from PowerPoint's pictures fell from 126 to 53 (all 12 closer).
  Not drawn: 3-D text (extrusion, bevels); Arch Down text sits about 2° from where PowerPoint centres it.

## Charts

Insert ▸ Chart opens the datasheet on sample data; the chart arrives on the slide
with **OK**, as one undo step, and takes an empty content placeholder's place when it
was started from one. Cancel and Esc leave the slide and its history as they were.
A chart or a table in a content placeholder (ours, or PowerPoint's `<p:ph idx="1"/>` on
the graphic frame) is read as being in it, as a picture is, so a change of layout takes
it to the placeholder's new place, a chart at the placeholder's size, a table at its
width; until 2026-12-18 the reader dropped the link, the object stayed where it was and
the new layout put an empty placeholder under it (40 corpus decks have such frames).
The twelve chart types of the PowerPoint 2003 look are drawn in it. Choosing one of
the other five (100 % stacked bar and area, bubble, radar, filled radar) moves the new
chart to the model of charts from files, which draws them, so the slide shows the type
that is saved.

Paste a rectangular range of tab-separated values into the chart datasheet,
starting at the active cell. The first row and first column hold labels. A full
range with a blank top-left corner can include both. Empty numeric cells are
gaps. If the range does not fit or includes an invalid number, the datasheet
keeps its previous values and explains what to change.

In a scatter or bubble chart, editing the title, formatting or Y values keeps
each series' X values. Typing or pasting into the header changes X values for
the series that share it. A doughnut chart shows and saves every series, with
the first series on the innermost ring.

Charts read from a file are drawn the way PowerPoint draws them:

* column, bar (clustered, stacked, 100 %), line (with or without markers, smoothed), area, pie, exploded pie, doughnut, XY scatter, bubble, radar, stock (high-low lines) and combinations of them, with secondary axes;
* 3-D columns, bars and pies are drawn in an oblique view with walls, rows in depth and a pie rim;
* Office's automatic axis scaling (zero kept in view unless the data stay away from it, 5 % head-room, at most ten major units), fixed minimum/maximum/major unit, logarithmic and reversed axes, display units, number formats (dates included), axis titles, crossing points;
* gap width and overlap, series and point colours (including colours that come from the chart style or a theme override), marker symbols and sizes, line widths and dashes, data labels (value, percentage, category, series name, custom text with fields, values from cells), legends in every position or placed by hand, manual plot-area layout, multi-level category labels, wrapped or turned category labels.

A chart that is not edited in Lectern is saved exactly as it came: its XML, the embedded Excel workbook, the chart style and colour parts and any theme override travel with it, so PowerPoint can still open the data in Excel. Once the datasheet or chart options are changed (double-click the chart), the chart is written from Lectern's model, keeping colours, labels, axis settings, axis titles (as the file had them: text, size, weight, colour, direction; dropped until 2026-12-18, `tests/chart-write.test.mjs`) and gap width. New charts keep the PowerPoint 2003 look.

## IntelliArt (SmartArt)

IntelliArt is Lectern's name for its diagrams; in the file they are Office SmartArt. Progress with PowerPoint and what is left: [smartart.md](smartart.md). Insert ▸ Diagram (IntelliArt on the ribbon, or the diagram icon of a content placeholder) opens a gallery of 26 layouts by category, each pictured in the design's colours:

| Category | Layouts |
|---|---|
| List | Basic Block List, Vertical Bullet List, Stacked List, Horizontal Bullet List, Lined List, Vertical Box List |
| Process | Basic Process, Basic Chevron Process, Step Up Process, Continuous Arrow Process, Vertical Process, Basic Timeline |
| Cycle | Basic Cycle, Basic Radial, Continuous Cycle |
| Hierarchy | Organization Chart, Hierarchy, Horizontal Hierarchy |
| Relationship | Basic Venn, Basic Target, Linear Venn, Funnel |
| Matrix | Basic Matrix |
| Pyramid | Basic Pyramid, Inverted Pyramid, Pyramid List |
 The new diagram takes an empty content placeholder, or the middle of the slide.

* **IntelliArt pane** (opens in the sidebar on insert and from its button, Text Pane on the Diagram toolbar or IntelliArt Tools ▸ Design: over the slide area where that covers nothing of the diagram, else beside the slide; and whenever a diagram becomes selected, then only over the slide area, so that no selection moves the slide: where the pane would cover the diagram it stays away, and one that stands beside the slide stays there when the diagram is no longer selected (docs/suite.md, the task pane follows the selected object); with Tools ▸ Options ▸ "Task pane follows the selected object" off it opens on insert and from its button only, beside the slide): the text, one line per item, with Add Shape, Promote, Demote, Move Up and Move Down above it. Enter adds an item, Tab and Shift+Tab demote and promote it, Alt+Shift+↑/↓ move it, Backspace on an empty line removes it; the diagram follows as you type. Text typed into a shape on the slide goes back to its item too. Below the text: the layouts of the same kind (More Layouts… for the gallery), the colours and the styles, each pictured as it would look on this diagram, then Reset Graphic and Convert to Shapes.
* **Diagram toolbar / IntelliArt Tools:** Add Shape (after, before, above, below), Promote, Demote, Move Up, Move Down, Change Layout (keeps the text), Change Colors, Styles (the same pictured choices as the pane), Reset Graphic, Convert to Shapes. Delete on a shape removes its item.
* **Colors:** two from the design's theme (Colorful: each item its own accent; and a range from the theme's most vivid accent into a neighbouring hue), then 13 palettes of our own that look the same in every design: ranges from one colour to another item by item (Ocean, Aurora, Lagoon, Midnight, Berry, Sunset, Fire, Amber, Forest, Slate) and a colour per item (Vivid, Jewel, Pastel). They are saved as fixed colours. Accent choices from older files (one accent, its shades, Dark 2) still open and save.
* **Styles**, in three design languages. *Filled:* Simple Fill, Flat, White Outline, Subtle Effect, Soft Gradient, Moderate Effect, Intense Effect, Lifted, Gloss (flat, soft or rich top-to-bottom gradients, white edges, drop shadows). *Outlined:* Outline, Outline Card (the slide's background inside a coloured edge, text in the item's colour). *Tinted:* Tinted, Tinted Outline (a pale wash of the colour, deep on a dark slide, text in the item's colour). Coloured text is made deeper (or lighter on a dark slide) where it would be faint. Gradients and shadows come from the theme's style matrix, which the themes Lectern writes fill in (`L.model.FMT`), so PowerPoint draws them as Lectern does; a theme from another file keeps its own matrix, which PowerPoint uses for these styles while Lectern draws its own.
* **Formatting one shape** (fill, outline, font colour, bold, italic, through the usual commands) is kept on its item: it survives Add Shape, a new layout or resizing, is saved in the SmartArt data as PowerPoint stores it (the point's shape properties and text run), and comes back on reopening. Reset Graphic removes it.
* **Layout:** resizing lays the diagram out again. All items show their text at one size, the largest at which every item fits (with room to spare for applications that draw text wider). A new diagram (and Reset Graphic) starts with Moderate Effect (a soft gradient and shadow) in the Ocean palette (cyan into indigo). Theme colours follow a new design or colour scheme: accents too close to the slide background are skipped, and their text takes whichever of the theme's two text colours stands out more from the fill.
* **Saving:** a diagram made or edited here is saved as real SmartArt: the data (its items), our own layout, style and colour definitions (`urn:vibeoffice.work/diagram/…`, written from our layouts, not copied from Office's), and the drawing of its shapes for applications that do not lay SmartArt out themselves. Model ids are stable, so an unedited diagram saves byte for byte. Reopened in Lectern, it is editable again.
* **In the sample deck and templates:** the sample's "How we choose a city" is a Funnel; the templates use a Basic Chevron Process (Project Status Report), a Vertical Process agenda (Team Meeting), a Basic Radial (Lesson) and a Basic Timeline (Event Announcement). Decks built in code use `L.diagram.make(pres, slide, placeholder or box, layout, lines)`, where a tab before a line makes it a sub-item.
* **SmartArt PowerPoint made** in a layout we also have (Office's `default`, `orgChart1`, `hierarchy1`/`2`, `vList2`, `hList1`, `process1`/`2`, `chevron1`, `hProcess11`, `cycle2`/`3`, `radial1`, `venn1`/`3`, `target1`, `funnel1`, `matrix3`, `pyramid1`/`2`/`3`; `OFFICE` in `smartart-io.js`) opens as an editable diagram: its items, colours and style are read from the file, and it is shown and saved exactly as PowerPoint made it until its items are edited here (text pane, typing in a shape, Add Shape, a gallery). From then on it is laid out and saved with our layout of the same name (a toast says so when it happens; the save records the change). Changed only as shapes (moved, a shape recoloured, ungrouped), it is kept or converted as other SmartArt is. Diagrams with picture-filled shapes stay as they came. Each item is one paragraph of plain text here, so an item with several paragraphs is joined into one line when the diagram is first edited, and an org chart's assistants become ordinary members.
* **Other SmartArt** (layouts we do not have) is shown and kept as before (*Opaque frames*); editing its contents converts it to shapes, with a notice.
* **SmartArt saved without its drawing** (PowerPoint 2007 wrote none; some files carry an empty one), which PowerPoint lays out from its definition, is laid out by our engine when we have its layout (an organization chart's nine people, where one box was drawn before), otherwise as rough boxes, cycles, trees or bands by its kind; the file's parts are kept as they came.
* **Text in SmartArt shown as it was saved** sits in the box the drawing gives each shape's text (`dsp:txXfrm`), turned by that box's own rotation on top of the shape's, so text in a shape turned upside down reads upright, as PowerPoint draws it (`smartart-rotation2`, `tdf145528_SmartArt_Matrix`, 2026-11-07).
* **Equations in imported diagrams** stay as opaque `a14:m` runs, including when a diagram is converted to shapes. They move, copy and survive undo/redo and drafts as a unit; typing before or after one adds ordinary text without changing its formula. Their internals are read-only in Lectern. Diagrams containing equations keep their imported shapes instead of entering the plain-text IntelliArt pane. The browser preview draws text, superscripts and subscripts; other equation structures have a linear preview. When edited contents become ordinary shapes, the existing conversion notice identifies the slide and its audit detail lists the diagram parts actually removed. In the `tdf131553` reduction, PowerPoint 2016 now retains all four equation text tokens after conversion, previously zero; placement still differs by up to 1.19 pt from the original diagram (2026-11-04).
* **Measured on the corpus** (2026-10-10, `tests/lectern/smartart-office.py`): of the 43 decks with a mapped layout (50 of their 84 diagrams open editable), every unedited save keeps every diagram part byte-identical; editing one diagram in each (42 decks) gives saves with no new `package.py` findings and no Open XML SDK diagnostics, and each reopens with that diagram editable. LibreOffice draws the edited diagrams.

Checked (2026-10-10): a deck with one diagram per layout (26) passes the Open XML SDK validator and `package.py`; LibreOffice 25.2 draws every one from the saved drawing (upside-down layers are drawn as outlines so their text stays upright); reopened in Lectern all 26 are editable, and editing one rewrites only its parts (the other 25 byte-identical). With the first ten, LibreOffice also re-saved them as SmartArt and Lectern reopened that copy with all ten editable. PowerPoint opened our hand-written process diagram with and without the drawing and edited it (text pane, Add Shape, Change Colors); PowerPoint lays SmartArt out from the definition, never from the saved drawing, so each diagram is saved with a definition that places its shapes where Lectern draws them (progress and the PowerPoint rounds: [smartart.md](smartart.md)).

## Tables

Paste tab-separated cells into a table starting at the active cell or the top
left of a selection. Quoted line breaks stay inside their cells. A paste that
would run outside the destination or cross merged cells stops before changing
any cells. **Undo** restores the whole block in one step.

Table cells retain PowerPoint's text direction (`a:tcPr/@vert`), including explicit horizontal and
absent defaults, through text edits, copies, undo/redo and draft recovery. `vert` and `vert270` draw
as rotated text frames along the cell as tall as its rows grew (a file's stored row heights can be less). East Asian and Mongolian vertical text use the browser's vertical writing;
stacked WordArt text uses upright glyphs. Those modes approximate Office's glyph shaping and spacing,
while the original direction value is saved unchanged. Measured on the five affected public corpus
decks (2026-11-04): all 11 non-horizontal cells survive, previously zero. Text Direction (Table Tools ›
Layout, the Tables and Borders toolbar, a cell's Table menu) sets it as PowerPoint 2016 does: Horizontal,
Rotate all text 90° or 270°, Stacked.

Right-to-left tables retain `a:tblPr/@rtl` and show their columns in reading order, independently
of paragraph direction. Clicking, dragging a cell range and Tab use the same logical cell identities.
All 10 RTL tables in the affected `stress021` corpus deck now keep the flag, previously zero.

Table style links and embedded definitions remain attached through text edits, copies, history and
drafts. Header and banding formatting stays inherited, so changing the style later in PowerPoint
still applies. Copying into a deck with a different definition for the same style gives the imported
definition its own stable ID. All 183 links in the 54 affected corpus decks now survive (2026-11-04).

Table fills and borders keep their theme colour and colour transforms rather than saving the resolved
RGB value. A border-width edit preserves its colour; choosing a different explicit colour replaces it.
Retained table colours follow theme changes in the renderer, and survive copies, history and drafts.
The eight affected public corpus decks now have zero of the 5,492 scheme-to-RGB conversions measured
before this fix (2026-11-04).

Unchanged column widths, row heights and cell margins retain their original EMU values; absent
margins stay absent. Editing one dimension changes only that dimension. In the two measured source
decks, all 38 widths, 66 heights and 912 margin attributes/defaults survive exactly. PowerPoint 2016
PDFs of the RTL and vertical reductions now match their originals at 50 and 144 dpi: the previous
580-pixel RTL difference came from left-margin rounding, and the 130-pixel vertical difference from
row-height rounding (2026-11-04).

The final preservation audit (2026-11-04) covered 744 PowerPoint input paths and 6,696 save,
repeat-save, edit and history cases: 5,554 passed, 1,132 had no applicable edit, and 10 repeated
known failures (nine scenarios on one unreadable input, plus one text-edit timeout). Among 726
comparable saves, all measured table directions, RTL flags and style links survive, with no new
package-checker findings. Repeat-save drift remains in the same 540 files with the same causes.
The edit comparison adds only the restored equation to its existing changes outside the edited
object; it introduces no new such loss. Formula previews and conversion placement retain the
limits described under *IntelliArt (SmartArt)*.

## Slide size

New presentations, templates and the sample are *Widescreen (16:9)* (13.33 × 7.5 in), as in PowerPoint since 2013 (`L.model.DEFAULT_SIZE`). File ▸ Page Setup changes it: for example *On-screen Show (4:3)* or *On-screen Show (16:9)* (10 × 5.63 in). Pictures, shapes, charts and tables keep their proportions; placeholders reflow to the new frame. Tick *Use for new presentations* to make that size the default.

Applying a design keeps the East Asian heading and body fonts from the first target slide. A missing font uses the selected UI language’s default. Each design owns its slide layouts. Text whose position came from a custom placeholder keeps its box when the new design has no matching placeholder. PowerPoint 2016 opened five saved design changes, including two PowerPoint-authored corpus decks, and printed the custom placeholder text.

The package checker verifies that each listed layout points back to its master. Across 897 masters in 828 readable presentations, one incomplete file listed eleven missing layouts. A separate check of 242 slides on blank layouts found no body text missing its position in the corpus.

F5, Rehearse Timings and opening a slide show start on the first visible slide. If every slide in the show is hidden, F5 includes them all in order, as PowerPoint 2016 does. Shift+F5 starts on the current slide, including a hidden one. In a full-screen show **Esc** puts the pen away, closes a menu or a dialog, or ends the show, at the first press: Chromium leaves the key to the page there (its keyboard lock), and where a browser takes it to leave full screen, leaving full screen stands for the key (with the key left to the page, a show brought out of full screen another way, F11 or the browser's own button, goes on in the window). Ordering several shapes preserves their stacking order within each group. Find and Replace match across formatting runs, respect whole-word boundaries and skip fields. They search the text of placeholders, text boxes, shapes, table cells and IntelliArt (LettersArt too, for Replace All); Replace All changes an IntelliArt's text in its items, so it stays when the diagram is laid out again or saved. After a slide's shapes come its speaker notes, as in PowerPoint (they were skipped until 2026-12-18, so Replace All left the old words in the notes without saying so): what Find finds there is shown marked in the notes pane (a copy of the notes stands in for the text box, which paints a selection only while it has the keyboard), Replace and Replace All change it in the first replaced character's formatting, fields in notes from a file are left alone, and Ctrl+F and Ctrl+H work from the notes pane and the Outline, searching on from the caret in the notes. Chart data is not searched: after Replace All the message says how many charts hold the text, so they can be changed in Edit Chart Data. A term that is not there changes nothing: the presentation stays unmodified and Redo stays. The dialog keeps the keyboard while it is open: Enter is Find Next again and again, the found text shown selected on the slide (the keyboard went to the slide with the first find, so a second Enter replaced the found word with a new line); closing the dialog leaves the found text selected for typing, on the slide also when the dialog was opened from the notes pane. The message that nothing more was found gives the keyboard back to the dialog too (after the last Replace it went to the slide, where the next search was typed into the text). Words selected in the notes are what Replace looks at first, as a selection on a slide is, so Find and then its Replace... button replace the place just found. Replacements and spelling corrections keep the first matched character's formatting and hyperlink.

Speaker notes show Shift+Enter as a new line in the notes pane, Notes Page, Speaker Notes dialog and printed notes. Enter starts a new paragraph. Both kinds survive editing and saving.

Inserting or deleting table rows and columns adjusts merged cells in both directions. When the first cell of a merge is deleted, its heading and formatting move to the first surviving cell. A scan of 223 tables in 827 readable presentation packages found no spans outside their grids or merge continuations without owners.

## Saving

* **.pptx** — standard PresentationML. Exports pass the OOXML schema validator and open in LibreOffice and python-pptx; they are meant for PowerPoint 2007 and later, Keynote and Google Slides. With a password to open, the file is encrypted.
* **.ppsx / .potx** — show and template variants (standalone page only).
* **PDF** — one slide per page, or exactly what Print Preview shows (handouts, notes pages, outline).
  Pages are pictures at 300 dpi (lower for pages over 40 megapixels), with invisible text you can find,
  select and copy. Rotated text follows its box; LettersArt copies once from its ordinary text body,
  with an approximate highlight for the bent letters. File ▸ Print saves the chosen slides that way
  (All, Current slide or a list such as 1,3,5–12), with Preview to look first.
  Text and shape hyperlinks remain clickable; slide titles become sidebar bookmarks,
  including their positions on handouts and notes pages. First, last, next and previous
  slide actions become page jumps; last-viewed and end-show actions are omitted, as
  PowerPoint and LibreOffice do. Links to excluded slides are omitted. Document
  language is recorded when available.
* **Single-file web page** (its one script allowed by its hash in the page's own security policy), **PNG** of the current slide, **plain-text outline**.

PDF text checks (2026-11-07): eight public decks, including Japanese, rotated text, tables, charts,
LettersArt, Mac producers and a template, retain all nine page pictures and sizes. All 264 collected
text tokens extract in Poppler and PDFium; clipped text stays out. Six handout, notes and outline
exports retain all eight page pictures. The originals open in PowerPoint 2016 and LibreOffice
(the template uses a plain presentation copy for the Office test service). Chromium finds and
copies the 45-degree test phrase with its space; Poppler's raw extraction splits diagonal letters
onto separate lines. Acrobat Reader and macOS Preview remain unchecked.

PDF navigation checks (2026-11-09): three public decks and six single-action copies
open in PowerPoint 2016 and LibreOffice. All 16 pages retain identical pictures and
extracted text after adding links and bookmarks. Native Chromium and Firefox follow
the internal and external links and show the slide-title bookmarks. Rotated shape
links use the bounding rectangle of the visible shape.

In PowerPoint 2016 (`16.0.4266.1003`, 2026-11-03), the unedited saves of the corpus's 726 decks **open without repair
in 719** (3 of them then showing their comments pane); 5 stop at a prompt PowerPoint shows for the original too (a
security notice, 4, and a password to modify); the other 2 are originals PowerPoint also refuses (a crash test and
`mcppt`).

Pictures survive a round trip in every form they come in: SVG pictures keep the vector original next to a PNG copy, linked pictures keep their link, pictures whose image is missing keep their frame, and a transparent colour (Picture toolbar ▸ Set Transparent Color, or `a:clrChange` in a file) is stored as a setting, not baked into the image.

Imported video and audio retain their original media bytes, links, pictures and playback timing on
save. Lectern displays their poster pictures; the video sample passed Office batch 1.
Moving, resizing, cropping, duplicating, copying between decks and draft recovery preserve the media.
Replacing the media picture converts it to an ordinary picture; the Compatibility Checker tells the
user before the download that it will no longer play.

## Testing against real presentations

`tools/corpora.sh` pins the LibreOffice, Apache POI and Open XML SDK files used in the current figures
below. `tests/lectern/corpus.js --lossless` exercises save/reopen, actual history operations and
suite draft recovery. The rendering mode also rasterizes slides for comparison with LibreOffice;
`viscompare.py` and `triptych.py` inspect layout differences. Open XML SDK and independent ZIP/XML
checks compare each output with its original. Earlier broad-corpus results are archived with the
run history, rather than presented as measurements of the current writer.

The UI/password/chart harnesses remain in `tests/lectern/`. Commands, failure accounting and
Office review batches are documented in [testing.md](testing.md).

The 2026-12-13 package comparison against `f4e2936` covered 844 presentations. Outcomes,
model digests and loss records matched in all 7,596 save, repeat and edit attempts, including
54 existing failures and 1,297 exclusions. All 16,224 saved packages matched part for part.

**PowerPoint 97-2003 presentations** (the converter's whole corpus, 2026-11-06, `tests/legacy/`): of 218 `.ppt`/`.pps`/`.pot`
files, 171 convert and 47 are refused with a message saying why (PowerPoint 95 and older files, damaged files, unknown
passwords); none fails otherwise. All 171 pass the Open XML SDK and the 18 tried in PowerPoint 2016 open without a
repair prompt. Their slides' number, order and size agree with the original's in all 166 files with a reference, and
the slides' text with LibreOffice's conversion in 907 of 956 slides compared. Their animations come along: the 26
presentations with any keep all 102 of their timing parts, and PowerPoint 2016 runs the 171 effects measured in the
order, on the shapes and with the timings and behaviours of the original; embedded sounds keep their bytes and linked
media stay linked. A damaged or unsupported animation is left out and named in the message.

## What a save keeps, converts and drops

The full LibreOffice pass on the versioned `984eaf3` artifacts renders **836/837 unedited saves**,
with **zero** page-count differences among pairs that render. Across **5,302** attempted states,
**4,939** pass the paired render/count check, **71** fail and **292** are excluded. Failures include
missing outputs, unrenderable originals and LibreOffice crashes; they remain recorded separately
from package/SDK results. All 15 batch-4 samples and the batch-7 corrections passed PowerPoint,
including the corrected fixture described below. Reports: `/work/corpora/results/lossless-final-984eaf3/lectern/`.

Lectern regenerates slides and keeps package dependencies and unsupported properties beside the model.
Save and drafts retain all six OOXML variants and encryption. The Compatibility Checker shows, before
a user download, only the losses that cost the user content or a working feature (see docs/suite.md, What the user is told);
drafts retain those notices silently.

The pinned **844-file** run completes **837 saves and 837 draft recoveries**, with **6 failures and
1 password exclusion** in each scenario. Text edit/save/undo/redo completes in **548**, excludes
**290** without editable text and fails in **6**. Across **5,302 emitted or attempted states**, package/SDK
comparison has **4,914 OK, 96 failed and 292 excluded**, with **no new diagnostics**. Failed originals
and incomplete recovered decks remain failures. The current full writer is `984eaf3`.
Two initial text/draft timeouts pass a focused retry with a 240-second deadline; the original failed
attempts remain recorded. SDK evidence is reused for 4,608 states only after the original hash and
every saved ZIP member match the previous validated output; package checks are fresh. Four PDF
count comparisons are corrected for authored hidden slides, with unchanged slide identities,
visibility and PDF hashes; those original failed comparisons also remain in the primary report.

The independent inventory compares **827 readable pairs** and records **17 failed comparisons**.
All **58,022 counted words** and every inventoried feature remain after an unchanged save, including
**896 masters, 7,265 named layouts, 642 effects, 232 transition branches and 184 SmartArt references**.
Counts alone do not establish rendering fidelity; the edit checks below verify ownership and dependencies.

| Status | Feature | Current measured result / limit |
|---|---|---|
| Kept | Video/audio and playback | 29/29 media relationships in 17 decks; 16/16 media play/pause behaviors; original frames, links and media bytes survive |
| Kept | Package metadata and fonts | 111/111 custom-XML, 67/67 XML-property, 33/33 tag, 70/70 custom-property, 12/12 font, 7/7 VBA and 1/1 label relationships |
| Kept | Notes and handout dependencies | 932/932 notes-master references, 97/97 handout masters and 29/29 comment-author relationships; unedited notes keep header/footer text |
| Kept; PowerPoint samples accepted | Sections and custom shows | All 18 relevant decks retain 32/32 sections and 8/8 custom shows with unchanged expanded XML. Eight focused edit cases / 26 saved states pass package/SDK comparison |
| Kept; PowerPoint samples accepted | Comments | The 30 relevant decks retain 39/39 comment/author parts: 37 byte-identical, two Strict parts converted to Transitional. Copy/delete/paste ownership and modern anchors are implemented |
| Kept; PowerPoint samples accepted | Animation and transitions | Original timing and all 482 transition elements in the 214-deck property sweep remain; editing a modeled animation retains unrelated interactive sequences |
| Kept; PowerPoint samples accepted | Masters and layouts | All 54 masters and 276 layouts in the 13 unused-master decks remain; 52 masters and every layout retain exact bytes. Two damaged source masters require conversion |
| Kept; PowerPoint samples accepted | SmartArt, OLE and newer charts | 184/184 SmartArt, 71/71 OLE entries and 4/4 chartEx frames remain attached to their slides across all 135 relevant inputs; three missing drawing-cache references are removed with a notice |
| Kept; PowerPoint samples accepted | Ink and 3-D models | 44/44 ink/content-part entries and 2/2 3-D models; unavailable previews have editable placeholder frames |
| Kept; PowerPoint acceptance pending | ActiveX controls | 84/84 controls in the 14 decks that have them (13 Forms kinds with their binaries, a Flash movie and a media player drawn only in VML) go back under the slide's `p:controls` as they came; moving or resizing updates the VML shape PowerPoint uses; deleting one takes its parts. A copy, a rotation or flip, a group or an edited picture saves the picture, with a notice |
| Kept; PowerPoint acceptance pending | PowerPoint 97-2003 diagrams | 1/1 organization chart drawn in the slide's VML (`com:legacyDrawing`) keeps its frame, VML drawing and diagram text; shown as a "Diagram" placeholder, it can be moved, resized or deleted; any other edit saves an empty rectangle, with a notice |
| Kept; PowerPoint samples accepted | Extended visual effects | The property sweep retains all 18 glow, 30 reflection, 16 soft-edge, 36 inner-shadow, 136 scene3d, 123 sp3d and 6 picture-treatment entries; unknown run/paragraph details remain with their properties |
| Kept; PowerPoint samples accepted | Program/macro actions and shape tags | All 29 action settings and 13 slide/shape tag lists remain in the property sweep; copied tag parts and shape identities are independent |
| Converted, with a notice | Edited opaque contents, imported charts and notes formatting | The text script converts 67 selected SmartArt previews and removes two effects targeting one converted object's parts; untouched inventoried features remain |
| Dropped, with a notice | Missing source dependencies, invalidated signatures and VBA in macro-free Save As | Damaged source parts cannot be reconstructed; explicit deletion and format changes remove their owned parts |

The custom-XML/tag inventory retains **234/234 parts**, excluding ZIP directory markers. Package
carry checks pass byte comparison in **818 files**; **9 Strict inputs** deliberately convert retained
XML and relationship vocabulary. Sixteen malformed/failed inputs and one password exclusion remain
separate. The edit inventory covers **545 readable pairs**: **67 SmartArt objects whose preview text
the script edits** are converted, with **two part-animation effects** on one of those objects removed
with their own notice. Other inventoried features remain. Run-boundary edits and those converted
previews account for the word-count differences. Specific frame notices now explain their opaque
dependencies too; generic unreferenced-part notices fall from 375 to 58 in the edited run, with
unrelated losses still reported.

Documented exceptions are damaged or missing source dependencies, signatures invalidated by a save,
Strict-to-Transitional conversion, and edits to imported charts and opaque slide frames.
Form-control or field markup that requires conversion is also reported. The full-corpus LibreOffice
results are above. The **15 PowerPoint batch-4 samples rebuilt from `56de065`** pass package/SDK
and LibreOffice with expected counts. Their previous-writer differences are reviewed, and the user
accepted all 15 in PowerPoint. Fresh LibreOffice checks of those exact handed-off files also pass;
hashes and results are in `/work/corpora/results/office-accepted-2026-10-09/`. The accepted checklist is
`tmp/lossless/office-batch-4/CHECKLIST.md`.

The user accepted the PPTM video, VBA and authors/handout samples in Office batch 1. The slide-6
repair is fixed and confirmed in PowerPoint: presets write complete adjustment lists and masters
share an identity space with layouts. All 15 suite batch files open in LibreOffice with unchanged
counts. Strict conversion passes **85 presentations / 340 emitted states** against original
package/SDK diagnostics; the Strict presentation sample passed Office batch 2. Rewritten parts now
hoist fragment namespace declarations and `mc:Ignorable` to the root. The fresh namespace sample
passes PowerPoint, package/SDK and LibreOffice with unchanged slide count. Opaque parts retain their
bytes. Current full reports and exceptions are in `/work/corpora/results/lossless-final-984eaf3/lectern/`.
The convention scan has 163 signatures, with no additions; removing rotation/flip attributes from
graphic-frame transforms removes three signatures from the preceding scan. Focused checks remain in
`/work/corpora/results/lectern-group-2026-10-09/` and `/work/corpora/results/review-fixes-2026-10-09/`.

### Media: edit behavior

| Edit | Save behavior |
|---|---|
| Text elsewhere on the slide | Keep the frame, effects, media and playback |
| Move, resize, rotate or change group coordinates | Update the outer transform; keep media and inner properties |
| Crop, line, geometry or picture adjustment | Replace that property only |
| Shadow | Replace `outerShdw`; keep glow, reflection, bevel and 3-D properties |
| Duplicate or copy into another deck | Import dependencies and remap copied shape/timing identities together |
| Delete or replace the media picture | Remove its playback; replacement records a conversion |
| Undo/redo or draft recovery | Restore properties, dependencies and pending losses |

### Package, notes and designs: edit behavior

| Edit | Save behavior |
|---|---|
| Edit slide text | Keep unrelated package parts, custom-property types/pids and unedited notes |
| Duplicate a slide | Copy its notes page and redirect its backlink |
| Edit notes text | Edit the body paragraphs in place. Untouched links, fields, paragraph levels, soft breaks, notes-page artwork and relationships survive edits, Undo and draft recovery |
| Leave a design unchanged, unused, or delete its last slide | Retain its original master, every layout and theme |
| Insert a slide using a missing layout | Generate that layout under the selected master; reserve its structural shape ID before assigning placeholders |
| Change colors or fonts | Update only changed color slots or Latin font entries; keep theme effects, other scripts and layouts |
| Edit a master/layout background, decoration or placeholder frame | Update the owning property; retain unread shapes, unrelated siblings, stacking positions and original shape identities |
| Delete, insert or reorder design decorations | Change only the modeled decorations; unread siblings stay in their source slots |
| Change master text styles, footer font or title alignment | Replace edited attributes/properties; keep unknown siblings and other levels |
| Apply colors to only some slides | Create an independent master/layout/theme family for those slides |
| Undo/redo or recover a draft | Restore the design library and its preserved properties |
| Save as a macro-free variant | Report VBA removal; cancellation leaves file identity and acknowledgements unchanged |

The 13-deck design sweep, with four targeted corrections, has 11 passing package/SDK comparisons;
two originals with missing dependencies remain failed comparisons. Sixteen focused cases / 50 saved
states pass package/SDK checks and cover geometry, theme changes, styles, independent copies,
last-slide deletion, new layouts, interleaved unread shapes, stacking order, undo/redo and actual drafts.
The corrected design-style case is included. Three earlier edited samples and the unread-decoration
regression open in LibreOffice with expected slide counts.
Office batch 7 file 13 and its synthetic source both offered repair. Removing the invented graphic
type passed PowerPoint with both decoration edits intact. The fixture now guards that test object
inside an unsupported compatibility choice with an empty fallback. Its actual writer output passes
PowerPoint, package/SDK and LibreOffice; two movement scenarios retain save/undo/redo behavior.
The checker rejects the unguarded test type, and its regression fails on the previous checker.
No production writer changed for this fixture defect. Evidence: `/work/corpora/results/office-batch-7-repair-2026-10-09/`.
All 15 batch-4 samples passed PowerPoint. Reports:
`/work/corpora/results/lectern-preservation-2026-10-09/designs-*` and
`/work/corpora/results/review-fixes-2026-10-09/designs*`.

### Sections and custom shows: edit behavior

| Edit | Save behavior |
|---|---|
| Save unchanged slides | Keep original slide IDs, section names/IDs, empty sections and custom-show order, including repeated show entries |
| Insert or copy slides | Use fresh IDs above the source maximum; join the preceding slide's section (the following section when inserting first). Copies are not automatically added to custom shows |
| Move slides | Join the destination section and retain original slide IDs; custom shows keep their own playback order |
| Delete slides | Remove their section and custom-show references; retain empty section definitions |
| Delete every slide in a custom show | Remove that show with a recorded entry; a selected removed show switches to all slides |
| Undo/redo or recover a draft | Restore slide membership and original identities; draft recovery retains pending notices |

The 18-deck sweep and all 26 edit/history/draft states introduce no package/SDK diagnostics.
Large slide IDs and empty sections are covered by a public one-slide deck with ten sections.
Two edited samples and four history states open in LibreOffice with the expected inserted/deleted
slide counts. The browser edit driver and app load report no console errors.
The full group measurement is above; all 15 batch-4 samples passed PowerPoint. Reports:
`/work/corpora/results/lectern-preservation-2026-10-09/membership-*`.

### Comments: edit behavior

| Edit | Save behavior |
|---|---|
| Text elsewhere, slide move or shape geometry | Keep comments, replies, authors and task metadata; retain unchanged comment parts byte for byte |
| Copy a slide or paste a slide from another document | Independent comment parts and identities; remap authors, per-author indices, reply links, slide/shape anchors and creation identities together |
| Duplicate only a shape | Existing comments remain on the original shape |
| Delete a commented shape or edit its anchored text | Keep the thread attached to the slide with its slide ID and creation ID; report the anchor conversion |
| Delete a slide | Remove its comment parts; retain parts owned by other slides and copied comments |
| Undo/redo or recover a draft | Restore ownership and dependencies; retain pending notices |

All 30 public comment/author inputs save and reopen; package/SDK comparison passes for 29, with one
original ZIP CRC failure explicitly retained as a failed comparison. Thirteen focused cases / 41
saved states pass package/SDK comparison and cover
legacy and Strict copies, modern replies/tasks, shape and text anchors, detached clipboard transfer,
undo/redo and actual drafts. The modern fixture is schema-authored because the pinned corpus has
modern authors but no modern comment threads; it passes the SDK's Microsoft365 target. Copies carry
only their own thread relationship, and re-anchored comments must match a declared slide creation ID.
Two earlier edited samples, four history states and the corrected text-anchor sample open in
LibreOffice with expected slide counts.
All 15 batch-4 samples passed PowerPoint. Reports:
`/work/corpora/results/lectern-preservation-2026-10-09/comments-*` and
`/work/corpora/results/review-fixes-2026-10-09/*comments*`.

### Opaque frames: edit behavior

| Edit | Save behavior |
|---|---|
| Text outside an opaque object | Keep its original frame and dependent parts |
| Move or resize its preview | Update the outer frame; retain each member's orientation, internal 3-D coordinates, data and effects |
| Rotate or flip a preserved preview or chart | Rotation and flip controls are disabled, including for groups containing these objects; the existing orientation remains |
| Ungroup a rotated group containing a graphic frame | Reposition the frame without adding rotation or flips; retain its original payload |
| Copy or paste the object | Independent dependent parts and remapped identities; import preview renditions, diagram cache links and OLE/VML preview identities |
| Change converted content or ungroup SmartArt | Save the edited group/picture and record the conversion; animations of its parts are removed with their own notice |
| Delete the object | Remove its original frame; do not restore it from package parts |
| Delete or copy only some members of a compatibility fallback | Save those remaining/copied members as converted content; emit the original wrapper only when all members remain intact, ordered and contiguous |
| Undo/redo or recover a draft | Restore original membership, dependencies and pending notices |

The 135 relevant decks all save and reopen. Package/SDK comparison passes for 133; two originals
have missing parts and remain failed comparisons. Twenty focused cases / 62 saved states cover
geometry, copying, clipboard previews, content edits, ungrouping, deletion and actual draft recovery,
including a schema-authored fallback with two displayed members. The two OLE identity corrections
and the missing-cache correction were rerun separately; the original measurements remain recorded.
Three orientation regressions add nine passing save/undo/redo package/SDK comparisons: disabled
preview rotation/flip and moved wrappers whose members have different rotations and flips.
The stronger single-preview fixture checks different Choice/Fallback orientations and fails on the
old frame code. Together with chart/OLE ungrouping, it adds 14 passing package/SDK comparisons.
Single-frame placeholders now retain both flips; `p:xfrm` never receives rotation/flip attributes.
Modern comment extensions retain their original sibling slots, including when a slide needs a new
creation ID; both added comment cases pass package/SDK checks. All five selected PowerPoint saves
open in LibreOffice with unchanged slide counts. A scan finds seven illegal frame transforms in
five preceding full-run saves and none in readable originals; the writer correction prevents them.
These changes are measured in the `984eaf3` refresh. Office batch 7 files 09–12 and 14 passed;
file 13's corrected master/layout fixture also passed, as described above. Evidence:
`/work/corpora/results/lossless-evening-review-2026-10-09/`.
Of 959 diagram, embedding, ink and model dependency parts, 928 are byte-identical, ten are Strict
conversions, three remove missing optional cache references, and 18 are unreferenced orphan parts
in one damaged source. Five edited samples open in LibreOffice with expected slide counts.
All four pages load without console errors.
All 15 batch-4 samples passed PowerPoint. Reports:
`/work/corpora/results/lectern-preservation-2026-10-09/frames-*`.

An object conversion/removal notice also accounts for its unreachable opaque dependency parts;
these no longer add generic part-loss notices beside the specific explanation. The focused SmartArt,
animated SmartArt and OLE deletion cases pass all nine saved/history package/SDK comparisons.
Unrelated orphan parts and distinct animation conversions remain reported.

### Shape properties, tags, actions and timing: edit behavior

| Edit | Save behavior |
|---|---|
| Change shadow, fill, line, crop or picture treatment | Replace that property only; retain sibling effects, 3-D and extensions |
| Save a picture whose fill is an AlternateContent (PowerPoint for Mac: a PDF version, a PNG Fallback) | Keep the AlternateContent while the image, crop and adjustments are unchanged; after such an edit write the PNG fill and record that the Mac version went |
| Change text or bold/size/alignment | Keep unknown run/paragraph/body properties, including empty formatted runs and line text bodies |
| Move or resize a group | Keep its effects and update the group/child coordinate transforms together |
| Copy shapes, slides or paste into another deck | Copy tags independently; remap actions, shape identities and dependencies; include preview bytes |
| Edit an action or delete its slide target | Replace the action or remove the dangling jump with a notice |
| Change transition speed/advance time | Update those attributes in every retained compatibility branch; preserve its original effect |
| Replace a transition | Use the chosen transition and report the conversion |
| Edit a modeled animation | Replace the modeled main sequence; retain unrelated interactive/media sequences and consistent build IDs |
| Delete an animated shape | Remove its targets and build entries without regenerating other effects |
| Undo/redo or recover a draft | Restore property fragments, tags, timing and pending notices |

Save also reports imported-chart regeneration, converted form controls/text fields and incomplete
source-part recovery. These notices are recomputed from the prepared file. Cancelling a conversion
does not leave its notice on a later preserving save.

The 214-deck sweep plus targeted corrections saves/reopens every input; 212 package/SDK comparisons
pass and two damaged originals remain failed comparisons. Eighteen focused cases / 56 emitted
states pass, including text edits, geometry, copies, deletion, detached clipboard and actual drafts.
Four edited samples open in LibreOffice with unchanged counts. UTF-16 package XML is decoded
correctly, retaining a six-slide template previously read as empty; its save/edit/history states
also pass SDK and LibreOffice. The corpus driver now compares original, opened and saved slide
counts. Four pages load without console errors. All 15 batch-4 samples passed PowerPoint. Reports: `/work/corpora/results/lectern-preservation-2026-10-09/properties-*`.

## Known limits

* A picture bullet is drawn as its picture and saved as one; Format ▸ Bullets and Numbering offers only character and number bullets, so choosing one there replaces it.
* A slide with colours of its own (a theme override: PowerPoint writes one for a slide whose colour scheme differs from its master's) is drawn and saved with them; applying a colour scheme to such a slide leaves its own colours in place.
* PowerPoint 97-2003 files are opened by conversion and saved as `.pptx`. Macro-enabled OOXML variants keep their VBA; see *What a save keeps, converts and drops* for the remaining preservation gaps.
* SmartArt in a layout Lectern does not have is displayed as grouped shapes and keeps its original frame until the group's content is edited or ungrouped; PowerPoint SmartArt edited here takes our layout of the same name, so its look in PowerPoint changes to ours (*IntelliArt (SmartArt)*). When a file carries only diagram data, Lectern draws it with a built-in layout family, so unusual layouts can look simpler in the editor.
* 3-D charts are drawn in a fixed oblique view (no perspective, no lighting); surface charts, trendlines and error bars are not drawn (they are kept in unedited charts).
* Embedded OLE objects and ActiveX controls import as their preview pictures and are kept on save; a control can be moved, resized or deleted. A copied, rotated, flipped or grouped control, or one whose picture was edited, is saved as its picture, and the save says so.
* Fonts that aren't installed fall back to metric-compatible ones: Carlito, Caladea and Gelasio (for Calibri, Cambria and Georgia) are served with the site, and Save as Web Page embeds the ones its slides name; Arial, Times New Roman and Courier New use the computer's own copies or the Liberation/Arimo/Tinos/Cousine fonts of the same widths where installed.
* Tools ▸ Spelling (F7) checks the slides' text with the suite's own English dictionaries (U.S. or U.K., from the presentation's language): text boxes, shapes and table cells, then each slide's speaker notes, as PowerPoint goes (a word found there is marked in the notes pane and changed in its own formatting); not a LettersArt's text or fields. A change in the notes, typed, replaced or from Spelling, is kept for recovery as a change on a slide is (it only was once something on a slide changed too). As you type, the browser's own checker underlines words (Tools ▸ Options ▸ Spelling and Style).
* Tools ▸ AutoCorrect Options: Office's replacement list as you type (the suite's one list, as in Quire and Ledger), with your own entries kept for the next time; Correct TWo INitial CApitals, Capitalize first letter of sentences and smart quotes, each of them on or off.
