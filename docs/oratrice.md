# Oratrice — Web Edition

A presentation editor modeled on PowerPoint 2003, written in plain HTML and vanilla JavaScript with no frameworks and no build step. It opens and saves real `.pptx` files. In a ribbon look (Golden Gate, the default, or Ribbon 2010; Help ▸ Theme, or Tools ▸ Options ▸ General ▸ Theme) a ribbon with PowerPoint 2016's tabs (Home, Insert, Design, Transitions, Animations, Slide Show, Review, View and the tool tabs) takes the place of the menus and toolbars.

Open https://acane.net/melinaoffice/oratrice/ (to run it locally, see [testing.md](testing.md)). It starts with a blank presentation (`Presentation1`). The first time, the task pane stays closed on every device; opening it keeps that choice ([suite.md](suite.md#the-ribbon)). The app is `public/oratrice/`; every path below is relative to it, except `tools/`. It runs in any modern browser (Chrome, Edge, Firefox, Safari). Everything runs locally; nothing is uploaded, including the passwords of protected presentations. The status bar's zoom slider runs from 10% to 400%, with 100% in the middle (drag it, or type the percent). A pinch over the slide zooms it; a pinch elsewhere does not zoom the window. A finger held within 10px of where it landed opens the right-click menu at the press, even when text is selected. A slide past that shows the formatting bar one line above the caret. In the normal view the wheel and the scroll bar first move across whatever of the current slide is still outside the window, including shapes that sit off the slide, and change slides only once that direction is fully in view. Those shapes stay visible and editable. Dropping one further out grows the editing area to include it, without moving the view during the drag. The slide show, thumbnails, the notes page and export stay inside the slide rectangle. Selecting text in a shape, with the mouse or the keyboard, shows a small formatting bar just above and to the right of the pointer (in the Windows 7 look, a glass window with the controls drawn on the glass): font, size, grow and shrink, reset character formatting, font colour, bold, italic, underline, strikethrough, subscript, superscript, bullets and numbering. It starts partly see-through, becomes solid while the pointer is on it or on a menu it opened, and fades out with the distance from where it opened, gone past 50 pixels. Once it has faded out it stays hidden until the next selection. A caret, typing, Escape, leaving the text or scrolling also puts it away.

In the Classic looks, drag the dotted grips to float the menu bar or a toolbar. Drag the floating menu bar by its title back to the top to dock it. See [Looks](suite.md#looks).

Text, shape, table and chart colors share a palette with the slide's theme colors, standard colors and
More Colors for custom RGB. Automatic is available for colors such as text that can follow the design.

In the web app, **Save** and **Save As** keep files in the browser’s Recent Files. **Save and Download** opens the format and filename dialog and downloads a copy. Browser autosave updates supported presentations already saved there and keeps recovery drafts for new files. See [browser saves and recovery](suite.md#recent-files-and-unsaved-versions).

## What's in the box

| File | Responsibility |
|---|---|
| `index.html` | Window chrome CSS, slide rendering styles, script order |
| `../common/core.js` | Utilities, colors, fonts, file I/O, media store, PDF entry point (shared, see docs/suite.md) |
| `../common/pdf.js`, `../common/pdftext.js` | Loaded on PDF export: writer, word/link geometry with transforms, slide destinations and title bookmarks |
| `../common/sha.js`, `../common/crypto.js` | Password-protected presentations: ECMA-376 Agile and Standard encryption (AES, SHA-1/SHA-2), read and write |
| `../common/zip.js` | ZIP reader/writer (CompressionStream with a pure-JS inflate fallback) |
| `../common/xml.js`, `../common/opc.js`, `../common/opc-order.js` | Shared OOXML preservation graph, identities, namespace capture and schema order |
| `../common/presets.js`, `../common/geometry.js` | AutoShapes: the 187 presets drawn from DrawingML's definitions, with their adjust handles and text rectangles; connectors; the 40 text warps (LettersArt); the 54 preset pattern fills (shared with Ecrivaine and Matheuse) |
| `../common/omml.js`, `../common/latexprev.js` | Equations: OMML drawn as MathML, the LaTeX editor, and the same justification placement Ecrivaine uses |
| `js/designs.js` | Imported master/layout library, selective design changes and independent design copies |
| `js/properties.js` | Shape/text properties, tags, actions and transitions retained until their owning property changes |
| `js/model.js` | Presentation model, 15 design templates, 21 slide layouts, undo history |
| `js/render.js` | DOM/SVG renderer for slides, fills, patterns, gradients, WordArt |
| `../common/metafile.js` | WMF/EMF player, so old clip art, logos and pasted Excel/Visio graphics display |
| `../common/numfmt.js` | Excel number formats (dates, currency, percentages, sections) for chart axes and data labels, including localized `aaa`/`aaaa` weekday names (docs/matheuse.md, Formulas and calculation) |
| `../common/charts.js` | Chart model, the PowerPoint 2003 look for charts made here, datasheet and chart options dialog (17 chart types with `chart-draw.js`) |
| `../common/chart-read.js`, `../common/chart-draw.js` | Reading and drawing of charts that come from PowerPoint 2007 and later (see *Charts* below), shared with Matheuse and Ecrivaine; `js/pptx-read.js` hands them Oratrice's DrawingML readers and its colours, fills, dashes and theme fonts (`L.chart.paint`) |
| `../common/ui.js`, `../common/minibar.js`, `../common/search.js`, `../common/icons.js`, `../common/clipart.js`, `../common/looks.css`, `../common/ui.css` | Menus, command bars, combo boxes, dialogs, color pickers, tooltips, Search commands, the formatting bar after a text selection |
| `js/ribbon.js`, `../common/ribbon.js` | The Paper 2016 look's ribbon: PowerPoint's tabs and groups over Oratrice's commands ([suite.md](suite.md#the-ribbon)) |
| `../common/scout/` | Nikki, the assistant: Help ▸ Show the Assistant ([suite.md](suite.md#the-assistant-nikki)) |
| `js/editor.js` | Slide editing surface: select, move, resize, rotate, crop, draw, grid |
| `js/textedit.js` | Rich text editing, bullets, levels, AutoCorrect, tables |
| `js/format-pane.js`, `../common/format-pane.js` | Format Shape/Picture task pane, live formatting and slide-relative Size and Position |
| `js/dialogs.js` | Font, Bullets, Format AutoShape, Fill Effects, Header & Footer, Options (with Security), etc. |
| `js/panes.js` | Slides/Outline tab, notes, sorter, notes page, print preview, task panes (while open, the selected object's Picture, Table or LettersArt Tools; docs/suite.md) |
| `js/slideshow.js` | Full-screen show, 58 transitions, 50+ entrance/emphasis/exit/motion-path effects, pen, rehearse timings; a hyperlink clicked in the show shows its address to copy, never opens (docs/suite.md, Hyperlinks) |
| `js/preserve.js` | Package ownership and settings merges; model-attached media, playback, property invalidation and clipboard dependencies |
| `js/comments.js` | Legacy/modern comment ownership, author dependencies, copied identities and anchors |
| `js/diagram.js`, `js/smartart-io.js`, `../common/smartart.js` | IntelliArt (SmartArt): the diagram object, gallery, text pane, Diagram toolbar and SmartArt Tools; its SmartArt parts; the layout engine (see *IntelliArt (SmartArt)*) |
| `js/frames.js` | Opaque frame membership, geometry, diagram/VML dependencies and preview clipboard transport |
| `js/pptx-read.js` | PresentationML import (themes, masters, layouts, placeholders, table styles, charts, SmartArt, custom geometry, animations; repairs damaged packages) |
| `js/pptx-write.js` | PresentationML export (validated against the OOXML schema) |
| `js/commands.js` | Every menu/toolbar command |
| `js/dom.js` | PowerPoint object model on the open presentation (Help ▸ Oratrice DOM Console) |
| `js/dom-ir.js` | Handle protocol the VB host calls |
| `js/vb-host.js` | Immediate VB (`evalVB6`), Run Script (`runVB6`), the document-macro VM, `debugBegin` / `debugEnd` for View ▸ Melina Office Visual Basic, and View ▸ Run Form ([ecrivaine_vbs_form.md](ecrivaine_vbs_form.md)) |
| `../common/vb-ide.js`, `../common/vb-complete.js` | View ▸ Melina Office Visual Basic: one Module1, conditional breakpoints, watches, stepping, call stack, object values, expression. An edit is checked after a short pause: a wavy underline, and an Errors tab after Output; a click on a Module1 row moves to that line. Start Debug and Start Run do not run when the compile fails. Completion lists the names the caret's procedure can see, and the procedures and modules this virtual machine actually runs. Every completion name opens the same box, with its own icon. The reference note is shown when there is one. A variable, constant or member shows Type when it has one. A procedure shows Signature only when it has arguments, and Returns only when it has a return type. A member that needs a host ability this session does not have is gray, and the box says why. Keywords are listed anywhere except after a dot. A string, a comment or a date literal does not |
| `js/macros.js` | Macros in the presentation (`https://acane.net/melinaoffice/macros`) and in this browser |
| `js/dom-console.js`, `js/vb-dom-ref.js`, `../common/vb-dom-ref.js` | The DOM Console window, and the Visual Basic DOM API Reference task pane |
| `../common/officeclip.js` | Excel and PowerPoint clipboard: the HTML table or VML shapes, rather than the picture of the selection |
| `js/app.js` | Application wiring, keyboard shortcuts, clipboard, sample deck (Harbor & Pine Coffee, 16:9 on the Evergreen design: a title picture drawn with shapes, figure cards, a chart, a table, a shape timeline, a Funnel, builds) |
| `js/templates.js` | Content templates (Project Status Report, Team Meeting, Lesson, Event Announcement) for the Start Center and File ▸ New |
| `tests/oratrice/` | The real-file test harness described below |

## Opening

File ▸ Open, drag a file onto the window, or *Open a presentation* in the Getting Started pane. `.pptx`, `.pptm`, `.ppsx`, `.potx` and their macro variants open; Strict Open XML files open too. Damaged packages are repaired where possible. PowerPoint 97-2003 files (`.ppt`, `.pps`, `.pot`) are converted on opening to the `.pptx` PowerPoint would write (slides, masters and layouts, notes, colour schemes, text, pictures, shapes and connectors, tables, hyperlinks and actions, headers and footers, transitions, animations and paragraph builds, sounds and movies); a message names what wasn't converted, and Save asks for a `.pptx` name (`.pptm`, `.ppsm` or `.potm` when it has macros: its VBA project is kept whole; no automatic execution; both readable ones in the corpus). A presentation with a password to open asks for it (RC4 CryptoAPI encryption, as PowerPoint 97-2003 wrote it), again after a wrong one, and is saved encrypted with it, as PowerPoint keeps it on Save As.

Strict inputs save as standard Transitional OOXML (recorded, not shown). Same-format
saves retain the macro, template or slideshow variant and any opening password.

A picture's brightness and contrast (and Washout) are drawn as PowerPoint draws them: on a grey ramp
under 7 settings, Oratrice's greys agree with PowerPoint 2016's within 1 of 255 (`L.lumFilter`, shared
with Ecrivaine).

East Asian text is drawn with the run's East Asian font (`a:ea`, or the theme's for the presentation's
language). Format ▸ Font sets the two faces, and "(Use Asian text font)" writes the East Asian family
into the Latin slot as well. The toolbar Font box writes an East Asian family into both slots and a
Latin family into the Latin slot only, keeping the East Asian face. When the two names differ, East
Asian characters are drawn in their own face, so a Latin font that also has Chinese glyphs does not
take the Chinese. In a Chinese presentation every symbol of East Asian Width Ambiguous (the
ellipsis, the middle dot, the multiplication sign, the degree sign, the dashes, the quotation
marks, the roman numerals and the rest) is drawn with the East Asian font, including beside
digits. Accented Latin, Greek and Cyrillic keep their own font. Other general punctuation is
drawn with the font of the characters beside it. A new presentation follows the UI's language ([i18n.md](i18n.md)): its text
language, and 等线 for both faces unless that language has its own East Asian font. The default design's title, body and other styles use those theme fonts, and its bullets use the body face.

**Password-protected presentations** ask for the password, as PowerPoint does, and say so when it is wrong. Decryption happens in the browser (Agile encryption from Office 2010 on, Standard encryption from Office 2007). A presentation opened with a password is saved with the same password; Tools ▸ Options ▸ Security sets, changes or removes it (AES-256 with SHA-512, the scheme PowerPoint 2013 and later use).

## Text as PowerPoint draws it

Measured against PowerPoint 2016's PDFs (`tools/oratrice-pictures.mjs`, `tools/oratrice-vs-powerpoint.py`;
LibreOffice's TextFittingComparisonWithMSO decks, 2026-11-07, `tests/oratrice/text-fitting.test.mjs`):
the space after a paragraph and the space before the next add up; a bullet doesn't make its line taller.
Shrink text on overflow (`normAutofit`) rounds the shrunk font sizes to whole points (36 pt at 92.5% is
drawn at 33 pt), takes the line spacing reduction off the percentage (90% less 20% is 70%), and leaves
spacing and indents given in points alone. Over the 134 slides of the 8 PowerPoint-made decks with shrunk
text whose sizes fall between whole points, the difference from PowerPoint's pictures fell by 41% (no slide
worse by more than 0.6 of a point of score); of 257 slides in 53 other PowerPoint-made decks, 19 came
closer and none moved away.

## Shapes and fills as PowerPoint draws them

Insert Shapes and the Drawing toolbar open one categorized, scrollable gallery, showing all available preset shape previews directly, along with recently used shapes, text boxes, connectors, freeform drawing tools and action buttons. Home ▸ Drawing shows a three-row in-ribbon shape gallery with row navigation and a button for the full popup. It becomes the large Shapes dropdown only when the ribbon cannot fit the gallery, and expands again when there is room.

Right-click a supported shape, text box or picture and choose **Format Shape / Format Picture**, or open it from the contextual ribbon. The task pane follows selection, with Shape Options and Text Options as appropriate. Fill & Line changes solid, gradient, picture or pattern fill, line color, width and dash; Effects exposes the editable shadow. Text Options formats the text independently of its shape, including fill, outline and shadow, and text-box alignment, direction, insets, wrapping and autofit. Pictures also expose brightness, contrast, color mode and alternative text. The classic Format Object dialog is still available. Other retained effects (reflection, glow and 3-D) are not editable in this pane.

**Size and Position** opens that same pane directly on Size & Properties. A single object's width, height, scale, rotation, aspect lock and horizontal/vertical position are edited live; coordinates are relative to the slide's top-left or center. Picture scale uses the natural dimensions when available; for other objects scale uses the dimensions when the object's size controls were first opened in this session, not a persisted original-size record. Multiple supported shapes can share fill/line/text formatting; select one to edit size and position. Every property edit uses the presentation's undo history. Aspect locks are stored in OOXML, including changes to an imported shape's existing non-visual properties.

Measured the same way over the 597 PowerPoint-made decks of the corpus that PowerPoint 2016 exports
(821 slides, 2026-11-07, `tests/oratrice/drawn-as-powerpoint.test.mjs`): the summed difference from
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

Charts read from a file are drawn the way PowerPoint draws them:

* column, bar (clustered, stacked, 100 %), line (with or without markers, smoothed), area, pie, exploded pie, doughnut, XY scatter, bubble, radar, stock (high-low lines) and combinations of them, with secondary axes;
* 3-D columns, bars and pies are drawn in an oblique view with walls, rows in depth and a pie rim;
* Office's automatic axis scaling (zero kept in view unless the data stay away from it, 5 % head-room, at most ten major units), fixed minimum/maximum/major unit, logarithmic and reversed axes, display units, number formats (dates included), axis titles, crossing points;
* gap width and overlap, series and point colours (including colours that come from the chart style or a theme override), marker symbols and sizes, line widths and dashes, data labels (value, percentage, category, series name, custom text with fields, values from cells), legends in every position or placed by hand, manual plot-area layout, multi-level category labels, wrapped or turned category labels.

A chart that is not edited in Oratrice is saved exactly as it came: its XML, the embedded Excel workbook, the chart style and colour parts and any theme override travel with it, so PowerPoint can still open the data in Excel. Once the datasheet or chart options are changed (double-click the chart), the chart is written from Oratrice's model, keeping colours, labels, axis settings and gap width. New charts keep the PowerPoint 2003 look.

## IntelliArt (SmartArt)

IntelliArt is Oratrice's name for its diagrams; in the file they are Office SmartArt. Progress with PowerPoint and what is left: [smartart.md](smartart.md). Insert ▸ Diagram (IntelliArt on the ribbon, or the diagram icon of a content placeholder) opens a gallery of 26 layouts by category, each pictured in the design's colours:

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

* **IntelliArt pane** (opens in the sidebar on insert and whenever a diagram becomes selected, and closes again when the diagram is no longer selected if it opened that way; Text Pane on the Diagram toolbar or IntelliArt Tools ▸ Design): the text, one line per item, with Add Shape, Promote, Demote, Move Up and Move Down above it. Enter adds an item, Tab and Shift+Tab demote and promote it, Alt+Shift+↑/↓ move it, Backspace on an empty line removes it; the diagram follows as you type. Text typed into a shape on the slide goes back to its item too. Below the text: the layouts of the same kind (More Layouts… for the gallery), the colours and the styles, each pictured as it would look on this diagram, then Reset Graphic and Convert to Shapes.
* **Diagram toolbar / IntelliArt Tools:** Add Shape (after, before, above, below), Promote, Demote, Move Up, Move Down, Change Layout (keeps the text), Change Colors, Styles (the same pictured choices as the pane), Reset Graphic, Convert to Shapes. Delete on a shape removes its item.
* **Colors:** two from the design's theme (Colorful: each item its own accent; and a range from the theme's most vivid accent into a neighbouring hue), then 13 palettes of our own that look the same in every design: ranges from one colour to another item by item (Ocean, Aurora, Lagoon, Midnight, Berry, Sunset, Fire, Amber, Forest, Slate) and a colour per item (Vivid, Jewel, Pastel). They are saved as fixed colours. Accent choices from older files (one accent, its shades, Dark 2) still open and save.
* **Styles**, in three design languages. *Filled:* Simple Fill, Flat, White Outline, Subtle Effect, Soft Gradient, Moderate Effect, Intense Effect, Lifted, Gloss (flat, soft or rich top-to-bottom gradients, white edges, drop shadows). *Outlined:* Outline, Outline Card (the slide's background inside a coloured edge, text in the item's colour). *Tinted:* Tinted, Tinted Outline (a pale wash of the colour, deep on a dark slide, text in the item's colour). Coloured text is made deeper (or lighter on a dark slide) where it would be faint. Gradients and shadows come from the theme's style matrix, which the themes Oratrice writes fill in (`L.model.FMT`), so PowerPoint draws them as Oratrice does; a theme from another file keeps its own matrix, which PowerPoint uses for these styles while Oratrice draws its own.
* **Formatting one shape** (fill, outline, font colour, bold, italic, through the usual commands) is kept on its item: it survives Add Shape, a new layout or resizing, is saved in the SmartArt data as PowerPoint stores it (the point's shape properties and text run), and comes back on reopening. Reset Graphic removes it.
* **Layout:** resizing lays the diagram out again. All items show their text at one size, the largest at which every item fits (with room to spare for applications that draw text wider). A new diagram (and Reset Graphic) starts with Moderate Effect (a soft gradient and shadow) in the Ocean palette (cyan into indigo). Theme colours follow a new design or colour scheme: accents too close to the slide background are skipped, and their text takes whichever of the theme's two text colours stands out more from the fill.
* **Saving:** a diagram made or edited here is saved as real SmartArt: the data (its items), our own layout, style and colour definitions (`https://acane.net/melinaoffice/diagram/…`, written from our layouts, not copied from Office's), and the drawing of its shapes for applications that do not lay SmartArt out themselves. Each presentation point names that layout's `uniqueId`, and the layout's nodes are numbered through the whole definition (`n000`, `n001`, …). Model ids are stable, so an unedited diagram saves byte for byte. Reopened in Oratrice, it is editable again.
* **In the sample deck and templates:** the sample's "How we choose a city" is a Funnel; the templates use a Basic Chevron Process (Project Status Report), a Vertical Process agenda (Team Meeting), a Basic Radial (Lesson) and a Basic Timeline (Event Announcement). Decks built in code use `L.diagram.make(pres, slide, placeholder or box, layout, lines)`, where a tab before a line makes it a sub-item.
* **SmartArt PowerPoint made** in a layout we also have (Office's `default`, `orgChart1`, `hierarchy1`/`2`, `vList2`, `hList1`, `process1`/`2`, `chevron1`, `hProcess11`, `cycle2`/`3`, `radial1`, `venn1`/`3`, `target1`, `funnel1`, `matrix3`, `pyramid1`/`2`/`3`; `OFFICE` in `smartart-io.js`) opens as an editable diagram: its items, colours and style are read from the file, and it is shown and saved exactly as PowerPoint made it until its items are edited here (text pane, typing in a shape, Add Shape, a gallery). From then on it is laid out and saved with our layout of the same name (a toast says so when it happens; the save records the change). Changed only as shapes (moved, a shape recoloured, ungrouped), it is kept or converted as other SmartArt is. Diagrams with picture-filled shapes stay as they came. Each item is one paragraph of plain text here, so an item with several paragraphs is joined into one line when the diagram is first edited, and an org chart's assistants become ordinary members.
* **Other SmartArt** (layouts we do not have) is shown and kept as before (*Opaque frames*); editing its contents converts it to shapes, with a notice.
* **SmartArt saved without its drawing** (PowerPoint 2007 wrote none; some files carry an empty one), which PowerPoint lays out from its definition, is laid out by our engine when we have its layout (an organization chart's nine people, where one box was drawn before), otherwise as rough boxes, cycles, trees or bands by its kind; the file's parts are kept as they came.
* **Text in SmartArt shown as it was saved** sits in the box the drawing gives each shape's text (`dsp:txXfrm`), turned by that box's own rotation on top of the shape's, so text in a shape turned upside down reads upright, as PowerPoint draws it (`smartart-rotation2`, `tdf145528_SmartArt_Matrix`, 2026-11-07).
* **Equations in imported diagrams** stay as `a14:m` runs, including when a diagram is converted to shapes. They move, copy and survive undo/redo and drafts as a unit; typing before or after one adds ordinary text without changing its formula. An equation that is not edited is saved unchanged. Double-click, or Edit Equation, opens the LaTeX editor; Update writes that LaTeX back as OMML. Diagrams containing equations keep their imported shapes instead of entering the plain-text IntelliArt pane. The preview draws the equation as MathML, the same structures Ecrivaine draws. When edited contents become ordinary shapes, the existing conversion notice identifies the slide and its audit detail lists the diagram parts actually removed. In the `tdf131553` reduction, PowerPoint 2016 now retains all four equation text tokens after conversion, previously zero; placement still differs by up to 1.19 pt from the original diagram (2026-11-04).
* **Measured on the corpus** (2026-10-10, `tests/oratrice/smartart-office.py`): of the 43 decks with a mapped layout (50 of their 84 diagrams open editable), every unedited save keeps every diagram part byte-identical; editing one diagram in each (42 decks) gives saves with no new `package.py` findings and no Open XML SDK diagnostics, and each reopens with that diagram editable. LibreOffice draws the edited diagrams.

Checked (2026-10-10): a deck with one diagram per layout (26) passes the Open XML SDK validator and `package.py`; LibreOffice 25.2 draws every one from the saved drawing (upside-down layers are drawn as outlines so their text stays upright); reopened in Oratrice all 26 are editable, and editing one rewrites only its parts (the other 25 byte-identical). With the first ten, LibreOffice also re-saved them as SmartArt and Oratrice reopened that copy with all ten editable. PowerPoint opened our hand-written process diagram with and without the drawing and edited it (text pane, Add Shape, Change Colors); PowerPoint lays SmartArt out from the definition, never from the saved drawing, so each diagram is saved with a definition that places its shapes where Oratrice draws them (progress and the PowerPoint rounds: [smartart.md](smartart.md)).

## Equations

Insert ▸ Equation (and Equation in the ribbon's Symbols group) opens a LaTeX editor with a live preview. Insert adds the equation at the caret in the text box. An equation is one run: double-click it, or Edit Equation on its menu, to change the LaTeX. Update writes that LaTeX back as OMML and stays disabled while the LaTeX has a syntax error. There is no Change to Display or Change to Inline, as in PowerPoint: a new equation is a display equation, and Justification (Left, Right, Centered, Centered as Group) is on the equation's menu when the paragraph is justified, grey otherwise. Ecrivaine keeps that switch, in the body and in a text box, as Word does. The choice is saved as `m:jc`. Left, Right and Centered place the equation that way. Centered as Group centers one equation, centers a group of equations that stay aligned with each other, and puts an equation number on the right margin. A display equation that shares the paragraph with other text breaks to the next line. That placement is the same one Ecrivaine uses, including for an equation in a text box there. An equation that is not edited is saved as the `a14:m` it was opened with. One that is edited, or whose justification is changed, is written as an `a14:m` choice with the linear text as its fallback.

## Tables

Pasting a range copied in Excel, or a table copied in PowerPoint, inserts a table on the slide: the cells, their text and the formatting in the clipboard HTML (bold, colour, font, fill, alignment, borders, merged cells). Shapes copied in PowerPoint come in as shapes when that HTML describes them. Both programs also put a picture of the selection on the clipboard; that picture is used only when the clipboard has no table and no shapes. One cell pastes as text. Pasting while text is being edited leaves the text and puts the table on the slide.

The Home ribbon's Paste menu and the right-click Paste Special submenu show Paste Options: Keep Source Formatting, Match Formatting, Keep Text Only, and Paste Special. Keep Source Formatting and Match Formatting paste the copied Oratrice objects; Keep Text Only inserts the clipboard text as plain text.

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
RGB value. A border button sets that edge of the whole cell selection. The Borders menu is a grouped
list; an item whose edges are already on the selection is shown in the look's selected colour. Inside
Horizontal and Inside Vertical set only those internal edges. The line between two cells is stored on
both, so the selection keeps one line. A border-width edit preserves its colour; choosing a different explicit colour replaces it.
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
save. Oratrice displays their poster pictures; the video sample passed Office batch 1.
Moving, resizing, cropping, duplicating, copying between decks and draft recovery preserve the media.
Replacing the media picture converts it to an ordinary picture; the Compatibility Checker tells the
user before the download that it will no longer play.

## Testing against real presentations

`tools/corpora.sh` pins the LibreOffice, Apache POI and Open XML SDK files used in the current figures
below. `tests/oratrice/corpus.js --lossless` exercises save/reopen, actual history operations and
suite draft recovery. The rendering mode also rasterizes slides for comparison with LibreOffice;
`viscompare.py` and `triptych.py` inspect layout differences. Open XML SDK and independent ZIP/XML
checks compare each output with its original. Earlier broad-corpus results are archived with the
run history, rather than presented as measurements of the current writer.

The UI/password/chart harnesses remain in `tests/oratrice/`. Commands, failure accounting and
Office review batches are documented in [testing.md](testing.md).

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
including the corrected fixture described below. Reports: `~/corpora/results/lossless-final-984eaf3/oratrice/`.

Oratrice regenerates slides and keeps package dependencies and unsupported properties beside the model.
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
Strict-to-Transitional conversion, edited chart/opaque-frame content, and edited notes-page formatting.
Form-control or field markup that requires conversion is also reported. The full-corpus LibreOffice
results are above. The **15 PowerPoint batch-4 samples rebuilt from `56de065`** pass package/SDK
and LibreOffice with expected counts. Their previous-writer differences are reviewed, and the user
accepted all 15 in PowerPoint. Fresh LibreOffice checks of those exact handed-off files also pass;
hashes and results are in `~/corpora/results/office-accepted-2026-10-09/`. The accepted checklist is
`~/Downloads/lossless-check/office-batch-4/CHECKLIST.md`.

The user accepted the PPTM video, VBA and authors/handout samples in Office batch 1. The slide-6
repair is fixed and confirmed in PowerPoint: presets write complete adjustment lists and masters
share an identity space with layouts. All 15 suite batch files open in LibreOffice with unchanged
counts. Strict conversion passes **85 presentations / 340 emitted states** against original
package/SDK diagnostics; the Strict presentation sample passed Office batch 2. Rewritten parts now
hoist fragment namespace declarations and `mc:Ignorable` to the root. The fresh namespace sample
passes PowerPoint, package/SDK and LibreOffice with unchanged slide count. Opaque parts retain their
bytes. Current full reports and exceptions are in `~/corpora/results/lossless-final-984eaf3/oratrice/`.
The convention scan has 163 signatures, with no additions; removing rotation/flip attributes from
graphic-frame transforms removes three signatures from the preceding scan. Focused checks remain in
`~/corpora/results/oratrice-group-2026-10-09/` and `~/corpora/results/review-fixes-2026-10-09/`.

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
| Edit notes text | Regenerate the notes page and report its formatting conversion |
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
No production writer changed for this fixture defect. Evidence: `~/corpora/results/office-batch-7-repair-2026-10-09/`.
All 15 batch-4 samples passed PowerPoint. Reports:
`~/corpora/results/oratrice-preservation-2026-10-09/designs-*` and
`~/corpora/results/review-fixes-2026-10-09/designs*`.

### Sections and custom shows: edit behavior

| Edit | Save behavior |
|---|---|
| Save unchanged slides | Keep original slide IDs, the relative position of the slide and notes master lists, section names/IDs, empty sections and custom-show order, including repeated show entries |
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
`~/corpora/results/oratrice-preservation-2026-10-09/membership-*`.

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
`~/corpora/results/oratrice-preservation-2026-10-09/comments-*` and
`~/corpora/results/review-fixes-2026-10-09/*comments*`.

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
`~/corpora/results/lossless-evening-review-2026-10-09/`.
Of 959 diagram, embedding, ink and model dependency parts, 928 are byte-identical, ten are Strict
conversions, three remove missing optional cache references, and 18 are unreferenced orphan parts
in one damaged source. Five edited samples open in LibreOffice with expected slide counts.
All four pages load without console errors.
All 15 batch-4 samples passed PowerPoint. Reports:
`~/corpora/results/oratrice-preservation-2026-10-09/frames-*`.

An object conversion/removal notice also accounts for its unreachable opaque dependency parts;
these no longer add generic part-loss notices beside the specific explanation. The focused SmartArt,
animated SmartArt and OLE deletion cases pass all nine saved/history package/SDK comparisons.
Unrelated orphan parts and distinct animation conversions remain reported.

### Shape properties, tags, actions and timing: edit behavior

| Edit | Save behavior |
|---|---|
| Change shadow, fill, line, crop or picture treatment | Replace that property only; retain sibling effects, 3-D and extensions |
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
counts. Four pages load without console errors. All 15 batch-4 samples passed PowerPoint. Reports: `~/corpora/results/oratrice-preservation-2026-10-09/properties-*`.

## Known limits

* A picture bullet is drawn as its picture and saved as one; Format ▸ Bullets and Numbering offers only character and number bullets, so choosing one there replaces it.
* A slide with colours of its own (a theme override: PowerPoint writes one for a slide whose colour scheme differs from its master's) is drawn and saved with them; applying a colour scheme to such a slide leaves its own colours in place.
* PowerPoint 97-2003 files are opened by conversion and saved as `.pptx`. Macro-enabled OOXML variants keep their VBA; see *What a save keeps, converts and drops* for the remaining preservation gaps.
VBA in a `.pptm` file stays in the package and is never run automatically. Tools ▸ Macro ▸ Macros runs supported native VBA source using the existing VB6 engine. Help ▸ Oratrice DOM Console runs VB6 against the open presentation and does not see those saved macros.
* SmartArt in a layout Oratrice does not have is displayed as grouped shapes and keeps its original frame until the group's content is edited or ungrouped; PowerPoint SmartArt edited here takes our layout of the same name, so its look in PowerPoint changes to ours (*IntelliArt (SmartArt)*). When a file carries only diagram data, Oratrice draws it with a built-in layout family, so unusual layouts can look simpler in the editor.
* 3-D charts are drawn in a fixed oblique view (no perspective, no lighting); surface charts, trendlines and error bars are not drawn (they are kept in unedited charts).
* Embedded OLE objects and ActiveX controls import as their preview pictures. An ActiveX control whose picture was not changed is saved as the control; changing the picture saves that picture and the control stops working. A picture that also carries another version (a PDF or SVG beside a PNG) keeps both until the picture itself changes. A PowerPoint 97–2003 organization chart is kept as a diagram: moving or scaling it keeps the original, and any other edit replaces it with an empty rectangle and says so. A new presentation's pen is preset red; a colour the user picks is stored as that colour. A slide, picture or shape the user deleted is recorded as deleted.
* Fonts that aren't installed fall back to metric-compatible ones: Carlito, Caladea and Gelasio (for Calibri, Cambria and Georgia) are served with the site, and Save as Web Page embeds the ones its slides name; Arial, Times New Roman and Courier New use the computer's own copies or the Liberation/Arimo/Tinos/Cousine fonts of the same widths where installed.
* **Computer Modern** is a bundled serif family in the Font box. It works offline without a system installation, and Save as Web Page embeds the faces the slides use.
* Tools ▸ Spelling (F7) checks the slides' text with the suite's own English dictionaries (U.S. or U.K., from the presentation's language): text boxes, shapes and table cells, not the notes, a LettersArt's text or fields. As you type, the browser's own checker underlines words (Tools ▸ Options ▸ Spelling and Style).
* Tools ▸ AutoCorrect Options: Office's replacement list as you type (the suite's one list, as in Ecrivaine and Matheuse), with your own entries kept for the next time; Correct TWo INitial CApitals, Capitalize first letter of sentences and smart quotes, each of them on or off.

## DOM Console

Help ▸ Oratrice DOM Console opens a modeless window on this page. The language starts as Visual Basic 6. A line is one statement (`ActivePresentation.Slides(1).Shapes.Title.TextFrame.TextRange.Text = "Hello"`). `?` reads a value. Run Script compiles a standard module whose entry is `Sub Main`. A compile error opens a message and does not run; Save does the same and does not write the macro. Debug.Print is written to the Output box when the statement runs, so the line is visible while a message box is still open. The default sample writes the title placeholder. JavaScript in the same window can call `evalVB6` and `runVB6`. DOM API References opens the Visual Basic DOM API Reference on the task pane (`js/vb-dom-ref.js`). That page lists the members this app runs and how they differ from Microsoft VBA. A change to a member updates [oratrice_dom_api_specifications.md](oratrice_dom_api_specifications.md) and that file together.

The members, the gap codes (`G-TEXT`, `G-ENGINE`, `G-HOST`) and the worked calls are in [oratrice_dom_api_specifications.md](oratrice_dom_api_specifications.md). The handle protocol is [oratrice_dom_ir_specifications.md](oratrice_dom_ir_specifications.md). Milestones M1–M5 are implemented ([oratrice_dom_ir_porting_milestones.md](oratrice_dom_ir_porting_milestones.md)). The VB schedule P1–P6 is implemented ([oratrice_vbs_support_schedule.md](oratrice_vbs_support_schedule.md), [ecrivaine_vbs_form.md](ecrivaine_vbs_form.md)). Paste `tests/oratrice/vb-milestones-sample.js` into the console with the language set to JavaScript, then run `await runVbMilestones()`. The Node checks are `node --test tests/oratrice/vb-m1.test.js` through `vb-m5`, plus `vb-host`, `vb-eval`, `vb-run` and `vb-macros`. The engine bundle is gitignored; `node tools/vb6/build-engine.mjs` writes it.

## Macros

Tools ▸ Macro ▸ Macros (Alt+F8), and View ▸ Macros on the Paper 2016 ribbon, open the shared Macros window. The first time, a notice titled “Notice on Macros in Oratrice” comes first. OK opens the window. Closing the title does not. “Never show this message again” stays unchecked until it is checked and OK is clicked. The flag is `oratrice.macroNotice`, so Ecrivaine keeps its own.

In Paper 2016, File ▸ Customize (or right-click a ribbon tab ▸ Customize) opens the Ribbon page. Choose a tab and a macro from Current Document or All templates and documents; add it to that tab’s custom macro group, rename it, select an icon, reorder or remove it. Browser preferences stay separate for each app. Document commands resolve in the active document and cannot run until Options ▸ Security ▸ Trust execution of ActiveX code in this document is enabled. Trust applies only to the open document and its unchanged project, is never written to the file, and is reset on reopening or changing project source/bindings. Supported document control events use the same gate; browser-wide macros remain separate. New document macros are stored as native VBA projects in macro-enabled Office files. Tools ▸ Macro ▸ Macros lists supported standard-module procedures; Run requires the current document to be trusted in Options ▸ Security, and Edit opens the existing Run Script editor. Create adds a standard module to an editable native project. Delete removes the selected standard Sub, preserving the other procedures and imported module identity; Undo restores the macro. Ambiguous or protected source cannot be deleted from this dialog. The original binary stays intact when VBA is not edited. Legacy private XML macros remain readable and can be explicitly migrated with Migrate VBA. The Visual Basic IDE still supports its standalone module workflow, with File and Debug ribbon tabs sharing the document project editor’s theme and command layout; File ▸ Open Document VBA Project opens a separate project editor with module and class source, reference inspection, compilation, explicit execution and multi-module debugging. The native project editor and VBA7 virtual Win32 runtime are partial implementations. Remove Module supports source-only standard and regular class modules; imported binary and document modules cannot be removed. Reference management and general Office document lifecycle events remain partial. Native form and document-control events are supported. Native UserForms support modal and modeless execution and a Control Editor for supported flat and nested designs. The toolbox includes Label, TextBox, CommandButton, CheckBox, OptionButton, ToggleButton, ComboBox, ListBox, Image, TabStrip, SpinButton and ScrollBar. New and imported UserForms can contain Frame and MultiPage controls with nested controls and editable pages. Full property and control coverage and Office acceptance are pending. Saved native VMs are isolated per open owner, and native runs cannot invoke external host capabilities. See the M4–M6 stabilization record for remaining execution and preservation gaps. See [Native VBA Support](native_vba_support_spec.md) for implementation scope and pending Office acceptance. The All templates and documents list stays in the browser, not the presentation.

Explicit native macro runs can remember consent for the current open project until its code or document bindings change; draft runs and document actions still ask. Insert ▸ Controls in the Classic look offers native slide ActiveX, properties, event editing and macro actions. View ▸ Run Form uses the shared VB6 importer, portable browser controls and designer workspace. The form designer edits collection values, supports control renaming with event source and undo/redo, supports event selection and code navigation, and can export a native VB6 source ZIP or a `.vb6web` browser project containing the full portable design, source and resources. In Document VBA Project, Add UserForm and Import Form Project… create supported native form drafts; select a UserForm to enable Control Editor… for design and event source. Control Editor can insert, delete and reorder supported controls and edit their stored bounds, captions, supported fonts and tab order in flat and nested forms. Imported Frame and MultiPage controls support editing and renaming nested controls, including scoped event source, and adding, deleting or reordering pages with native substorage and ID allocation. At runtime supported MSForms ProgIDs can be added to UserForms, Frames and MultiPage pages using Controls.Add. TabStrip supports editing its stored tabs, including names, tips and flags. The UserForm event selector opens native event source and inserts the corresponding VBA signature. Preview Form displays the design without running VBA, including supported Frame and MultiPage children. The document VBA editor groups icon commands in Project, Forms and Run & Debug ribbon tabs, with a separate macro-name row. Its caption shows the document name, VBA project and code page; in the Aero looks the title and ribbon tabs share the window glass. The form designer, preview and running windows follow the current look for system colours and standard controls while retaining authored colours and dimensions. Oversized previews and running forms fit the available width without a window-level horizontal scrollbar. See [M7 implementation progress](native_vba_support_spec.md#m7-implementation-progress) for the incomplete coverage and tests. Shape macro actions use the native PowerPoint action relationship syntax; Action Settings can select a project macro and a show click asks before executing it.

Developer ▸ Controls ▸ Insert ActiveX Control places a supported Forms control on the slide. Control Properties edits supported fields and the control name. Control Action assigns a native slide macro action to the control preview, and the portable control dispatches it on a show click after authorization. Control Events creates or opens a private procedure in the owning slide module, using the persistent slide ID.

Open Tools ▸ Macro or the Paper 2016 Developer tab for direct access to New UserForm, Import Form Project and UserForm Project. Slide Show uses the portable control renderer for supported imported Microsoft Forms ActiveX controls. Play-time interaction is local to the slide show. The annotation canvas accepts input while a pen or eraser is selected. Select the control's preview and open Format ▸ Control Properties, or Developer ▸ Controls, to edit supported properties in the original native storage. Preview regeneration covers the supported picture-based controls. Runtime input in Slide Show requires project authorization. Supported imported ActiveX copies retain their own native control and binary parts.

Edit and Create open the DOM Console on that macro. Run there compiles the buffer with the other saved macros. Run Script from the console, without a macro, is still `runVB6` and does not see them. Step Into and Organizer stay disabled. `node --test tests/oratrice/macros.test.mjs` checks the part, undo and the browser list.

View ▸ Melina Office Visual Basic opens a modeless window of that title that debugs one standard module, Module1, against the open presentation. Start Debug stops on enabled breakpoints. A condition that is False, 0 or empty continues without stopping; a condition that fails to evaluate stops and writes the error to Output. Double-clicking a line number edits that breakpoint's condition and whether it is enabled. Start Run does not install breakpoints. Continue, Step Into and Step Over are statement steps. The Breakpoints tab shows the line, the condition and the source at that line. A call-stack row shows the line and the procedure name, and jumps to that line when it is in the editor. Expression evaluates only while paused. Each enabled watch is evaluated at that pause, and a row whose value changed is shown on the stronger highlight. Dragging an edge or a corner changes the window's size. The next time the window opens, it has the width, height and place it had when it last closed. The bar between the editor and the lower area changes their heights. That editor height is kept, and the next time the window opens it is the same. The project is a JSON file. Closing the window stops the session. It does not design a form, and it is not the macro editor. View ▸ Run Form opens a `.frm`, and any `.bas`, `.frx` or `.vbp` selected with it. The window is a Melina Office dialog. Events run on the VB6 engine. A change to the presentation still goes through the DOM IR ([ecrivaine_vbs_form.md](ecrivaine_vbs_form.md)).
