# Ecrivaine — Web Edition

A Word 2003–style word processor written in plain HTML and vanilla JavaScript (no build step, no
libraries). It reads and writes Office Open XML (`.docx`, `.docm`, `.dotx`, `.dotm`) files.
In a ribbon look (Golden Gate, the default, or Ribbon 2010; Help ▸ Theme, or Tools ▸ Options ▸ General ▸ Theme) a
ribbon with Word 2016's tabs (Home, Insert, Design, Layout, References, Mailings, Review, View and
the tool tabs) takes the place of the menus and toolbars. Home's Styles group is a gallery of the document's quick
styles. A sample is drawn in the style on a background that follows the current look, and the style's name is
under it. The arrow opens the full gallery, with New Style, Clear Formatting and Styles and Formatting
along the bottom. In classic looks, Format ▸ Styles and the Style box on the Formatting toolbar
open the same gallery. The mini toolbar uses the Style box in every look. The box shows the current
style name, accepts a typed name, and keeps the previews in the dropdown gallery.
Right-click a style to update it from the selection, modify it, select every instance, rename it or take it out of
the gallery. The arrow by the group's name still opens Styles and Formatting. Reveal Formatting stays on the Format
menu and on Shift+F1.

**Home ▸ Paragraph ▸ Shading** adds a background to selected text, whole paragraphs, or selected table cells.
With just a caret it shades the current paragraph or table cell. The arrow opens theme colors and their tints
and shades, standard colors, No Color and More Colors. The main button reapplies the last choice. Table Tools ▸
Design shades cells, including when text is selected inside a cell. Shading is also on the mini toolbar and the
classic Formatting and Tables and Borders toolbars. Theme colors keep their theme links in DOCX, and Word updates them when its
document theme changes.
Font, border, drawing and page colors use the same palette. Automatic is available for colors that can follow
the document's default, such as font color. Text Highlight Color has its own set of highlighter colors.

The Font dialog's **Advanced** tab groups scale, spacing, position and kerning under **Character Spacing**.
**OpenType Features** controls ligatures, number spacing, number forms, stylistic sets and contextual
alternates. The preview and document use the selected features where the font supports them. DOCX saves
these settings on the text or style. The legacy Text Effects tab is hidden, and existing text animations
stay in the file.

In the Classic looks, drag the dotted grips to float the menu bar or a toolbar. Drag the floating menu bar by its title back to the top to dock it. See [Looks](suite.md#looks).

In the web app, **Save** and **Save As** keep files in the browser’s Recent Files. **Save and Download** opens the format and filename dialog and downloads a copy. Browser autosave updates supported documents already saved there and keeps recovery drafts for new files. See [browser saves and recovery](suite.md#recent-files-and-unsaved-versions).

## Using it

Open https://acane.net/melinaoffice/ecrivaine/. It starts with a blank document (`Document1`). The first time, the task pane stays closed on every device; opening it keeps that choice ([suite.md](suite.md#the-ribbon)). The app is `public/ecrivaine/`; every path below is relative to it.
Everything runs in the browser: there is no back end, no account and no network service behind any
feature. The proofing dictionaries are fetched at run time from `../common/dict/` (shared with Matheuse),
so the site is served rather than opened from disk (a `file://` page cannot fetch them; editing still
works, but spelling and the thesaurus stay off). To run it locally, see [testing.md](testing.md).
The metric-compatible fonts (see *Rendering notes*) are served with the site from `public/fonts/`.
The status bar ends in a zoom slider (10–500%, with 100% in the middle). The percent can be edited, and the slider moves the zoom as it is dragged. A pinch over the page zooms it; two-finger scrolling moves the page. A finger held within 10px of where it landed opens the right-click menu at the press, even when text is selected. A slide past that shows the formatting bar one line above the caret. A pinch on the toolbars or the status bar does not zoom the window. Typing keeps the page still while the caret is in the top nine tenths of the window. Once the caret's line reaches the bottom tenth, the page moves up by that line and the caret stays on that line. A line that has left the top of the window is brought back to the top edge.
In Print Layout, double-click the gray gap between two pages to hide the white space there: the top and bottom margins (and the header and footer in them) drop away, and a little of each margin stays so the pages meet on a black line. Double-click that edge to show the margins again. Tools ▸ Options ▸ View ▸ White space between pages is the same switch. Reading Layout, Print Preview and printing keep the whole page.
The left navigation pane has icon-only Document Map, Thumbnails and Find and Replace tabs, with tooltips naming each. Edit ▸ Find / Replace (Ctrl+F / Ctrl+H, Command on macOS) opens the search tab: results update as you type, show the matching text in context and jump to the selected occurrence. Find advances through matches; Replace and Replace All use the normal document undo history. The Settings menu opens Advanced Find & Replace, the original dialog with wildcards, formatting, scope and Go To options. View ▸ Thumbnails opens the Thumbnails tab, showing page previews that jump to their pages in Print Layout and Reading Layout.

Advanced Find and Replace can treat Japanese spellings as the same word. Tools ▸ Options ▸ Japanese Find (File ▸ Options in a ribbon look) lists the eighteen equivalences: case, width, kana, old kana, contractions, the ba/va and similar pairs, cho-on and vowel length, repeat marks, variant kanji, and equating punctuation or spaces. They apply while Sounds like (Japanese) is on, in that dialog and in file search and Mark All. The switch is off until it is turned on, except in a Japanese UI, where it starts on. Wildcards, Sounds like (English) and Find all word forms turn it off. Match case in Find still requires the same case.
Selecting text with the mouse or the keyboard shows a small formatting bar just above and to the right of the pointer (in the Windows 7 look, a glass window with the controls drawn on the glass): font, size, grow and shrink, clear formatting, highlight, font colour, bold, italic, underline, strikethrough, subscript, superscript, bullets, numbering and the style list. It starts partly see-through, becomes solid while the pointer is on it or on a menu it opened, and fades out with the distance from where it opened, gone past 50 pixels. Once it has faded out it stays hidden until the next selection. A caret, typing, Escape or scrolling the page also puts it away.
Help ▸ Ecrivaine DOM Console (File, in the Paper 2016 look) opens a terminal on this page. What you run there uses the open document and stays on the machine. The bar under the title is Copy, Paste, Clear, DOM API References, and Language. Language is Visual Basic 6 or JavaScript; Visual Basic 6 is selected until you choose the other, and the choice is kept. Choosing a language clears the terminal and prints that language's welcome. Closing the window is the title's close button. Paste puts the clipboard into the terminal; when that text does not arrive, a box takes the paste and OK puts it in. DOM API References opens the Visual Basic DOM API Reference on the task pane. That page lists the Visual Basic this app runs, how it differs from Microsoft VBA and VBScript, and the members on the open document. It stays open beside the console.

Visual Basic 6 runs each finished entry with the Immediate session. Enter runs a finished line. Shift+Enter, a line ending in `_`, or an unfinished `Sub`, `Function`, `If` or `With`, keeps the line open. Assign with `x = 1`. The name stays, and a later line can use it. `?x` prints the value. A whole script is not compiled here. Run Script, on the bar only in Visual Basic 6, opens a modeless window: an editor, a read-only Output box, Run and Close. Run compiles the buffer and runs `Sub Main`. A compile error opens a message and does not run. Save, including Save when closing or switching macros, does the same and does not write the macro. Each Run replaces the Output box with that run. Debug.Print is written into that box when the statement runs, so the line is visible while a message box is still open. The editor text and that output remain after a refresh. When that editor has never held a script, or the script was empty when the window last closed, it opens on a welcome `Sub Main`. The comments welcome the user, say to write Visual Basic and click Run, and link to the Word VBA object model. The procedure inserts one sentence at the cursor. A macro opened in the same window keeps its own source. That window does not call macros stored in the document.

Tools ▸ Macro ▸ Macros (Alt+F8; View ▸ Macros in the Paper 2016 look) first shows a notice titled Notice on Macros in Ecrivaine, unless Never show this message again was checked the last time OK was clicked. The box is unchecked when the notice opens. The notice explains explicit execution and the supported language and document feature subset. OK opens the Macros window. The title's close button leaves it closed. The window lists macros. Macros in is Current Document or All templates and documents. Current Document is selected when the window opens. Its macros stay in the open document, and Run, Edit, Delete and Create behave as before. All templates and documents keeps a separate list in this browser, the same list for every document opened here. Choosing it lists, runs, edits, deletes and creates only that list. Step Into and Organizer stay disabled. Run closes the window and runs the saved macro. Edit and Create close it and open the Run Script window with that macro's name, which cannot be edited there, and a Save button. A name that is not one identifier as the Visual Basic lexer reads it — a letter, underscore or code point from U+0080 through U+FFFF, then those or digits, with one optional type suffix, or a bracketed name — is refused at once. The message says the procedure name is not a legal Visual Basic identifier, and dismissing it closes that window. Run Script opened on its own has no macro name to check. Save writes the source back to where that macro is kept. Run in that window tries the buffer together with the other macros in the same list, without saving. Closing it with unsent changes asks whether to save. There is no macro recording.

View ▸ Melina Office Visual Basic (and the same command on the classic menu) opens a modeless window of that title. It edits one standard module named Module1 and debugs it against the open document. File ▸ New Blank Project starts from Sub Main, with the comment Insert your code here and a blank line (with 4 spaces) before End Sub, and clears the breakpoints and Output. File ▸ Open Project reads a JSON file that keeps the source, the breakpoints (a line, a condition and whether it is enabled), the watches, the expression and the last result. An older project whose breakpoints are only line numbers still opens. File ▸ Save Project (Ctrl+S) stores the source, the breakpoints and the Output text in this browser; the next time the window opens, that is what it loads. Nothing is stored until Save Project. File ▸ Save Project As writes the JSON file. Open Visual Basic File puts a source file into the editor and leaves the breakpoints. Clicking the line-number gutter sets or clears a breakpoint on that line. Double-clicking a line number opens a small panel with that line number, its condition and whether the breakpoint is enabled; OK writes them back, and Cancel leaves them. An empty condition always stops. Start Debug (F5) runs Sub Main and stops on the enabled breakpoints. A condition is evaluated there: False, 0 and an empty value continue without stopping, and a condition that fails to evaluate stops and writes the error to Output. Start Run runs the same module and does not install breakpoints. While the program is paused, Continue, Step Into and Step Over are the virtual machine's statement steps. The Breakpoints tab lists each breakpoint with its line, condition and the source at that line. A call-stack row shows the line and the procedure name, as in Line 71| Bind, and jumps to that line when it is in the editor. Object values are the paused frame: a scalar is shown as its value, and an object as [Object]. Expression evaluates in the selected frame, and only while paused. Each enabled watch is evaluated at that same pause. A row whose value changed since the previous pause is shown on the stronger highlight; the first value, and a row that was not evaluated this pause, are not. Debug.Print is written to Output. Holding the pointer over a name shows that name's signature or type. While Ctrl is held, that name is drawn as a link. Ctrl+click jumps to its definition in this module. Holding the pointer over an error's wavy line shows that error. A status bar along the bottom reads Ready while the program is idle, Running while it runs, Triggered Breakpoint when a breakpoint stops it, Triggered Error Interrupt when a run-time error stops it, and Break when a step stops it. Dragging an edge or a corner changes the window's size. The next time the window opens, it has the width, height and place it had when it last closed. The bar between the editor and the lower area changes their heights, and a later resize of the window keeps that proportion. That editor height is kept, and the next time the window opens it is the same. Closing the window stops the session. This window is not the document-macro editor, so Step Into in Macros stays disabled, and it does not design a form. View ▸ Run Form opens a `.frm`, and any `.bas`, `.frx` or `.vbp` selected with it. The window is a Melina Office dialog. Events run on the VB6 engine. A change to the document still goes through the DOM IR ([ecrivaine_vbs_form.md](ecrivaine_vbs_form.md)).

In Paper 2016, File ▸ Customize (or right-click a ribbon tab ▸ Customize) opens the Ribbon page. Choose a tab and a macro from Current Document or All templates and documents; add it to that tab’s custom macro group, rename it, select an icon, reorder or remove it. Browser preferences stay separate for each app. Document commands resolve in the active document and cannot run until Options ▸ Security ▸ Trust execution of ActiveX code in this document is enabled. Trust applies only to the open document and its unchanged project, is never written to the file, and is reset on reopening or changing project source/bindings. Supported document control events use the same gate; browser-wide macros remain separate. New document macros are stored as native VBA projects in macro-enabled Office files. Tools ▸ Macro ▸ Macros lists supported standard-module procedures; Run requires the current document to be trusted in Options ▸ Security, and Edit opens the existing Run Script editor. Create adds a standard module to an editable native project. Delete removes the selected standard Sub, preserving the other procedures and imported module identity; Undo restores the macro. Ambiguous or protected source cannot be deleted from this dialog. The original binary stays intact when VBA is not edited. Legacy private XML macros remain readable and can be explicitly migrated with Migrate VBA. The Visual Basic IDE still supports its standalone module workflow, with File and Debug ribbon tabs sharing the document project editor’s theme and command layout; File ▸ Open Document VBA Project opens a separate project editor with module and class source, reference inspection, compilation, explicit execution and multi-module debugging. The native project editor and VBA7 virtual Win32 runtime are partial implementations. Remove Module supports source-only standard and regular class modules; imported binary and document modules cannot be removed. Reference management and general Office document lifecycle events remain partial. Native form and document-control events are supported. Native UserForms support modal and modeless execution and a Control Editor for supported flat and nested designs. The toolbox includes Label, TextBox, CommandButton, CheckBox, OptionButton, ToggleButton, ComboBox, ListBox, Image, TabStrip, SpinButton and ScrollBar. New and imported UserForms can contain Frame and MultiPage controls with nested controls and editable pages. Full property and control coverage and Office acceptance are pending. Saved native VMs are isolated per open owner, and native runs cannot invoke external host capabilities. See the M4–M6 stabilization record for remaining execution and preservation gaps. See [Native VBA Support](native_vba_support_spec.md) for implementation scope and pending Office acceptance. All templates and documents remains a separate browser list, not Normal.dotm. Export to non-Office formats cannot store macros; PDF export does not change the document. The updated Word sample contains NewMacros.Hello; carry, edit, add and from-scratch generation are exercised by the Node app harness, with Word acceptance pending.

On the Paper 2016 Developer tab, Controls inserts plain text, check box, date, combo box and drop-down content controls, as well as supported inline Forms ActiveX controls. Design Mode selects controls without activating them. Control Properties edits the supported native name, caption, text, value, font and size. Content Control Events creates document-level enter and cancellable exit procedures for native content controls. Control Events assigns a public macro or opens a private control event procedure in ThisDocument. Supported copies receive independent native persistence parts and control names. Save a document that has event code as DOCM or DOTM. Control clicks ask for VBA authorization.

Explicit native macro runs can remember consent for the current open project until its code or document bindings change; draft runs and document actions still ask. View ▸ Run Form uses the shared VB6 importer, portable browser controls and designer workspace. The form designer edits collection values, supports control renaming with event source and undo/redo, supports event selection and code navigation, and can export a native VB6 source ZIP or a `.vb6web` browser project containing the full portable design, source and resources. In Document VBA Project, Add UserForm and Import Form Project… create supported native form drafts; select a UserForm to enable Control Editor… for design and event source. Control Editor can insert, delete and reorder supported controls and edit their stored bounds, captions, supported fonts and tab order in flat and nested forms. Imported Frame and MultiPage controls support editing and renaming nested controls, including scoped event source, and adding, deleting or reordering pages with native substorage and ID allocation. At runtime supported MSForms ProgIDs can be added to UserForms, Frames and MultiPage pages using Controls.Add. TabStrip supports editing its stored tabs, including names, tips and flags. The UserForm event selector opens native event source and inserts the corresponding VBA signature. Preview Form displays the design without running VBA, including supported Frame and MultiPage children. The document VBA editor groups icon commands in Project, Forms and Run & Debug ribbon tabs, with a separate macro-name row. Its caption shows the document name, VBA project and code page; in the Aero looks the title and ribbon tabs share the window glass. The form designer, preview and running windows follow the current look for system colours and standard controls while retaining authored colours and dimensions. Oversized previews and running forms fit the available width without a window-level horizontal scrollbar. The Shapes ▸ Controls submenu inserts native Word Text Form Field, Check Box Form Field and Drop-Down Form Field records, opens their Control Editor, and offers New UserForm…, Import Form Project… and UserForm Project…. The latter three edit the VBA project, not the inline fields. See [M7 implementation progress](native_vba_support_spec.md#m7-implementation-progress) for the incomplete coverage and tests. Shapes ▸ Controls and the Developer ribbon also insert ActiveX and typed content controls. Content Control Properties edits title, tag, locks and list entries. Content control events include AfterAdd, explicit BeforeDelete and the scalar XML binding update events. Controls sharing a scalar binding update together. Click suitable date, list, combo box and check box content controls to change their values, including under Filling in forms protection. Values retain the native types and any writable XML bindings. Locked content and controls with unsupported bindings keep their existing values.

In Paper 2016, Developer ▸ Controls ▸ Legacy Tools inserts the same Word form fields. Double-click a field in an editable document to open its properties. Click a check box to toggle it, or use the arrow to pick a drop-down entry. Under Filling in forms protection, double-click a regular text field to enter its value. Enabled check boxes and drop-down lists work under that protection, and the surrounding document text stays locked. Field values save in ordinary Word documents and support Undo and Redo. The legacy Control Editor can assign native entry and exit macros, executed after explicit project consent. Reading Layout and Print Preview show the document contents without the editing buttons.

JavaScript is the other language. Enter runs a finished line. Shift+Enter, or a line that still has an open bracket or string, keeps the line open. A function written at the top level stays, so the next line can call it. The welcome says that if the right-click menu cannot paste, use the Paste button; that at the top level you write `x = 1` rather than `let`, `var` or `const`, which do not carry to the next line; and that JavaScript runs here as well, but the F12 console is the better place to run a JavaScript script.

The Shapes menu and Drawing toolbar open a scrollable, categorized gallery of preset geometry, with direct outline previews, recently used shapes, text boxes, lines, and arrow-ended elbow and curved connectors. Controls and More AutoShapes remain available below the gallery.

Pasting a range copied in Excel, or a table copied in PowerPoint, inserts a table: the cells, their text and the formatting in the clipboard HTML (bold, colour, fill, alignment, borders, merged cells). Shapes copied in PowerPoint come in as shapes when that HTML describes them. Both programs also put a picture of the selection on the clipboard; that picture is used only when the clipboard has no table and no shapes.

The Home ribbon's Paste menu and the right-click Paste Special submenu show Paste Options: Keep Source Formatting, Match Formatting, Keep Text Only, and Paste Special. Match Formatting keeps the destination paragraph style and drops source run formatting; Keep Text Only inserts the clipboard text as plain text.

A hyperlink is never opened from the document: Ctrl+click and Open Hyperlink show its address to copy
(docs/suite.md, Hyperlinks); `#bookmark` links go to the bookmark.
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
and it is saved as a shape with text (`wps:cNvSpPr` without `txBox`, which marks text boxes only; Ecrivaine
used to write every shape it had edited as a text box). A click in the empty part of a shape's or text
box's text area puts the caret in its nearest line. The right-click menu of a selected object is Word's:
Add Text, Grouping (Regroup puts back the shapes ungrouped last; Group needs several objects selected,
which Ecrivaine doesn't do), Order, Text Wrapping, Set AutoShape Defaults, Caption, Size and Position, Format Shape / Picture, Hyperlink; it opens on the object's handles too. On text it adds Synonyms (the thesaurus' words
for the one at the caret) and New Comment; in a table, Text Direction, AutoFit and Caption. Word's Select
Text with Similar Formatting needs a selection of several separate pieces, which Ecrivaine doesn't have.

**Format Shape / Format Picture.** Right-click a selected drawing object or use the contextual ribbon to open the modeless task pane. It follows the selected object and applies changes immediately with undo. Shape Options exposes fill (solid, gradient, picture and pattern via Fill Effects), line, supported shadow properties, size, rotation and aspect lock; Text Options exposes supported text color, outline/shadow and text-box alignment, direction, insets, wrapping and autofit. Normal Word text uses its existing character properties (not the full set of DrawingML text fills or advanced effects). Pictures also expose brightness, contrast, color mode and alternative text. The older Format Object dialog remains available from the classic Format menu. Unsupported effect types are not offered for editing in the new pane.

**Size and Position** opens a Layout dialog with Position, Text Wrapping and Size tabs. Inline objects open on Size and cannot edit anchor coordinates until a floating wrapping style is selected. Floating positions are absolute or aligned relative to the document's page, margins, column, paragraph, character or line; wrapping and distance from text, overlap, lock anchor and layout in cell use the existing drawing anchor model. Existing percentage positions are displayed but not editable in this dialog. Size scales relative to original picture dimensions when known, otherwise the dimensions at the first pane visit or dialog opening. Cancel leaves the object unchanged; OK applies just the changed layout/size properties. Aspect locks are stored in OOXML and honored during corner resizing.

## Citations and bibliographies

The **References** tab has **Insert Citation**, the **Citations** task pane, a citation-style
picker, and the **Bibliography** gallery. Create Source offers 17 source types. The selected
style determines the suggested fields, and **Show all bibliography fields** reveals the rest.
Edit Names stores individual contributors in order, and sources can have corporate authors.
In the pane, double-click a source to insert it at the caret. Its Options menu can edit a
source, insert a placeholder to complete later, or open Citation Source Manager. The manager
can copy records between the current document and a master list stored in the browser.

The style picker offers APA 6, Chicago 16, GB7714 (2005), GOST Name Sort and Title Sort
(2003), Harvard – Anglia (2008), IEEE (2006), ISO 690 author–date and numerical (1987),
MLA 7, SIST02 (2003), and Turabian 6. Changing styles updates the document's citations and
bibliographies. Right-click a citation to edit its page locator, suppress the author, title
or year, or convert the citation to static text. Use F9 or **Update Citations and Bibliography**
to refresh fields. The gallery inserts a Bibliography or a Works Cited list with a heading.
Works Cited restricts the entries to sources cited in the document.

Word files keep their sources and style in a bibliography custom XML part. Citations and
bibliographies use native `CITATION` and `BIBLIOGRAPHY` fields with formatted results.
Imported custom styles keep their saved results until a supported style is selected.
Cross-document paste copies the source records used by the copied fields and resolves tag
collisions in the destination. RTF, HTML, plain text, and Markdown retain the displayed
text, with a notice before saving a file that loses the editable citations or source list.
Ecrivaine also offers **GB/T 7714—2025** in **Numeric** and **Author–Date** variants.
Numeric references follow the first citation of each source. Author–date groups entries
by language, then sorts by author and year. The source form supports theses, standards,
archives, maps, datasets, preprints, proceedings volumes and serials, with fields for
access dates, DOI, CSTR, and other persistent identifiers. The standard's inline bracketed
numbering is available in both text and notes. The footnote-specific circled numbering
scheme uses separate rules and is not implemented.
[GB/T 7714-2025, national standard record](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=C6CE52E55AC09B9C79A20AEA77CEDD14).

The two 2025 variants are Ecrivaine styles. DOCX stores the formatted results, sources and
style selection for reopening in Ecrivaine. Word needs a compatible stylesheet installed
to regenerate the 2025 formatting. GB7714 (2005) continues to use the Office stylesheet
identifier.

Node tests exercise 204 built-in source-type/style combinations and
a DOCX save, open, edit and save again. Exact formatting parity with Word 365 across the
12 styles still needs comparison against Word-generated documents.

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

- A picture in a line that is wider than its column is clipped at the middle of the gap before the next column, after vertical alignment and the page's white space have been measured. Floating pictures and pictures inside shapes are left alone, and the document model is not changed.
- A file with no default run properties is shown and saved as Calibri 11 pt, which is what Word uses; with no default paragraph properties, 8 pt after and 1.08 line spacing. A default that is present but omits one of those still uses the format's own Times New Roman 10 pt and single spacing. A new document's 等线 face lives in the template's own defaults and is not replaced by this rule.
- Layout follows Word's own rules where they differ from CSS: space before/after collapses to the
  larger of the two (unless the document asks for HTML-style spacing), space before is dropped at the
  top of a page reached by overflow, by "page break before" or (Word 2013+ documents) by a section
  break, a line with "multiple" line spacing only needs its single-spaced height to fit at the bottom
  of a page, and Word 2013+ justified text may squeeze spaces by up to 20% to fit a word on a line.
  Adjacent paragraphs with the same borders and the same left and right indents share one box: the
  rule is drawn only under the last of them, so the blank lines in front of a horizontal line stay
  blank lines. A border button uses one choice for the whole selection. The Borders menu is a grouped
  list; an item whose edges are already on the selection is shown in the look's selected colour. In a
  table, the line between two cells is one edge, written on both cells, and the heavier line is the one drawn.
- Measured in Word 2016's prints of test documents (2026-11-06): an empty paragraph that only holds a section break,
  the next section going on continuously on the same paper, takes no room at all, neither its line (however large its
  mark) nor its spacing, in every compatibility mode; spacing collapses across a continuous section break as between
  any two paragraphs, and the next section starts right below the text (Ecrivaine left a pixel). Auto spacing (HTML's)
  stays out from between two paragraphs whose numbering goes on from one to the next, at any level and through
  another numbering of the same list, but not between two lists or where the numbering restarts. Paragraphs with the
  same borders share one box when neither has an indent (they were drawn as separate boxes), and Liberation Sans,
  Serif and Mono, Arimo, Tinos, Cousine, Carlito and Caladea are as tall as the fonts they stand in for. Of the
  2,290 Word-saved corpus files, 2,147 now show Word's stored page count (2,140 before); 9 moved toward it, and one
  with overlapping floating tables, wrong before as well, moved away. A section break's mark (with formatting marks
  shown) is named by how the next section starts, as in Word (it named the section it ends).
- Paragraphs kept with the next one go to the next page together, and a table stays in such a chain when its last
  row keeps with the next paragraph (its first cell's first paragraph does, whatever the other cells say, as Word 2016
  prints it); a chain that starts at the top of a page is laid out from there. Ecrivaine ended every chain at a table, so a
  contract whose paragraphs all keep with the next took 181 pages to Word's 177 (180 now).
- A footnote that doesn't fit below its reference goes on to the next page, as Word 2016 prints it: the reference's line
  stays, the note fills the rest of the page (between its paragraphs or inside one) and goes on at the top of the next
  page's notes under a full-width line, and the text after the reference waits for that page; a note whose first
  paragraph keeps its lines together, or with no room for a line, takes its reference's line along. Ecrivaine moved the
  reference to the next page whenever its note didn't fit whole, and let a note longer than a page run off it. The line
  above the notes is the file's own separator paragraph, so it takes Word's room (Ecrivaine's was 7 pt shorter); two
  corpus files now show Word 2016's page count (stress008, stress018). A note referenced in a table cell goes to the
  page's notes as well, and on to the next page from its row as from a paragraph (Ecrivaine left such notes out, and let a
  table run into the notes above it: POI's form_footnotes.docx now has Word's 3 pages).
- A gutter at the top of the page (Page Setup's Gutter position: Top, `w:gutterAtTop`) adds to the top margin, as in
  Word (Ecrivaine added it on the left and Page Setup showed Left), and Strict files' "auto" line spacing given as a
  measure (`w:line="12.95pt"`, 259 twips) is read as lines (Ecrivaine read 12.95 twips, so the SDK's Strict01.docx had its
  lines on top of each other: 8 pages to Word 2016's 13; Ecrivaine 13 now).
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
  colour set here replaces the fill, as in Word. Ecrivaine drew such text in its plain colour (a library calendar's cover
  title, orange with a shadow in Word, was black). A reflection and 3-D effects are not drawn.
- Charts are read and drawn as Oratrice and Matheuse draw them (`common/chart-read.js`, `chart-draw.js`): their own colours
  and markers, secondary axes (a deleted one leaves its series on the primary scale, as Word plots them), fixed axis
  bounds, blanks as gaps, data labels in their number formats (11%, not 0.112676), 3-D, exploded pies, radar and
  bubble charts, a chart area without formatting white with a grey border as in Word, and the categories of the axis
  the series stand on. All 127 charts of the 74 corpus documents that have them are read so; three documents printed
  by Word 2016 agree in their scales, series, markers, labels and borders.
- Drawings take the room Word gives them, measured in Word 2016's prints of documents made for the purpose
  (2026-11-07; `tests/ecrivaine/drawn-as-word.test.mjs`): the room an object keeps for its effects (`wp:effectExtent`: a
  shadow, a glow, a turned picture's corners) is a margin around it in its line and adds to a floating object's
  distance from the text; a picture in line with text wider than its line sticks out past the right edge on its one
  line (Ecrivaine gave it a second, empty line); a text box that fits its text is fitted again on opening, shrunk as well
  as grown (a box saved 200 pt tall around two lines is 34.5 pt); a line with nothing on it but anchors goes below an
  object text can't go beside, as any line; floating objects stack by every step of their z-order (Word's VML
  z-index counts by one); a float placed from its paragraph stands by the paragraph where it ends up, in a cell
  centred vertically while its content was still short as on a page aligned to the middle (Ecrivaine left it where the
  paragraph first stood, and a cell laid out twice drew its floats twice: fdo77887.docx's logo). VML freeforms and polylines are drawn from their paths and points (they were rectangles),
  each SmartArt diagram from its own drawing part (a document with several drew the first each time) with its
  text's bullets, a WMF whose header has empty bounds to its window, and percentage shading as that share of the
  pattern colour over the fill (pct25 auto on auto is light grey; Ecrivaine drew it dark grey with white text). STYLEREF
  finds a style by the name Word shows with its aliases ("Product Head,ph") or by one alias, and the first paragraph
  in that style on the page gives its text even when it is empty, as Word prints it. A `v:rect` with a textpath is
  the text box it holds (Word draws no WordArt for it), and "Don't use HTML paragraph auto spacing" adds space after
  and space before together only up to compatibility mode 14: in mode 15 Word 2016 takes the larger even so (Ecrivaine
  added them, and LibreOffice's tdf145716_nonHTMLspacing.docx ran to a second page). Measured with
  `tools/ecrivaine-pictures.mjs` against Word 2016's PDFs of 320 Word-made corpus documents (374 pages): the summed
  difference of the pages went from 1011 to 888; the SmartArt document from 27.7 to 1.9, a table shaded pct25 from
  40.4 to 4.5, the VML stars from 43.8 to 5.3; three pages moved away from Word's by more than 1 (a picture whose
  line was already lower than Word's moved 1.5 pt further, by its effects' room).
- A table style comes between the document defaults and the paragraph style, the Normal style included: what Normal
  sets itself (size, colour, spacing, line spacing, shading) wins over the table style in Word 2016's prints in every
  compatibility mode, with overrideTableStyleFontSizeAndJustification on or off, and a toggle Normal turns off (b=0)
  leaves the table style's bold on (`tests/ecrivaine/table-style-precedence.test.mjs`). Below mode 15, unless that setting
  is on, Normal's own "left" gives way to the table style's justification ([MS-DOCX]); its rule for 11 and 12 pt
  sizes Word 2016 follows only in part (Normal's 12 pt gave way over 8 pt defaults and held over 11 pt ones), so
  Normal's size is kept. Ecrivaine let the table style override all of Normal's own settings (LibreOffice's
  tdf90906_colAutoB.docx lost its 12 pt text and red shading in the cells). Of the 2,289 Word-saved corpus files,
  2,146 show Word's stored page count (2,145 before); one moved away (tdf81100.docx: its rows now as tall as Word's,
  a tall row Word splits across the page goes whole to the next).
- More of Word's own habits: a right or centred tab stop placed beyond the right indent lets the page
  number of a table of contents run out to it; superscripts and footnote references do not push their
  line down; table rows are as tall as Word makes them even though the browser draws hairline borders a
  whole pixel wide; East Asian documents with a line grid snap their lines to it (below); a "next column"
  section break in a one-column layout starts a new page; "page break before" on the first paragraph
  of a table breaks before the table; Word 2013+ documents drop space before after a manual page break;
  Word 2010+ documents keep the paragraph mark of a page break that ends a section's last paragraph on
  the page of the break (older ones carry it over to a page of its own); an empty paragraph holding only
  a section break makes no page of its own when the next section starts on a new page anyway: pushed off
  a full page, or past a page break unless it has "page break before" of its own, it stays at the foot
  of that page. Of 153 Word-saved corpus files with such a paragraph, 3 more now show Word's stored page
  count (113), and none moves away from it; for issue 20, of the 57 Word 2007/2010 files with a page
  break and a section break or a break at their end, 4 more show it (42 in all), one more comes closer,
  and none moves away. A centred table wider than its column overhangs both margins evenly, a
  right-aligned one the left margin. A top-and-bottom wrapped object clears its vertical span in every
  column it crosses, the way LibreOffice widens that obstacle to the column's print area; an object that
  stays inside one column leaves the others where they are.
- Floating tables (`w:tblpPr`, Table Properties ▸ Text wrapping ▸ Around) stand where their anchors put
  them, with the text wrapping beside them: horizontally from the column, the margin or the page, by an
  offset or an alignment; vertically from their paragraph (`vertAnchor="text"`), the margin (the default
  Word leaves out) or the page. One longer than the page goes on at the top of the next page's body, the
  text after it beside its last part, as in Word. In files of Word 2010 and before, the cells' text, not
  the border, stands at the offset, as for tables in the text. Limits: text goes on the wider side only
  (Word fills both sides of a narrow table where there is room; Ecrivaine's pictures also take one side), and
  Word sometimes starts a table on the next page where Ecrivaine still fits a row. Measured on the 170
  Word-saved corpus files with floating tables (all LibreOffice test files): 136 show Word's stored page
  count, as before, 9 come closer to it and 8 move away (`tools/ecrivaine-pages.mjs`); Word 2016 PDFs of five
  of them and three of our own (2026-11-05) agree on the tables' positions. Of the 74 files with frames,
  only one, which also has a floating table, changes page count (`tests/ecrivaine/float-tables.test.mjs`).
  Tables moved by the handle (an inline one, a floating one, a Word 2016 file's) and one floated by
  Table Properties open in Word 2016 without repair, each saved with only `w:tblpPr` added or changed
  against its unedited save, and Word draws them where Ecrivaine does (2026-11-05, 7 files); two tables
  resized by the square open without repair and as large as in Ecrivaine (4 files with their unedited saves).
- Inline pictures wider than a column are clipped halfway across the gap to the next column,
  preserving their size and crop in the document. The outside page margins stay available to
  negative indents; floating pictures and inline AutoShapes can cross columns. Checked against
  Word 2016 PDFs of six controls (equal/unequal columns, single column, floats, rotation/flips,
  AutoShapes) and issue #5's three-page document (`tests/from-issues/5/`). Both its original and
  Ecrivaine's save open without repair prompts; this display fix changes no saved DOCX part.
- East Asian text is drawn with the run's East Asian font (`w:eastAsia`, or the theme's for the
  document's East Asian language) and marked with its East Asian language, and takes that font's line
  height where it is the taller ([i18n.md](i18n.md), Fonts). Format ▸ Font sets the two separately:
  Asian text font is `w:eastAsia`, Font is `w:ascii` and `w:hAnsi`. "(Use Asian text font)" writes the
  Asian family into the Latin slot as well. The formatting toolbar's Font box writes by family: an East
  Asian family goes to both slots (it draws Latin as well as Chinese), a Latin family goes to the Latin
  font only and leaves the East Asian face in place. Typing in a Font box, on the toolbar or in Format ▸ Font,
  completes to a listed family, a recently used one before the others. When the two
  names differ, East Asian characters are drawn with the East Asian font and the other characters with
  the Latin font. In a Chinese document every symbol of East Asian Width Ambiguous (the ellipsis,
  the middle dot, the multiplication sign, the degree sign, the dashes, the quotation marks, the
  roman numerals and the rest) is drawn with the East Asian font, including beside digits. Accented
  Latin, Greek and Cyrillic keep their own font. Other general punctuation is drawn with the font of
  the characters beside it, and a run of only that punctuation uses the East Asian font. Where East Asian text (ideographs, kana or bopomofo) touches a Latin letter or a digit, Ecrivaine leaves a quarter of that East Asian character's size between them, as Word does (`w:autoSpaceDE` for letters, `w:autoSpaceDN` for digits; both on unless the paragraph turns one off). The quarter is the East Asian size, including when the two characters are in different runs. Nothing is added beside punctuation, Hangul or a space that is already there, and a paragraph snapped to a character grid does not add it. Distributed alignment spreads the spare space between fullwidth characters. A
  justified or distributed line that is only a little wider than the measure narrows fullwidth
  punctuation (down to half an em, and only by as much as it overflows) so the line stays one line;
  left alignment does not, and wraps. With "balance single-byte and double-byte characters",
  an ASCII space becomes half a fullwidth em when it touches another space or sits at the end of its
  run: the two spaces between a heading number and its title, and an underlined blank on an East Asian
  cover. A single space between Latin words keeps the font's own width. When a stand-in draws MS Gothic
  or MS Mincho, spaces keep the original fonts' half-width and full-width advances, even with Balance
  off. A new document's Latin and East Asian fonts are both 等线, on Normal and on every other built-in style (headings, Title, Hyperlink, Plain Text and the rest); a Simplified Chinese
  document keeps that face at 10.5pt. Japanese, Korean and Traditional Chinese styles use their own face. The page follows the UI's language: A4, Office's margins, and
  Japanese or Chinese line grids (i18n.md, Defaults). A new document is laid out as if created in
  Microsoft Word 2013 and later (Tools ▸ Options ▸ Compatibility). An opened file keeps the compatibility
  it was saved with.
- Tools ▸ Options ▸ Layout changes the selected open document's layout. The options cover East Asian
  underline clearance, table line grids, half- and full-width space adjustment, yen glyphs, exact
  line height, justification before a manual line break, automatic paragraph spacing, underlining
  at line ends, first/last line spacing on a page, Ethiopic line breaks and automatic hyphenation
  at page and column boundaries. When hyphenation across a boundary is disallowed, the Word 2013
  option moves the line instead of just the word. These options are undoable and saved in the
  document's compatibility settings. Automatic hyphenation uses the browser's language dictionaries.
- Each line is as tall as what it holds, as Word sizes lines (`js/portions.js`, after Apache OpenOffice
  Writer's line portions): a line with text by its text, a picture alone in its line exactly the
  picture's height (Ecrivaine added the text's descent below it, 3 to 7pt), a large first word no longer
  makes every line of its paragraph that tall, and blanks and tabs don't raise a line. A line holding
  nothing that counts takes the paragraph mark's font, or that of the line break that ends it; with
  exact spacing every line is the value, whatever sizes its text has; a Symbol or Wingdings bullet's
  line is as tall as that font makes it, though it is drawn in Arial. A Word-saved 19-page walkthrough
  that made 20 pages (two pictures pushed a page break onto a page of its own) now breaks where Word's
  PDF does on every page, and two lines that follow each other there are as far apart as in Word
  within 0.51pt (`tests/ecrivaine/lines.test.mjs`); 15 synthetic cases match LibreOffice within 0.2pt. Of
  2,289 Word-saved corpus files, 2,136 show Word's stored page count (2,127 before); the 10 whose count
  changed all moved toward Word's, none away (`tools/ecrivaine-pages.mjs`).
  Not covered yet: a picture in a line with exact spacing (Word clips it to the line), a picture alone
  with multiple spacing or on a grid, a line of only a small picture (Ecrivaine follows LibreOffice: the
  mark's line, the picture at its foot), and a large paragraph mark after small text (matched to
  LibreOffice only).
- On a document line grid (East Asian documents) a line is the grid pitch times its "multiple"
  spacing, and at least the whole pitches its text needs: 1.5 lines on the usual 15.6pt grid are
  23.4pt, and 14pt text at 1.7 lines takes two pitches, 31.2pt (issue #11). Word centres the text in
  its line, and at the foot of a page only the space below the text may run into the margin. Against
  Word's PDF of 90 cases (`tools/linegrid.py`: 10.5 to 28pt text, 0.8 to 3 lines, 15.6pt and 18pt
  grids, English and Chinese), all 90 line heights match, and pages 1 to 5 and the 18pt grid's pages
  break where Word's do. Of the 135 Word-saved corpus files with a grid, 126 show Word's stored page
  count, as before. A table cell does not take that grid unless the document sets
  `adjustLineHeightInTable`: the cell keeps the paragraph's own line spacing, so a font taller than
  one pitch does not gain a whole extra pitch of empty space above and below the text (LibreOffice
  `CalcRealHeight`, the same default as a DOCX that omits the flag). Body text still snaps.
- Page and section totals are filled in once pagination is complete, and tabbed text around them
  is measured again. Pages are laid out again only from the first page where a new total changes a
  paragraph's height (a line wraps, a footer grows), so a long document with "Page X of Y" opens in
  one layout pass (181 pages: 330 ms, was 600 ms with a second full pass). This handles changes such
  as 9 to 10 or 99 to 100 pages, including when deleting pages reduces the count again.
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
  n-ary operators, accents, matrices and equation arrays. An equation that is not edited is saved
  unchanged. An equation is one character: a click selects the whole of it, and the caret moves to the
  character before it or the character after it. Double-click, or Edit Equation on its menu,
  opens a LaTeX editor with a live preview. The field is filled from the equation (linear LaTeX as
  stored, otherwise LaTeX derived from the OMML). Update writes that LaTeX back as OMML and stays
  disabled while the LaTeX has a syntax error. The same menu has Change to Inline on a display
  equation and Change to Display on an inline one: the OMML is wrapped or unwrapped, and what was
  not edited is kept. A text box offers the same Change to Display and Change to Inline.
  Justification (Left, Right, Centered, Centered as Group) is on that menu for a
  display equation whose paragraph is justified, in the body and in a text box, and is grey otherwise.
  The choice is saved as `m:jc`
  on the math paragraph; when it is omitted, Word's Centered as Group is used. Left, Right and Centered
  place the equation that way. Centered as Group centers one equation, centers a group of equations
  that stay aligned with each other, and puts an equation number on the right margin. A display
  equation that shares the paragraph with other text breaks to the next line: under Justify the text
  stays at the left and the equation is centered (Centered as Group) or placed by the justification
  that was chosen, at the size of an inline equation. Insert ▸ Equation (and Insert ▸ Object ▸ Equation,
  and Equation in the ribbon's Symbols group) opens the same editor; Insert adds the equation at the
  caret, as a display equation when the paragraph is empty and as an inline equation when it already
  has text. Insert ▸ Object ▸ Equation (Legacy) still inserts Cambria Math italics.
  An equation sits in the line, as Word does, so a table cell does not gain a blank line above
  and below it. An inline
  equation that is the only thing in its paragraph is saved with a space after it, so Word keeps it
  inline. An equation wider than its column or table cell
  breaks before a binary operator (+, =, and the like), as Word does. A line break beside an
  equation is saved as its own paragraph: Word would otherwise join the equations into one and drop the break.
- Text in the Symbol font shows its Greek letters and signs (`q` is θ), typed or in Word's private-use
  form, with or without the font on your computer; so do Symbol bullets and the Symbol text in old
  Equation Editor pictures. The file keeps the characters as they were.
- A picture's brightness and contrast are drawn as Word draws them: measured in Word 2016 on a grey ramp
  under 13 settings (VML and DrawingML, Washout among them), Ecrivaine's greys agree within 1 of 255. The
  same holds for Oratrice against PowerPoint 2016 (7 settings). A picture's borders set per side (Word
  97-2003) are drawn, and a frame with no vertical position stands beside its own paragraph, as in Word.
- Content controls bound to custom XML or to the document properties show the bound values, as Word
  does when it opens a file. Linked text boxes continue their story from one box to the next.
- SmartArt is drawn from the picture Word stores with it; files saved without that picture (Word 2007
  and some generators) get a simple diagram built from the SmartArt data.
- Fonts are drawn with the fonts installed on your computer. When a document uses a font you don't
  have, Ecrivaine substitutes a metric-compatible one where one exists (Carlito for Calibri, Caladea for
  Cambria and Gelasio for Georgia, served with the site; Liberation or Tinos/Arimo/Cousine for Times New
  Roman/Arial/Courier New where installed; TeX Gyre
  fonts for Palatino, Bookman, Century Schoolbook and Century Gothic), so line breaks and page counts
  stay close to Word's.
- Choose **Computer Modern** in the Font box for the bundled TeX-style serif font, available
  offline in regular, bold, italic and bold italic without a system installation.

## File formats

| Format | Open | Save |
| --- | --- | --- |
| Word Document `.docx` / `.docm` | yes | yes |
| Strict Open XML `.docx` | yes | standard Transitional OOXML (recorded, not shown) |
| Word Template `.dotx` / `.dotm` | yes | yes |
| Web Page `.htm` / `.html` | yes | yes (single file, images inlined) |
| Rich Text Format `.rtf` | yes | yes |
| Plain Text `.txt` | yes | yes |
| Markdown `.md` / `.markdown` (GitHub flavour) | yes | yes |
| Markdown with pictures `.zip` (a `.md` and its picture files) | yes | yes |
| PDF | — | yes: page pictures with text you can find, select and copy, clickable links and heading bookmarks (File ▸ Print, or Save As ▸ PDF) |
| Word 97-2003 Document `.doc`, Template `.dot` | yes: converted on opening to the `.docx` Word would write (text, styles, lists, sections, headers and footers, notes, tables, fields and form fields, bookmarks, comments and tracked changes, pictures, drawings and text boxes; embedded objects as their pictures); a message names what wasn't converted, and Save asks for a `.docx` name (`.docm`, or `.dotm` for a template, when it has macros: its VBA project is kept byte for byte with its commands and document events; no automatic execution; all 8 in the corpus). A document with a password to open asks for it (XOR obfuscation, RC4 and RC4 CryptoAPI encryption, as Word 97-2003 wrote them) and is saved encrypted with it, as Word keeps it on Save As | no |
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

Ecrivaine reads and writes the Markdown GitHub uses: CommonMark plus tables, task lists, strikethrough,
extended autolinks, footnotes and alerts (`> [!NOTE]`).

| In the file | In Ecrivaine | Written back as |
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

Ecrivaine keeps package dependencies, control boundaries, text/section properties and opaque object XML beside
its editable model. Save and drafts retain DOCX/DOCM/DOTX/DOTM and encryption. The Compatibility
Checker shows, before a user download, only the losses that cost the user content or a working
feature (see docs/suite.md, What the user is told). Drafts retain notices silently, and cancelling a conversion does not leave its notice on a later preserving save.

An unedited save writes back the paragraph, run and row revision ids and paragraph ids it read, and writes `xml:space="preserve"` only on text that needs it. Runs that share formatting but not those ids stay separate. When the body has several final section properties, the last one is the document's, as in Word and LibreOffice. A field instruction that was not edited is written as the runs it was read in. A comment with no date is not stamped with the time of the save. Tracked moves stay moves. A styles part is not rebuilt from the model: built-in styles are added only when something uses them, a style id from another language of Word is reused rather than duplicated under our name, and a save stops at 4,092 styles (Word refuses more) and records the ones left out. A run that was read without a complex-script size is saved without one. Table rows and cells keep the properties this editor does not model, including `w:tblPrEx` and `w:tblGridChange`, and a percentage or automatic cell width is not rewritten as twips.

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
Current full reports and exceptions: `~/corpora/results/ecrivaine-final-7c25bd7/`. Earlier focused
measurements and failed attempts remain in the report directories linked by its README. Section,
numbering and picture-bullet corrections are included in the full run. Missing table grids and
conflicting default styles have save notices; these recoveries can still change pagination.
Office batch 5 files 01–05 now cover picture bullets, custom formats, edited/copied style-linked
lists and section settings. All five add no package/SDK diagnostics and retain their LibreOffice
page counts; their previous-writer differences are reviewed. The user accepted all five in Word.
A fresh LibreOffice check of the exact accepted files also passes; hashes and results are in
`~/corpora/results/office-accepted-2026-10-09/`.
The pinned inventory finds numbering parts in 810 inputs. The writer keeps their source level counts,
including absent defaults, rather than serializing all nine levels used internally for layout.
Independent list copies now also receive fresh eight-digit `nsid` identities. Two command fixtures
pass 44 assertions and 23 package/SDK comparisons, including repeated imports, undo/redo and drafts.
Multi-column index insertion keeps the original section start before the index and makes the index
and remainder continuous; two fixtures pass 18 assertions and 14 package/SDK comparisons through
undo/redo and draft recovery. All four selected saves open in LibreOffice with unchanged counts.
These corrections passed Word in Office batch 7 files 01–02 and are included in the full refresh. Focused evidence:
`~/corpora/results/lossless-evening-review-2026-10-09/`.
The render review also found seven misplaced breaks in `tdf108714`, which the reader previously
skipped. Recovering them in valid paragraphs/runs retains all four pages on save and text edit,
with a recorded notice. The pinned scan finds one affected readable input and
records 33 archive/XML read failures separately. Seven command states and seven corpus
save/edit/history/draft states add no package/SDK diagnostics; 25 browser assertions and all 27
Ecrivaine unit tests pass. All seven emitted corpus states retain four LibreOffice pages.
Reports: `~/corpora/results/ecrivaine-break-recovery-2026-10-09/`.
Office batch 6 file 05 checks that correction in Word; its package/SDK and four-page LibreOffice
comparisons pass, and the user accepted it in Word.

The full LibreOffice pass renders **2,869/2,880 unedited saves**. Every unsuccessful saved render
also fails or times out in its original. With the break correction included, **12** readable
unedited pairs change page count. Across all **19,028** states, the paired render/count results are
**18,000 OK, 429 failed and 599 excluded**. Missing outputs, unrenderable originals, saved conversion
failures and count differences remain separate in the reports; these are not lossless-save percentages.
The current run and explicit retry results are retained in `~/corpora/results/lossless-final-984eaf3/`.
The twelve remaining pairs are listed in its `consolidated/render-exceptions.json`; known source defects and
unresolved reflow are distinguished. Malformed extra-body/final-section notices cover two readable
corpus inputs: six save/edit/draft attempts and 14 package/SDK states pass, as do all 29 Ecrivaine unit
tests. All emitted package content matches the frozen saves except generated metadata timestamps,
so the existing layout evidence applies. The scope scan retains 35 failed archive/main-XML reads
separately. Evidence: `~/corpora/results/ecrivaine-structure-notices-2026-10-09/`.

The issue #1 regressions pass all **4 browser checks**, each of which fails on the previous
commit. The full save/reopen recheck completes **2,880/2,902 inputs**, with the same **22 failures**
reproduced on the previous commit. Nine independently authored page-field documents save with
byte-identical package contents under both writers and add no package/SDK diagnostics.
LibreOffice opens **8 original/saved pairs** with matching page counts; the remaining original
fails to load. The generated carriage-return fixtures also pass package/SDK checks and retain
their separate lines in LibreOffice. Reports: `~/corpora/results/issue-1-2026-10-11/`.

Review of that fix adds **5 edge-case regression groups**, all failing on the first fix and
passing after correction: protected fill destinations, split CRLF pairs through formatting and
save/reopen, forced-line pagination, mark placement in rotated, RTL and vertical text at
three zoom levels, and omission of all formatting symbols from print/PDF rendering.
The original four groups still pass, as do **79 Matheuse and 29 Ecrivaine unit
tests**. Three split-CRLF packages pass package/SDK validation without diagnostics and retain
their line count in LibreOffice. Reports: `~/corpora/results/issue-1-review-2026-10-11/`.

The convention scan has 193 signatures, unchanged from the preceding full writer. The earlier
scoped MC rules and Strict list-alignment entries retain their reviewed source properties.
No new package/SDK diagnostic accompanies them. Office batches 1–2, including the
comment repair and all namespace follow-ups, are accepted. Batch 5's section/numbering samples
are also accepted.
The Office checklist is `~/Downloads/lossless-check/office-batch-2/CHECKLIST.md`; file 12 records its
original repair and links the accepted corrected save. Both samples in
`~/Downloads/lossless-check/office-batch-2-comment-fix/` pass Word, package/SDK checks and LibreOffice,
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
| Copy a bookmark/permission range | Remap both endpoints; incomplete copies omit the markers |
| Delete one range endpoint | Omit the incomplete pair on save and report it |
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
`tools/corpora.sh`. Ecrivaine runs in Chromium through CDP; independent package checks, SDK diagnostics
and LibreOffice compare the saved file with its original. That Chromium is for the pages in a browser. A VS Code extension change does not start it; the user checks the extension in VS Code. On WSL2, do not look for Chromium on Windows or on the WSL2 host, and do not run commands outside the workspace (AGENTS.md). Page counts, Word's saved page-break markers
and reference PDFs help diagnose layout. Missing fonts, tight wrapping around irregular pictures,
vertical text and complex data bindings remain known differences.

**Word 97-2003 documents** (the converter's whole corpus, 2026-11-06, `tests/legacy/`): of 524 `.doc`/`.dot` files, 409
convert (one of them an Excel workbook named `.doc`, which Ecrivaine refuses and Matheuse opens) and 115 are refused with a
message saying why (Word 6.0/95 and older files, damaged files, unknown passwords); none fails otherwise. All 408
converted documents pass the Open XML SDK and the 39 tried in Word 2016 open without a repair prompt. Their text
agrees with the original's in 393 of 406 and with LibreOffice's conversion in 375 of 400; of the 266 with a page count
Word stored, 236 show that count in Ecrivaine, and all open.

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
| `../common/xml.js`, `../common/opc.js`, `../common/opc-order.js` | Shared OOXML package graph, identity reservations, AlternateContent capture and schema-order merges |
| `../common/sha.js`, `../common/crypto.js` | Password-protected documents: compound-file reader/writer, AES, ECMA-376 agile and standard encryption |
| `js/dmodel.js`, `js/ops.js` | Document model (paragraphs, runs, tables, sections, styles, numbering), undo history, editing operations |
| `js/dom.js` | Word object model on the open document ([ecrivaine_dom_api_specifications.md](ecrivaine_dom_api_specifications.md)) |
| `js/dom-ir.js` | Handle protocol over that object model ([ecrivaine_dom_ir_specifications.md](ecrivaine_dom_ir_specifications.md)) |
| `js/vb-host.js` | VB6 host. Document properties, `wd*` constants and the inventory's gap-only objects go through the IR. `evalVB6` is the Immediate page global on the shared session. `runVB6` compiles one standard module onto a second VM on that session. Document macros use a third VM that stays loaded. The Visual Basic IDE uses `debugBegin` / `debugEnd` for one more VM that stays paused until Stop ([ecrivaine_vbs_support_schedule.md](ecrivaine_vbs_support_schedule.md)). View ▸ Run Form runs a `.frm` on a Melina Office dialog ([ecrivaine_vbs_form.md](ecrivaine_vbs_form.md)). The engine script is gitignored; `make` writes `vendor/vb6/vb6-engine.js`, and the host loads it when a session starts |
| `../common/vb-ide.js`, `../common/vb-complete.js` | View ▸ Melina Office Visual Basic: the editor, conditional breakpoints, watches, Output, Expression, call stack and object values. An edit is checked after a short pause: a wavy underline, and an Errors tab after Output (line, column, number, source, message); a click on a Module1 row moves to that line. Start Debug and Start Run show that list and do not run when the compile fails. Completion lists the names the caret's procedure can see, and the procedures and modules this virtual machine actually runs. Every completion name opens the same box, with its own icon. The reference note is shown when there is one. A variable, constant or member shows Type when it has one. A procedure shows Signature only when it has arguments, and Returns only when it has a return type. A member that needs a host ability this session does not have is gray, and the box says why. Keywords are listed anywhere except after a dot. A string, a comment or a date literal does not |
| `js/macros.js`, `../common/macros.js` | Document macros and the All templates and documents list: the Tools ▸ Macros window, the native VBA adapter, legacy migration, and loading standard modules onto the macro VM |
| `js/dom-console.js`, `../common/vendor/xterm/`, `../common/vendor/codemirror/` | Help ▸ Ecrivaine DOM Console: a terminal for Visual Basic 6 (`evalVB6`) or JavaScript, and Run Script (`runVB6`). From Macros, the same window loads and saves one document macro. DOM API References opens the task pane |
| `../common/vb-dom-ref.js`, `js/vb-dom-ref.js` | Visual Basic DOM API Reference task pane. The member list follows [ecrivaine_dom_api_specifications.md](ecrivaine_dom_api_specifications.md); a change to a member updates both |
| `js/render.js`, `js/layout.js` | Paragraph/run rendering, pagination, headers/footers, footnotes, columns, floats |
| `js/portions.js` | How tall each line is, from what it holds (after Apache OpenOffice Writer's line portions) |
| `js/editor.js` | contentEditable bridge: selection mapping, typing, IME, clipboard, keyboard |
| `../common/officeclip.js` | Excel and PowerPoint clipboard: the HTML table or VML shapes, rather than the picture of the selection |
| `js/preserve.js` | Package ownership/merges; controls and XML bindings; property/range preservation; opaque frames, compatibility alternatives and clipboard dependencies |
| `js/preserve-drawing.js` | Property-level DrawingML/VML merges, including compatibility choices, picture effects and anchor edits |
| `js/bibliography.js`, `js/bibliography-data.js`, `js/bibliography-format.js`, `js/bibliography-gbt7714.js`, `js/bibliography-ui.js` | Document sources, form fields by style, formatting, OOXML bibliography storage, and the References controls |
| `js/docx-read.js`, `js/docx-write.js`, `../common/dml.js` | `.docx` import/export, DrawingML/VML shapes, charts, themes |
| `js/rtf.js`, `js/htmlio.js` | RTF and HTML import/export |
| `js/markdown.js`, `js/mdio.js` | Markdown reader (CommonMark + GitHub extensions, with source lines; also loads in Node) and Markdown/`.zip` import and export |
| `js/fields.js` | Field engine (PAGE, DATE, REF, SEQ, TOC, INDEX, IF, formulas, …), footnotes and endnotes |
| `js/review.js` | Track changes, comments, balloons, Reviewing pane, compare documents |
| `js/tables.js` | Tables and Borders toolbar, table styles, draw/erase, merge/split, sort, formulas |
| `js/drawing.js`, `js/drawtool.js`, `../common/geometry.js`, `../common/charts.js`, `../common/chart-read.js`, `../common/chart-draw.js`, `../common/numfmt.js`, `../common/metafile.js`, `../common/clipart.js` | Pictures, AutoShapes, LettersArt (WordArt) and text boxes bent by a warp (drawn from their laid-out lines as Oratrice bends text: docs/oratrice.md), diagrams, charts (read and drawn as Oratrice and Matheuse do), WMF/EMF, clip art |
| `js/autocorrect.js`, `../common/spell.js`, `js/spell.js` | AutoCorrect, AutoFormat as you type, AutoText; the shared spelling engine and Ecrivaine's Spelling and Grammar (offline) |
| `../common/omml.js`, `../common/latexprev.js` | Office Math (OMML) to MathML and to LaTeX, the equation editor's preview and the OMML it writes, and the shared placement of a justified equation (also used by Oratrice) |
| `../common/dict/` | Spelling word lists, thesaurus, licences (shared with Matheuse) |
| `js/format-pane.js`, `../common/format-pane.js` | Format Shape/Picture task pane and document-relative Size and Position dialog |
| `js/outline.js`, `js/rulers.js`, `js/panes.js` | Outline view, rulers, task panes (Research/Thesaurus, Clip Art, Styles…; Picture, Drawing or Table Tools for a selected object, Header & Footer Tools while one is edited, docs/suite.md), Document Map and search navigation shell, thumbnails, Print Preview, Reading Layout |
| `js/mailmerge.js`, `js/templates.js` | Mail Merge wizard and toolbar, document templates |
| `../common/ui.js`, `../common/search.js`, `../common/icons.js`, `../common/minibar.js`, `../common/looks.css`, `../common/ui.css` | Menus, toolbars, dialogs, colour pickers, Search commands, original 16×16 icon set, the formatting bar after a text selection, the looks (shared) |
| `js/commands.js`, `js/dialogs*.js`, `js/jpfind.js`, `js/find.js`, `js/app.js` | Command registry, all dialogs, Japanese Find equivalences, Find and Replace, application controller |
| `js/ribbon.js`, `../common/ribbon.js` | The Paper 2016 look's ribbon: Word's tabs and groups over Ecrivaine's commands ([suite.md](suite.md#the-ribbon)) |
| `../common/scout/` | Nikki, the assistant: Help ▸ Show the Assistant ([suite.md](suite.md#the-assistant-nikki)) |

Ecrivaine is an independent program. Microsoft, Word and Office are trademarks of Microsoft Corporation;
Ecrivaine is not affiliated with Microsoft. More in the README (Legal).
