<h1 align="center">Melina Office</h1>

<p align="center">
  <b>A word processor, a spreadsheet and a presentation editor that run in your browser.</b><br>
  They open and save real .docx, .xlsx and .pptx files, including macro-enabled Office formats with native VBA projects. Nothing to install, no account, and your files never leave your computer.
</p>

<p align="center">
  <a href="https://acane.net/melinaoffice"><b>▶&nbsp;&nbsp;Try it now!</b></a>
</p>

<p align="center">
  <img src="docs/images/StartupPage.png" width="720" alt="Startup Page">
</p>

## Components

<table>
  <tr>
    <td align="center" width="33%">
      <a href="https://acane.net/melinaoffice/ecrivaine/"><img src="docs/images/ecrivaine.png" alt="Ecrivaine, the word processor, editing an event flyer"></a><br>
      <b><a href="https://acane.net/melinaoffice/ecrivaine/">Ecrivaine</a></b><br>Word processor
    </td>
    <td align="center" width="33%">
      <a href="https://acane.net/melinaoffice/matheuse/"><img src="docs/images/matheuse.png" alt="Matheuse, the spreadsheet, with a loan amortization schedule"></a><br>
      <b><a href="https://acane.net/melinaoffice/matheuse/">Matheuse</a></b><br>Spreadsheet
    </td>
    <td align="center" width="33%">
      <a href="https://acane.net/melinaoffice/oratrice/"><img src="docs/images/oratrice.png" alt="Oratrice, the presentation editor, with the sample deck: a drawn title slide, then a chart, a table, a timeline and a funnel diagram"></a><br>
      <b><a href="https://acane.net/melinaoffice/oratrice/">Oratrice</a></b><br>Presentations
    </td>
  </tr>
</table>

<table>
  <tr>
    <td align="center" width="33%">
      <a href="https://github.com/acane77/MelinaOffice/releases"><img src="docs/images/vscode-plugin.png" alt="VS Code Plugin"></a><br>
      <b><a href="https://github.com/acane77/MelinaOffice/releases">VS Code Plugin</a></b><br>
    </td>
    <td align="center" width="33%">
      &nbsp;
    </td>
    <td align="center" width="33%">
      &nbsp;
    </td>
  </tr>
</table>

- **VS Code and code-server integration.** Open Office documents directly from the Explorer in an editor tab. The extension loads and saves documents through the host workspace.

## 'Vibe Editing' in VS Code

- **Agent friendly:** This plugin also provides an MCP server, so that AI agents can edit the documents with Visual Basic for you, just to tell the agent what you want to write to the documents. 

- **Visual Basic Sandbox:** AI agents can call tools to write Visual Basic code and execute commands to edit documents in a sandbox environment exposing only essential DOM APIs.

Writing a document with Copilot in VS Code using Melina Office:

<p align="center">
  <img src="docs/images/Code_MCP_Sample.png" width="720" alt="MCP Support in VS Code">
</p>

## Features

- **Familiar.** Golden Gate, a macOS ribbon (the default look).
- **Lossless editing.** Open what colleagues send you, and save files built to open in Microsoft Office and LibreOffice, without losing what you didn't touch (below).
- **Native VBA and forms.** Create, edit, debug and run supported document macros and UserForms in all three apps, and work with interactive controls saved in native Office formats.
- **Customize Command.** Add your own macro buttons to any main ribbon tab, with a custom group, display name and icon, and run a trusted document macro with one click.
- **Private.** Everything runs on your machine. There is no server behind it, no upload and no sign-in.
- **Installable.** In Chrome or Edge, install it with the browser's own install control. Open local documents with Open or drag and drop. The desktop app also supports system file associations. The same pages run inside VS Code and code-server: [docs/vscode.md](docs/vscode.md).

## Lossless editing

The goal: edit a Word, Excel or PowerPoint file here, save it in the same format, and send it to someone who uses Microsoft Office. It opens for them without an error or repair message, with your changes in place and everything else exactly as it was.

- **What Melina Office can't edit for now, it keeps.** Embedded objects, SmartArt in layouts it does not have, video and audio, ink, 3-D models, custom XML and Office's newer extensions are written back byte for byte. Native VBA projects are also preserved byte for byte when VBA is not edited; supported source and form edits retain unrelated records and resources. Content it does edit keeps its original names and IDs, so links, comments and animations still point where they did.
- **Edits change only what you changed.** Move or resize an object Melina Office can't edit, and only its position changes. Set a shape's shadow, and its unsupported attributes stay.
- **Each app's own features survive:**
  - **Word:** content controls and their data bindings, comments, watermarks, section and numbering properties.
  - **Excel:** pivot tables (refreshed by Excel when their source changed), slicers and timelines, threaded comments with @mentions, form controls, query tables.
  - **PowerPoint:** media, sections and custom shows, comments, unused slide layouts, tags, actions and effects.
- **Nothing lost silently.** If a save would drop something you would miss, the Compatibility Checker will show a warning.

4,697 real files from public test collections (LibreOffice, Apache POI, Open XML SDK) are opened, saved, edited, undone and recovered, and every save is compared with the original. Where the apps stand today, the known gaps and what comes next: [docs/LOSSLESS_SAVE.md](docs/LOSSLESS_SAVE.md).


## Create and Edit Equations in LaTeX

Edit equations directly in LaTeX.

<p align="center">
  <img src="docs/images/formula-editing.png" width="720" alt="Ecrivaine's Edit Equation dialog">
</p>

## Native VBA and Visual Basic

Ecrivaine, Matheuse and Oratrice now read and write native Office VBA projects (`vbaProject.bin`), in addition to running standalone Visual Basic scripts and forms. VBA source and UserForm designs are stored in the Office document itself, not in a Melina-specific macro format.

### Document VBA projects

- **Macro-enabled formats.** Create and edit projects in `.docm`, `.dotm`, `.xlsm`, `.xltm`, `.pptm`, `.ppsm` and `.potm`. Open existing projects, retain their module identities, references and code pages, and preserve the original binary when the project is not edited. Older Melina macros can be explicitly migrated to native VBA.
- **Project editor.** Add standard and class modules, remove supported source-only modules, import and export supported source modules, inspect references, edit document-module event handlers, compile the project and run or debug macros across modules. The editor provides syntax highlighting, breakpoints and stepping, with large-icon Project, Forms and Run & Debug ribbon tabs and a separate macro selector. Supported source changes can be applied to the document and saved with it.
- **Runtime.** Supported VBA6 and VBA7 code runs against the Word-, Excel- or PowerPoint-shaped object model of the open document, with project-local calls, persistent globals and isolated document sessions. Native control and form events are supported, including document-module event handlers.

Open **Developer ▸ UserForm Project** (in the ribbon look), or **Tools ▸ Macro** in the classic look, to access the document project. The standalone Visual Basic IDE also offers **File ▸ Open Document VBA Project**.

### UserForms and the form designer

- Create native UserForms or import supported VB6 form projects. Edit control positions, dimensions, captions, fonts, images and tab order; insert, delete, rename and reorder controls; and select control events to edit their VBA code.
- Supported controls include Label, TextBox, CommandButton, CheckBox, OptionButton, ToggleButton, ComboBox, ListBox, Image, TabStrip, SpinButton, ScrollBar, Frame and MultiPage, including nested controls and editable pages and tabs. Supported controls can also be created dynamically in VBA.
- Preview a design without running its VBA code, or execute the UserForm modally or modelessly. The designer, preview and running form use the selected Melina Office look for standard controls and system colours while retaining authored form properties.

### Customize Command: add your own macro buttons to the ribbon

In Ecrivaine, Matheuse and Oratrice, open **File ▸ Customize ▸ Ribbon**, or right-click the ribbon and choose **Customize**. Select a main ribbon tab and add macros from **Current Document** or **All templates and documents** (the browser-wide macro list). Each main tab can have one custom macro group. Rename the group and its buttons, choose button icons, reorder the commands or remove them.

Ribbon customizations are saved locally, separately for each app. A Current Document button runs the matching macro in the active document; it is unavailable if the macro is absent. The VBA project itself stays in the macro-enabled Office file, while browser-wide macros stay in the browser. Custom ribbon settings are not embedded in the Office file.

#### Example: turn a VB6 form project into a ribbon command

The [Leverage Loss Calculator](examples/vb/leverage_loss/) illustrates importing an existing form and its modules, saving them as a native document VBA project, and launching the form from a ribbon button.

1. Open [Ecrivaine](https://acane.net/melinaoffice/ecrivaine/), create a document, and use a ribbon look such as Golden Gate or Ribbon 2010.
2. Download the three files from the example directory. Choose **Developer ▸ Import Form Project...** and select all three together:
   - [leverage_loss.frm](examples/vb/leverage_loss/leverage_loss.frm) — the form layout and control events.
   - [ModVolidec.bas](examples/vb/leverage_loss/ModVolidec.bas) — the entry macro and calculation logic.
   - [ModWordInsert.bas](examples/vb/leverage_loss/ModWordInsert.bas) — inserts the calculated result as a table in the document.
3. In the document VBA project editor, choose **Project ▸ Apply Changes**, then close the editor. Use **File ▸ Save As** to save the document as `LeverageLoss.docm` (Word Macro-Enabled Document).
4. Open **File ▸ Customize ▸ Ribbon** and configure the command:

   | Setting | Example |
   |---|---|
   | Ribbon tab | Home |
   | Group name | Financial Tools |
   | Macros in | Current Document |
   | Macro | `ShowLeverageLoss` |
   | Display name | Leverage Loss |
   | Icon | Function |

   Select `ShowLeverageLoss` and click **Add**. Select the added command, enter its display name and select the icon, click **Apply name and icon**, then close Customize.

5. Open **File ▸ Options ▸ Security**, check **Trust execution of ActiveX code in this document**, and click **OK**. Enable this setting only when you trust the code.
6. On the Home ribbon, click **Financial Tools ▸ Leverage Loss**. The form opens in a modeless window. Enter the example inputs, then click **Calculate** to display the result or **Calculate and Insert Table to Word** to insert a table at the current document selection.

When the DOCM is reopened, the VBA project and form are available again, and the locally saved ribbon button still resolves to the macro. Enable document trust again before running it. The example uses the Word-shaped document API, so this particular form is intended for Ecrivaine; the ribbon customization workflow is the same in the other two apps.

### Interactive controls inside Office documents

| App | Native controls and events |
|---|---|
| **Ecrivaine** | Legacy Word text, check box and drop-down form fields; typed content controls with supported XML bindings, protection and lifecycle events; Forms ActiveX controls and `ThisDocument` event handlers. |
| **Matheuse** | Worksheet Form Controls, including linked cells, list input ranges, option groups and macro assignments; Forms ActiveX controls and worksheet-module event handlers. |
| **Oratrice** | Slide Forms ActiveX controls, slide-module events and native shape macro actions, including interaction during slide shows. |

Use the Developer ribbon or the corresponding classic menus to insert controls, enter Design Mode, edit supported properties and assign macros or event handlers. Supported changes are saved in the native Office control records rather than as browser-only widgets.

### Standalone Visual Basic and VB6 form projects

The standalone **Melina Office Visual Basic** IDE remains available under View. It provides context-aware completion and API references, compile diagnostics, conditional breakpoints, stepping, watches, an expression evaluator and a call stack. Standalone scripts can automate the open document through the supported Office DOM APIs and use message boxes, input boxes and in-app dialogs.

**View ▸ Run Form** imports supported VB6 projects, including `.vbp` and ZIP projects. A visual designer provides a toolbox, property and collection editing, control renaming, event source, undo/redo and debugging. Projects can be exported as VB6 source ZIP archives or full `.vb6web` browser projects. Supported VB6 source UserControls can also be imported, including public members and events.

- **Standalone VB6 example:** [Food Energy Calculator](examples/vb/food-energy/). In Ecrivaine, use View ▸ Run Form and select the project files to calculate food energy and insert the result into the document.

### Security and compatibility

Native VBA does not run automatically when a file is opened. Document macro runs (including custom ribbon commands and drafts) and supported control events require the **Options ▸ Security ▸ Trust execution of ActiveX code in this document** setting. It is off by default, applies to the current open document only, and is reset when the file is reopened or the VBA project or control bindings change. Trust is neither written to the Office file nor shared with other documents, and native document projects cannot invoke external host capabilities. Standalone Visual Basic scripts have a separate permission model for supported host file APIs and file dialogs in the desktop and VS Code/code-server hosts; access can be allowed, require approval or be denied. Arbitrary native ActiveX/OCX binaries are not executed.

VBA and Forms support is still a partial implementation: not every Office API, reference, event, control or property is supported. Protected, signed or unreadable VBA projects are preserved rather than unsafely modified. Native project and control round trips have automated coverage, and selected interactions have been tested in Chromium; full Microsoft Office acceptance and runtime compatibility remain pending.

See [Native VBA Support](docs/native_vba_support_spec.md) for the current implementation scope, verification and remaining limitations, and [VB6 Forms](docs/ecrivaine_vbs_form.md) for the standalone form workflow.

## Build

The pages are plain HTML and JavaScript. The VB6 engine is built from the `third_party/VB6` submodule, and that build has to exist before the extension is packed: the engine files are gitignored, and the VSIX copies `public/` as it is.

**Dependencies:** Git, [Node.js](https://nodejs.org/) (`node` on your `PATH`), and `make`. Packing the extension also needs Python 3. Nothing is installed with npm; `package.json` is the extension manifest.

```bash
git submodule update --init --recursive
make
```

**VS Code package.**

```bash
tools/package_vsix.sh
# Output path is `tmp/melinaoffice-v<version>-<commit>.vsix`.
```

Install that file in VS Code or code-server.

## Feedback and contributing

Found a file that doesn't open or save the way it should? Please [open an issue](https://github.com/acane77/MelinaOffice/issues).

Read [AGENTS.md](AGENTS.md) for the design rules and [docs/testing.md](docs/testing.md) for running it locally and testing. Building the extension is in [Build](#build) above.

## Legal

**License: mixed.** This project (Melina Office) is a derivative work of [VibeOffice](https://github.com/tcchen2026/VibeOffice).

- Upstream / VibeOffice contributions, including the original code and later updates taken from upstream, remain under the Apache License 2.0 ([LICENSE-Apache](LICENSE-Apache)).
- Code added by Melina in this project is under the GNU General Public License v3.0 ([LICENSE](LICENSE)).
- The combined work is distributed under GPLv3. The Apache-2.0 copyright notices, license text and NOTICE requirements for the upstream parts are kept.

Code taken from other projects stays under its own licence (see below).

**Independent.** Melina Office is not affiliated with, endorsed by or sponsored by Microsoft Corporation, The Document Foundation or any other maker of office software. Microsoft, Word, Excel, PowerPoint and Office are trademarks of Microsoft Corporation, and LibreOffice is a trademark of The Document Foundation. Other names are trademarks of their owners. They appear here only to say which files Melina Office works with and which programs it was tested against. In the apps, menu, command and template names follow Office's where people know them, so the apps feel familiar.

**How compatibility was built.** Melina Office reads and writes Office Open XML, the file format published as the standards ECMA-376 and ISO/IEC 29500. It is written from those standards and from the format documentation Microsoft publishes. Compatibility is checked from the outside, side by side: files from public test collections are opened, edited and saved, and the results are compared with what other programs make of the same files. LibreOffice and Microsoft Office are used in testing, as installed programs, to check that files work in both; no code from either is part of Melina Office. Melina Office was not built by examining Office's program code: no decompiling or disassembling, and no confidential documentation.

**How the code is reviewed.** Melina Office is written with the help of AI coding assistants. Such tools are trained on large amounts of public code, which may include LibreOffice and other office software, and can occasionally produce code that resembles their training material. To reduce that risk, Melina Office's code is reviewed on an ongoing basis against the open-source projects it could most plausibly resemble: office suites such as LibreOffice, Apache OpenOffice, OnlyOffice and Gnumeric, and common open-source libraries. Code that matches or closely resembles AGPL work is removed and rewritten independently, from published standards and mathematics, or replaced by an equivalent under another licence. Other code that is kept is credited, as its licence requires. The project's contribution rules ([AGENTS.md](AGENTS.md)) apply the same terms to all new code. The first full review was completed in October 2026.

**Code from other projects.** Melina Office uses, or translates into JavaScript, code under licences compatible with its own, including GPL, LGPL and MPL, and credits that code with its licence at [oss-licenses.html](public/oss-licenses.html). AGPL code is not used. If you believe something in Melina Office comes from your work without credit, please [open an issue](https://github.com/acane77/MelinaOffice/issues): we take such reports seriously and review each one.

**Artwork.** The icons, clip art, app icons and the sample documents are original. Nikki (暖暖), the assistant, is a sprite from [codex-pets.net](https://codex-pets.net/#/pets/nikki-bloom-poetry); her name and likeness are the copyright of Papergames (叠纸), also known as Infold, and that sprite is not licensed for commercial use. The menus and toolbars follow the general style of a classic desktop office suite; no artwork was copied from one.

**No warranty.** Melina Office is provided as is, without warranty of any kind (see [LICENSE](LICENSE)). Keep a copy of any file that matters before you edit it here.

## Acknowledgements

Melina Office is derived from [VibeOffice](https://github.com/tcchen2026/VibeOffice). VibeOffice's code stays under the Apache License 2.0; code added here is under GPLv3; the combined work is distributed under GPLv3, with the Apache-2.0 notices kept.
