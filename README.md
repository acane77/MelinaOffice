<h1 align="center">Melina Office</h1>

<p align="center">
  <b>A word processor, a spreadsheet and a presentation editor that run in your browser.</b><br>
  They open and save real .docx, .xlsx and .pptx files. Nothing to install, no account, and your files never leave your computer.
</p>

<p align="center">
  <a href="https://acane77.github.io/melinaoffice"><b>▶&nbsp;&nbsp;Try it now!</b></a>
</p>

<p align="center">
  <img src="docs/images/StartupPage.png" width="720" alt="Startup Page">
</p>

## Components

* This fork implements a vscode/code-server plugin, it works in VSCode! It runs in both browsers and VS Code.

<table>
  <tr>
    <td align="center" width="33%">
      <a href="https://acane77.github.io/melinaoffice/ecrivaine/"><img src="docs/images/ecrivaine.png" alt="Ecrivaine, the word processor, editing an event flyer"></a><br>
      <b><a href="https://acane77.github.io/melinaoffice/ecrivaine/">Ecrivaine</a></b><br>Word processor
    </td>
    <td align="center" width="33%">
      <a href="https://acane77.github.io/melinaoffice/matheuse/"><img src="docs/images/matheuse.png" alt="Matheuse, the spreadsheet, with a loan amortization schedule"></a><br>
      <b><a href="https://acane77.github.io/melinaoffice/matheuse/">Matheuse</a></b><br>Spreadsheet
    </td>
    <td align="center" width="33%">
      <a href="https://acane77.github.io/melinaoffice/oratrice/"><img src="docs/images/oratrice.png" alt="Oratrice, the presentation editor, with the sample deck: a drawn title slide, then a chart, a table, a timeline and a funnel diagram"></a><br>
      <b><a href="https://acane77.github.io/melinaoffice/oratrice/">Oratrice</a></b><br>Presentations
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

- **Smooth integration with VS Code and code-server:**: Open a `.docx`, `.xlsx` or `.pptx` from the Explorer and the app opens in editor tab. The plugin load/saves the documents from/to your local disk.

## 'Vibe Editing' in VS Code

- **Agent friendly:** This plugin also provides an MCP server, so that AI agents can edit the documents with Visual Basic for you, just to tell the agent what you want to write to the documents. 

- **Visual Basic Sandbox:** AI agents can call tools to write Visual Basic code and execute commands to edit documents in a sandbox environment exposing only essential DOM APIs.

This demostrates writing document with Copilot in VS Code with Melina Office.

<p align="center">
  <img src="docs/images/Code_MCP_Sample.png" width="720" alt="MCP Support in VS Code">
</p>

## Featured

- **Familiar.** Golden Gate, a macOS ribbon (the default look).
- **Lossless editing.** Open what colleagues send you, and save files built to open in Microsoft Office and LibreOffice, without losing what you didn't touch (below).
- **Private.** Everything runs on your machine. There is no server behind it, no upload and no sign-in.
- **Installable.** In Chrome or Edge, install it with the browser's own install control. It then opens .docx, .xlsx and .pptx files from your file manager. The same pages run inside VS Code and code-server: [docs/vscode.md](docs/vscode.md).

## Lossless editing

The goal: edit a Word, Excel or PowerPoint file here, save it in the same format, and send it to someone who uses Microsoft Office. It opens for them without an error or repair message, with your changes in place and everything else exactly as it was.

- **What Melina Office can't edit for now, it keeps.** VBA macros, embedded objects, SmartArt in layouts it does not have, video and audio, ink, 3-D models, custom XML and Office's newer extensions are written back byte for byte. Content it does edit keeps its original names and IDs, so links, comments and animations still point where they did.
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

## Visual Basic 6 Support

*Melina is still working on introducing more APIs and functionalities.*

* **VB6 API Support:**: Implemented Visual Basic APIs with security auditing strategy. Supported APIs including document DOM APIs (Word, Excel and PowerPoint object models for text, cells, slides and shapes), dialog APIs (message boxes, input boxes, in-app Office dialogs and file dialogs), and host file APIs (open, save, print to PDF, export, pictures and directory listing, each audited as always allow, request approval or always deny). Host file APIs and file dialogs work only in a host such as the VS Code or code-server plugin. Host APIs are also supported on VSCode and Desktop Platforms.

* **Visual Basic IDE: User friendly code completion and debug tools**: The VB6 IDE introduces context-aware code completions and documentations.

Editing, running and testing code in VB6 IDE.

With VB6 IDE, you can easily debug your code, make your development faster.

<p align="center">
  <img src="docs/images/VB6_IDE_CC.png" width="720" alt="VB6 Playground">
</p>

<p align="center">
  <img src="docs/images/VB6_IDE_2.png" width="720" alt="VB6 Playground">
</p>

* **VB6 Form Application Support**: Run VB6 Form Application in Vibe Office.

<p align="center">
  <img src="docs/images/VB6_Form_Example.png" width="720" alt="VB6 Form Example">
</p>

Sample code: [examples/vb/food-energy/](examples/vb/food-energy/)

Open Melina Office, navigate to "View" -> "Road Form", select all files inside [examples/vb/food-energy/](examples/vb/food-energy/), then a VB6 Form (Food Energy Calculator, shown above) will show, then you can enter the food data, then insert the calculated calorie values ​​into the document.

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
# Output path is is `tmp/melinaoffice-v<version>-<commit>.vsix`.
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
