# Native VBA Support

**Status (2026-12-17):** M1–M6 have partial implementations in all three apps. The M4–M6 stabilization closes the six regressions from the audit, with VB6 now pinned at `354aabb`. Microsoft Office acceptance and the remaining project lifecycle/metadata work are pending; none of these milestones is fully accepted yet. See the audit and stabilization records below.

**Goal.** Open, inspect, edit, create, save and execute genuine Microsoft Visual Basic for Applications (VBA) projects in Ecrivaine, Matheuse and Oratrice. A macro written in Melina Office shall be stored in the standard Office VBA project and shall run in Microsoft Office when its language and object-model dependencies are supported. The corresponding Office-authored macro shall run in Melina Office without a source rewrite when those dependencies are implemented here. Complete the portable VB6 Forms integration, extending the current Run Form subset to the controls and form capabilities already supported by our VB6 project, and support live, editable, Office-compatible controls within documents, sheets and slides. Unsupported content shall remain intact.

Native means compatibility with the Office file format, source language and host object model. It does not mean running Microsoft VBA binaries, invoking native Windows COM, or executing VB6 machine code in a browser.

## 1. Architectural decisions

- Keep the existing MIT-licensed VB6 Studio Web engine in `third_party/VB6` as the sole Visual Basic compiler and VM. Extend it with explicit VBA dialect support. Do not replace it with Wolf Basic, embed another VM, or translate user Visual Basic code to executable JavaScript.
- Implement the Office VBA file reader and writer in JavaScript, reusing the existing Compound File Binary (CFB), OVBA decompression and OPC infrastructure. Keep the file layer independent of the compiler, editor and document host.
- Share the language engine, project model, source tooling and portable form/control model with the standalone VB6 project. Put VB6/VBA language semantics in that project; keep Office-format adaptation, Office object models and host permissions in Melina Office. Do not fork a second compiler inside an app.
- Make VB6 Forms, VBA UserForms and in-document controls first-class deliverables. Share the existing VB6 control implementations, form lifecycle, designer contracts and tests wherever their behavior agrees. Keep their distinct native storage formats and host placement/binding semantics; do not implement in-document controls as floating VB6 dialogs, static pictures or another custom document format.
- Use standard Office macro-enabled packages and `vbaProject.bin` as the on-disk source of truth. The private `customXml` macro representation is legacy input, not a new document output format.
- Work offline, without an external conversion service, Office installation, server, account or runtime build step. The existing static web, desktop and VS Code builds shall use the same engine and codecs.
- Start with portable standard modules and verify both directions in real Microsoft Office before expanding the feature surface. Format compatibility, language compatibility and object-model coverage are separate acceptance criteria.

### Wolf Basic and WebAssembly

The local research reference `.references/wolfbasic` (0.2.1, inspected revision `6509a39`) is a Rust implementation of a VB6 source project parser, compiler, bytecode VM and desktop runtime. Its `wb-syntax` reads textual VBP, BAS, CLS and FRM inputs. A VBP describes a source project; it is not a compiled executable. The inspected tree does not provide an Office OVBA reader/writer or a Microsoft VBA P-code / native VB6 executable decompiler. Its bytecode is specific to its own compiler and runtime.

Use Wolf Basic only as an optional behavioral research reference. Prefer the Microsoft specifications, Office-authored files and our existing VB6 implementation. **Do not copy, translate, vendor or link Wolf Basic code for the planned implementation.** No new dependency or submodule is proposed. The inspected core crates are MIT OR Apache-2.0; its IDE and CLI are GPL-3.0-or-later. Any exceptional future reuse would be a separate reviewed decision, subject to the repository's license and provenance rules.

A pure Rust parser could in principle be compiled to WebAssembly, but the inspected Wolf runtime includes database, networking, filesystem and native-host dependencies. Its synchronous host interface does not match our asynchronous document Automation bridge. A WASM build would not supply OVBA support or the Office DOM. A second VM would introduce competing value, error, object-lifetime, debugging and event semantics. No Rust rewrite or WASM component is required for this specification. Reconsider a self-contained WASM codec or compute kernel only after profiling identifies a concrete benefit; keep the same format and engine interfaces if that happens.

## 2. Existing implementation and boundaries

| Current component | Responsibility and reuse |
|---|---|
| `public/common/crypto.js` | Compound-file reader; reuse for an embedded VBA project |
| `public/common/legacy/vba-storage.js` | CFB storage assembly; generalize/reuse rather than duplicate |
| `public/common/legacy/vba.js` | Bounded OVBA decompression, partial project metadata, opaque stream preservation |
| `public/common/legacy/vba-hosts.js` | Legacy Office host metadata, including Word VBA supplemental data |
| `public/common/opc.js` | Package ownership, relationships, content types, variant and loss contracts |
| `public/<app>/js/macros.js` | Current macro list, private XML storage, browser-wide source store; replace the document store with a project adapter |
| `public/common/macros.js` | Shared Macros dialog; keep the procedure-oriented view of a full project |
| `tools/vb6/engine-entry.mjs` and `tools/vb6/build-engine.mjs` | Headless engine exports and classic-script bundle; extend the existing build |
| `third_party/VB6/src/language/`, `src/runtime/` | Source compiler, cooperative VM, values, Automation, debugging and language services |
| `third_party/VB6/src/project/` | VBP/BAS/CLS/FRM/FRX import, source attributes, encoding, references and preservation |
| `third_party/VB6/src/controls/`, `src/designer/` | Portable control implementations, container lifecycle, properties, form windows and designer operations; reuse their supported contracts |
| `public/<app>/js/vb-host.js`, `dom-ir.js`, `dom.js` | VM host, handle-based Automation protocol, live Office-shaped object model |
| `public/common/vb-ide.js`, `vb-complete.js`, `vb-forms.js` | Existing editor, completion and portable form rendering |
| Existing app document/drawing models, Matheuse `js/objects.js`, shared OPC and legacy converters | Existing in-document object anchors, control/preview representation and preservation of native control parts and relationships; extend to live controls rather than replacing the preservation path |

Before native support the app-specific macro stores wrote separate name/source entries using the private macro namespace. Those documents remain readable; explicit migration replaces the private part with a native project. The current form project VM remains separate from the macro VM and its simplified file importer does not provide the full VB6 project import or FRX capability.

The new architecture is:

```text
Office ZIP package <--> OPC app adapter <--> OVBA codec <--> VBA project
                                                            |
VB6 source project <--> existing VB6 project importer ------+ (explicit conversion)
                                                            |
                                       shared project/source/compiler interfaces
                                                            |
                                         VB6 engine (VB6 / VBA6 / VBA7)
                                                            |
                                    Automation registry / document-bound DOM IR
                                                            |
                                         Ecrivaine / Matheuse / Oratrice
```

The arrows through the project and compiler interfaces are in-memory operations. There is no intermediate VBP file, custom XML part, embedded JSON bytecode, or proprietary language translation in the Office save path.

## 3. Native file format

### 3.1 Package variants

Read the project by its relationship, not by a hard-coded member name. New projects use the customary host paths; existing project part names and relationship IDs stay stable when possible.

| App | Macro-enabled OOXML variants | New VBA part | Host data |
|---|---|---|---|
| Ecrivaine | `.docm`, `.dotm` | `word/vbaProject.bin` | Document module, Word VBA supplemental data (`vbaData.xml`), command and event associations |
| Matheuse | `.xlsm`, `.xltm` | `xl/vbaProject.bin` | Workbook and sheet document modules, CodeName, macro assignments and control relationships |
| Oratrice | `.pptm`, `.ppsm`, `.potm` | `ppt/vbaProject.bin` | Presentation macro references, action settings, controls and application events |

A package has at most one VBA project attached to its main part with relationship type `http://schemas.microsoft.com/office/2006/relationships/vbaProject` and content type `application/vnd.ms-office.vbaProject`. Use the appropriate main-part content type and any host-specific supplementary parts/relationships required by MS-OFFMACRO2. Word requires the supplemental data relationship from the VBA project part. No extra unofficial part is needed to store our macros.

The existing legacy Office importers still convert `.doc/.dot`, `.xls/.xlt` and `.ppt/.pps/.pot` to their corresponding OOXML macro-enabled variants when they contain VBA. The converted project then follows the same reader, policy and execution path as a native OOXML project. Conversion/open itself never executes macros; there is no new legacy binary document writer.

### 3.2 OVBA codec

`vbaProject.bin` is a CFB container, not an executable DLL. Implement MS-CFB and MS-OVBA over the existing shared infrastructure. The codec shall handle:

- The text `PROJECT` stream, `PROJECTwm` module-name map, compressed `VBA/dir`, `VBA/_VBA_PROJECT` and module streams.
- The project information, reference and module records, their lengths, terminators, order, flags and version-specific fields; ANSI and Unicode names; source stream names distinct from logical module names.
- Standard, class, document and designer/UserForm modules. Preserve attributes including `VB_Name`, `VB_PredeclaredId`, member and procedure attributes, private module state, project identifiers and references.
- Project code page, locale, source bytes and line endings. Use the declared code page, not UTF-8 by default or encoding heuristics. Reuse the VB6 project's native text codecs where appropriate; cover Western and East Asian code pages. Detect unmappable edits without lossy character substitution.
- Complete bounded OVBA source decompression and a standards-compliant compression writer (compressed and raw chunks, valid terminal chunks). Check record offsets, stream sizes, sector chains, decompression expansion, module counts and allocation limits before consuming data.
- Opaque designer/control bytes, storage metadata, project protection and references that cannot be interpreted. Reading or merely listing a project does not require the compiler or resolve external references.

The `MODULEOFFSET` record determines where compressed source begins in a module stream. Read that source, not the version-dependent prefix. MS-OVBA defines the interoperable representation as text; arbitrary performance-cache bytes are not executable input to our VM.

New projects and projects whose source or structure has been edited are written in the portable source representation. Set the `_VBA_PROJECT` version field to `0xFFFF`, emit its required header and no performance cache, omit SRP caches and write source-only module streams with their corresponding offsets. Rebuild the associated project metadata consistently; do not leave Office a stale compiled representation of different code. Office compiles the source in its own VBA environment. This standard writing strategy must be confirmed on real Office files before release; it does not prove compatibility by itself.

A deliberately unmodified project takes the original-byte path instead (section 4). There is no attempt to decompile, generate or execute Microsoft P-code or to recover absent source. If the project is unreadable, protected, inconsistent, or contains a construct that cannot safely be rewritten, preserve its original bytes and refuse the unsafe edit. Do not substitute an empty or guessed project.

### 3.3 References

Read and preserve reference records, type-library identities, versions, locale, relative/absolute names and reference priority. Runtime binding resolves only built-in, trusted portable metadata/adapters already installed by the host; document reference strings never become file loads, network requests or executable factories. Unknown references remain in the file and produce a useful missing-reference or unsupported-member diagnostic when needed.

Office types and enums should use the actual library identities, names and values from the host catalogs. Early binding and IntelliSense may first use local metadata, but cannot claim that arbitrary COM type libraries or ActiveX binaries are available.

## 4. Lossless persistence and ownership

Follow [Preservation contracts](suite.md#preservation) and [LOSSLESS_SAVE.md](LOSSLESS_SAVE.md).

| State / action | Required behavior |
|---|---|
| Open, inspect, or compile without edits | Original package and VBA bytes remain immutable |
| Edit document content unrelated to VBA | Preserve the VBA binary byte-for-byte and keep valid host associations |
| Change macro source or project structure | Write a coherent source-form VBA project; preserve unrelated source, designer/control assets, opaque records and references where valid |
| Change only a document-module association | Update the affected host/project records together; do not orphan CodeName or other references |
| Damaged / unknown / unsupported project | Open document when possible; preserve VBA opaquely; disallow unsafe rewrites and report a readable diagnostic |
| Unsupported execution or syntax | Leave source and project unchanged; no format conversion or loss merely because our VM cannot run it |
| Edit locked/protected project | Refuse until there is a supported, authorized unlock path; do not bypass protection or manufacture a password |
| Signatures | Carry only signatures whose signed data and validity remain intact under the existing preservation rules; remove invalidated signatures and report the loss |
| Save as a non-macro-enabled variant | Explicitly report the macros that will be discarded; cancellation keeps the document, project and current format unchanged |

Ownership moves from opaque carry to the native project writer only when the project or a required host binding is edited. Do not regenerate unchanged projects just to normalize a stream or convert their cached representation. On an actual rewrite, preserve unaffected streams and raw records where safe, intentionally discarding only obsolete compiled caches or invalidated signatures. Such cache modernization with intact source is not by itself a user-facing loss; any ambiguity about what is executable requires explicit diagnostics, not silent conversion.

Project and host-module identities are allocated during editing, in the form found in Office-authored files. New IDs, module names and reference targets shall survive repeated saves, history, copy, recovery and reopening. Copy/delete/rename a host object through a single coordinated edit. For example, changing a worksheet tab name does not change its CodeName; sheet deletion and duplication must account for its document module and control bindings. If a safe copy or deletion cannot yet be supported, block it or make the relevant loss explicit rather than silently leaving broken references.

Keep baseline binary data out of JSON snapshots, as with OPC's immutable baseline. Store changes and stable identities in the project's undo/draft model. A macro edit is a document edit for dirty state, autosave, Save As, recovery, and host notification. Recovery snapshots containing a project must use a macro-enabled variant even when the previous saved file was macro-free. Save to a macro-enabled variant on creating the first native macro (for example, DOCX to DOCM or XLTX to XLTM); the normal Save As and format-confirmation path decides the final filename and format. Never silently write VBA into a macro-free package, or erase a newly edited project in an autosave.

## 5. In-memory project and language interoperability

### 5.1 Project-centric model

A file owns a project; a project owns modules; a module owns declarations and procedures. A procedure entry is derived from source and metadata, not a separately stored script. Extend the existing VB6 project/source interfaces where they can represent shared concepts. The Office adapter retains a binary/source baseline and patches, separate from the compiler's project view.

The model needs these concepts (field names and concrete APIs are to be finalized during implementation):

| Entity | Required state |
|---|---|
| Project | Stable internal ID, VBA name, dialect, reference order, source code page, metadata, baseline and edit state |
| Module | Stable ID, logical name, stream name, kind (standard/class/document/form), full source including hidden attributes, original bytes, flags |
| Host binding | Stable document/sheet identity and host type, CodeName or document-module identity, default instance and events |
| Reference | Original record/bytes and trusted resolved metadata, if any |
| Form | Portable control tree, code module, resource identity and native designer storage |
| Control site | Stable host/container and control identities, native class/control type, properties, resource dependencies, geometry/anchor, code name and event or macro binding (if any); an in-document site may exist without a VBA project |
| Execution state | VM, globals, object handles, debugger state and permission context; transient, never persisted as file-format state |

Use a transient compiler adapter to map this model onto the existing engine's `compileProject` / `VirtualMachine` interfaces. Normalization for the parser must not replace the document's original source. Injected Office host symbols are compiler/VM bindings, never ordinary user modules written into VBA storage.

### 5.2 VBA dialect profile in the VB6 project

Introduce explicit VB6, VBA6 and VBA7 profiles on the existing compiler/runtime interfaces; preserve VB6 as the default for standalone VB6 projects. The host chooses the target and conditional compilation environment rather than using the browser's CPU bitness. Define platform/version constants and compatibility semantics deliberately.

The inspected VB6 engine defaults `VBA7`, `Win32`, `Win64` and `Mac` to false in its conditional compiler; its Declare parser rejects `PtrSafe` as a VBA7 extension. The VBA profiles must address those differences in the compiler and value system, not by deleting syntax from input. Scope:

- VBA conditional constants and project constants, `Option Private Module`, `Option Explicit`, `Option Base`, `Option Compare`, default members and hidden attributes.
- Correct module/reference visibility and name resolution, classes, document classes, predeclared instances, `Me`, `WithEvents`, event sinks and procedure qualification.
- VBA7 declarations, `LongPtr`, `LongLong`, `PtrSafe`, and the applicable type/conversion rules for the selected target. Parsing and preserving a Declare is independent of granting permission to invoke a DLL. Native invocation remains unsupported.
- Variant subtype preservation, Missing/Empty/Null/Nothing/Error distinctions, ByRef, named and optional arguments, array lower bounds, default properties and enumeration.
- VBA library functions and error semantics, including the distinctions between compile-time, runtime and host-capability errors.

Add shared language regression tests to VB6 and host-specific regressions to Melina Office. Existing VB6 projects, `evalVB6`, `runVB6`, standalone Run Form and debugger behavior must not regress. The compatibility matrix is incremental; a syntactically valid source file may still reference an unsupported Office member. Do not promise full VBA conformance before it is measured.

### 5.3 VB6 source projects

Extend the headless build with the existing source project importer and relevant language services from `third_party/VB6/src/project/`. It already parses VBP/BAS/CLS/FRM, preserves source envelopes and encoding, and handles FRX resources and project references. Reuse it instead of creating a third native VB project parser.

Support standard module/class import and export first. Offer explicit conversion for suitable VB6 project modules and portable forms. Preserve original attributes and show diagnostics for features that do not have an Office counterpart. A VBP has a standalone startup target and may be an EXE, OLE server or control project; a VBA project has a document host. Do not silently convert startup behavior into an auto-open macro, treat an arbitrary VB6 form as a VBA UserForm, or embed a native executable in a document. VB6-specific controls, APIs, binary resources and project references need explicit compatibility checks.

The standalone VB6 IDE can later expose the same VBA dialect, inspect native VBA projects, edit their code or designer model and import/export portable modules. Keep an Office package-editing adapter separate from the VB6 engine (with a clean shared interface or reusable codec if needed). A future standalone editor must preserve the containing document and its host metadata, not rewrite the whole package through a VBP conversion. Office DOM calls cannot run outside a suitable Office host merely because the project is open in the VB6 IDE.

## 6. Runtime and host contract

The existing Automation registry and DOM IR remain the document API and security boundary; the VBA compiler must not reach raw DOM/JavaScript objects, desktop commands, network functions, or extension APIs directly.

- Each open native project has its own project-bound runtime context and Automation session. Initialize lazily after authorization; keep module globals and predeclared instances across macro calls. Switch active document without rebinding the origin of a running project. Close/reset/invalidate the relevant session on close, project-affecting edits, undo, disable, or Stop as appropriate. No live VM state is serialized.
- `ThisWorkbook` / `ThisDocument` and `Me` refer to the owning project/host object; `ActiveWorkbook` / `ActiveDocument` refer to the active object. In Matheuse today `ThisWorkbook` is an alias for `ActiveWorkbook`; correct the VBA context without breaking the existing Immediate console. Sheet CodeName binds to the sheet object independently of its caption. Multiple document modules and class instances must coexist in the same project.
- Bind standard application globals, typed objects, constants, default members and event sources via the host. Qualified types such as `Excel.Range` and `Word.Document` refer to the appropriate host types, not arbitrary script-accessible objects. Internal aliases such as `Matheuse.Application` can remain for standalone scripting but must not be required for portable VBA.
- Reuse each app's `dom-ir.js` and `dom.js`; share the generic project/runtime mechanics under `public/common/`. Extend the IR only when a real Office-compatible operation exists. Keep typed value distinctions, array bounds, handle identity, ByRef copy-back, named/optional parameters and Automation errors across the bridge. Do not convert errors into successful dummy results.
- Implement qualified macro/function resolution and `Application.Run` using the authorized project scope, arguments and return values. Macro listing is derived from eligible public procedures, respecting module scope, signatures and host rules; include qualified names to resolve collisions. Private methods, Functions, events and members of classes may be executable in code without being listed as runnable macros.
- Reuse the existing IDE/debugger protocol for project operations; "Step Into" must eventually enter the actual document project, not an unrelated single-module VM.

### 6.1 Host events and reentrancy

Wire events to actual document transactions and lifecycle transitions, not UI guesses. Examples for later phases:

| App | Event families |
|---|---|
| Ecrivaine | `ThisDocument` Open/New/Close events; application events |
| Matheuse | `ThisWorkbook` Open/BeforeClose, worksheet Change/SelectionChange, application events, EnableEvents |
| Oratrice | Application PresentationOpen/PresentationClose/SlideShowBegin/SlideShowEnd, macro action bindings |

Respect host event signatures, ordering, cancelable ByRef event arguments, user actions, project identity, and reentrant macro calls. Implement bounded nesting and an event queue/dispatch policy consistent with Office behavior; honor Excel's `EnableEvents` without causing recursive edit storms. Define authorized event startup explicitly. Do not retroactively run a missed Open event simply because the user views source. No event is registered or dispatched for a disabled project.

Macro-driven document changes must go through existing edit/undo/change-notification paths and participate in normal history semantics. Define save/close/event ordering and Stop behavior, including suspended dialog calls; do not create a nested save loop or let a stale handle edit a closed document. Excel UDFs require a separate controlled calculation mode with explicit allowed operations, dependency/recalculation semantics, error propagation and limits. They are not just a synonym for a manually run macro.

## 7. VB6 Forms, Office UserForms, in-document controls and the editor

Form support is not limited to opening a simple VBA UserForm. Complete three related but independent capabilities: full portable VB6 Forms integration, native Office UserForms, and native control sites inside Office documents. They share a control implementation layer and the same VB engine, not a single on-disk format. A given control is usable on each surface for which its host and native type are supported; a VB6-only control must not be mislabeled as an Office MSForms control just to make it embeddable.

### 7.1 Complete VB6 Forms integration

The current [VB6 forms](ecrivaine_vbs_form.md) integration runs a limited set of controls in Melina Office dialogs, skips FRX pictures and lacks the full form designer. The standalone VB6 project has a substantially larger portable browser control catalog, including container/tab lifecycle, graphics and common-control models, typed property and collection semantics, events, and a visual designer. Its `docs/COMPATIBILITY.md`, `docs/CONTROLS-COMPATIBILITY.md`, `docs/DESIGNER-SUPPORT.md` and existing tests in the submodule are the baseline, not a claim of complete native VB6 parity.

Replace the simplified integration incrementally with a reusable, headless/embeddable form and control package from `third_party/VB6`. Adapt the existing control implementations and expose their public contracts; avoid duplicating their behavior in `public/common/vb-forms.js`. Form/control factories, visuals and designer operations may use adapter slots for host services, layout, DOM mounting, and theme; do not load the standalone IDE, entire ApplicationHost or a separate runtime into each Office app. Retain the current Office window manager and look, and preserve authored control fonts, geometry and OLE/system color semantics. An unsupported property, method or control must give an explicit diagnostic, not a fake functional control with only `Tag` and geometry.

- Open complete `.vbp` projects (including projects selected as a directory or ZIP), `.frm`, `.frx`, `.bas`, `.cls`, `.ctl`/`.ctx`, `.res` and other supported companions through the VB6 importer. Preserve module/source attributes, resources, unknown project members and file encodings. Use the existing VB6 source exporter for supported VB6 edits; never write an Office document with a VBP embedded as a substitute for VBA.
- Support multiple form instances, startup `Sub Main` or form, `Load`, `Show`, `Hide`, `Unload`, `Form_Load`/initialize, query-unload cancellation, form/control focus, keyboard mnemonics, TabIndex, Default/Cancel, modal and modeless forms, menus, control arrays, dynamic `Controls.Add`/remove, nested containers, tab-page ownership, event dispatch and faithful disposal. Support MDI parent/child and additional portable layout capabilities where present in VB6 Studio Web through a contained form workspace that does not replace the Office document window. A standalone VB6 project maintains its own VM; UserForms belonging to a native document VBA project must share that project's VM and globals with its modules.
- Support authoring and editing: toolbox, drag/drop, multi-selection, move/resize/alignment, control hierarchy, tab order, Properties (including typed values, property pages and collections), event selection/code navigation, FRX assets, clipboard, undo/redo, and runtime preview/debug. Reuse the VB6 designer/model operations with a Melina Office UI adapter. Runtime preview executes only on an explicit authorized Run; editing properties or painting a designer does not execute project code.
- Reuse the portable control data binding, array/collection and event contracts, not just each control's appearance. Retain supported binding sources and update rules; gate external data providers, file dialogs and file/network access through the existing host capabilities. A VB6 project that uses a native-only API or installed OCX remains editable and preservable but cannot invoke it here.

The acceptance target is feature parity with the **portable browser capabilities implemented and tested in the pinned VB6 revision**, not just the controls listed in the first prototype. Inventory exact control names, members, property pages, designer operations, runtime events and supported backends from the source and tests when implementing. Keep a shared coverage matrix so improvements to VB6 benefit Melina Office and vice versa. At minimum, cover these groups; every portable control in the inventory must be supported by the integrated form host or have a documented host-specific blocker and an explicit follow-up:

| Group | Examples and required behavior |
|---|---|
| Intrinsic controls | Label, TextBox, CommandButton, CheckBox, OptionButton, ListBox, ComboBox; typed values, selection, lists and ItemData, input/change/click/focus events |
| Containers and graphics | Form, Frame, PictureBox, Image, Shape, Line, tab containers; parent-relative coordinates, clipping, visibility, FRX images and portable graphics operations |
| Utility controls | Timer, scrollbars, file/directory/drive selectors, CommonDialog; lifecycle, ranges, keyboard and safe file/host adapter policies |
| Common and advanced controls | TreeView, ListView, ImageList, TabStrip/SSTab, Toolbar, StatusBar, ProgressBar, Slider, calendar/date controls, rich text, grids and chart controls as supported by the shared VB6 implementation; preserve collection, selection, property-editor and event contracts |
| Data and portable custom controls | Supported data/recordset bindings and portable/source control implementations; use the shared backend abstraction and supported properties/events, never activate arbitrary native COM/OCX binaries |

Run the existing VB6 examples (including real VBP/FRM/FRX projects) inside Melina Office as well as the standalone VB6 environment. Validate runtime behavior and round trips in addition to rendered appearance; a pictured control is not a passing live control. The initial document macro milestones need not wait for every form capability, but completion of the Forms track requires this parity audit, including the previously omitted FRX/class support and designer operations.

### 7.2 Native Office UserForms

Office UserForms use the MS-OFORMS binary format and a designer/control storage within the VBA project. VB6 FRM/FRX and Office UserForms are different formats, with overlapping but not identical controls and lifecycle semantics.

Reuse the VB6 portable form/control representation, renderer, properties and VM event machinery where possible. Add an MSForms adapter for UserForm lifecycle (`Initialize`, `Activate`, `QueryClose`, `Terminate`, `Show`/`Hide`/`Unload`), controls, default members, modal/modeless behavior and events. Implement an MS-OFORMS reader/writer for supported control properties and resource streams. Preserve unknown controls, designer streams, images, fonts and binary resources. A source-only edit must not destroy the form data. An unsupported control is not a reason to replace the entire form with a blank design.

The designer and runtime shall handle standard MSForms Label, TextBox, CommandButton, CheckBox, OptionButton, ToggleButton, ListBox, ComboBox, Frame, Image, MultiPage, TabStrip, ScrollBar and SpinButton controls, and their supported properties, collections, focus, default members and event contracts. Support adding/removing/reordering controls and nested pages, editing captions, fonts, pictures, bounds and tab order, generating correctly scoped event procedures, and previewing/running a form in the same macro project. Use the Office-specific type/CLSID, designer streams, site records and resource format when saving; do not serialize VB6 control aliases as arbitrary new native control types. Treat third-party native controls separately as unsupported unless a matching safe portable adapter and valid persistence codec exist.

### 7.3 In-document controls

Provide real controls placed on the document itself, not only controls in a separate VB6 Form or VBA UserForm. Import, create, display, edit, operate and save the host's native controls. Keep the existing preservation and preview mechanisms as an opaque fallback, but make supported controls live using the same VB6/MSForms control implementations. Office recognizes the saved control and its assignments without a Melina-specific XML part or a JavaScript wrapper in the document.

Distinguish the following control families. They are not interchangeable:

| Host | Native control families and bindings |
|---|---|
| Ecrivaine | Inline/floating ActiveX controls in Word documents, plus native legacy form fields and Word content controls (SDTs) with their own typed values, locks, data bindings and event contracts; do not convert existing SDTs or legacy form fields into ActiveX merely to make them interactive |
| Matheuse | Worksheet Form Controls (buttons, checkboxes, option buttons, list/combo boxes, scroll/spin controls, labels and group boxes), including `OnAction`, linked cells and list/input ranges; worksheet ActiveX/MSForms controls, exposed through `OLEObjects`, `Shapes`, their control objects and sheet document-module events |
| Oratrice | Slide-embedded ActiveX/MSForms controls and their native slide/shape event associations; separately, native shape/action buttons and macro actions in edit/slide-show modes |

Support native control creation only for the combinations actually representable and verified in the target Office format. For Form Controls and legacy/content controls that do not require a VBA project, preserve their native standalone behavior and macro-free format where valid. Adding an actual VBA event procedure or macro binding follows the project and format rules above. Do not require arbitrary ActiveX code execution for normal form-field editing, linked-cell behavior, or a shape without a macro.

#### Control container, interaction and object model

- Model each site as a document-owned control identity with a separate control type/CLSID (where applicable), displayed name, VBA code name, supported properties/values, parent/container, document anchor, size, z-order, resources and persisted associations. Reuse Matheuse's existing sheet object identities and common OPC dependency/identity contracts; provide corresponding Word and PowerPoint adapters. A control site is not an HTML element persisted in the document.
- Render supported controls in the ordinary document/sheet/slide view with the correct layout transform and hit testing: page/inline or floating anchors in Ecrivaine, cell-relative or absolute drawing anchors in Matheuse, and slide coordinates in Oratrice. Respect zoom, scrolling, clipping, z-order, scaling, sheet/slide/page transitions, protection, print/export and preview. Do not let the application look overwrite document-authored appearance. Unsupported controls render the original preview (or an explicit placeholder when none exists), retaining their native payload.
- Add an Office-style Control Toolbox/insert-control workflow, a Design Mode or equivalent editing state, selection handles, insert/move/resize/copy/delete, a property inspector, macro assignment and View Code/event editing. Design-time pointer input selects/manipulates rather than activates; run-time pointer and keyboard input follows control semantics. Preserve document editing shortcuts and focus, ensure off-screen/unmounted controls retain their logical state, and detach stale callbacks when a sheet/slide/document closes. PowerPoint interactive behavior must be tested in the applicable slide-show state as well as editing mode.
- Connect the actual Office object model through DOM IR: controls/sites, Shapes, `ControlFormat`, `OLEObjects`/`OLEFormat.Object` where supported, and the host's corresponding form fields, content controls and action settings. Bind events to the correct project, document module or event sink using the native name, event signature, and host instance; assign Form Control/shape macro actions via the existing authorized macro resolver. Excel distinguishes the shape/site name from the control code name in event procedures (both may be related by the native writer). Preserve both identities as the native format requires. A control on a non-active sheet must not accidentally read or modify the active sheet instead of its bound target.
- Implement native two-way document bindings, including other supported Word field/content control bindings and Excel linked cells, list fill range, control values/selections, option-group behavior and macro actions. Validate and update them through the document edit transaction and calculation/event paths. Use suppression/recursion handling so programmatic updates do not cause duplicate clicks or endless change notifications. Honor read-only and protected document/sheet/control states. Follow actual Office persistence semantics for properties and values changed at runtime; transient focus, dialog/VM frames, and session-only objects are not serialized.
- At runtime, known controls use the portable control implementation plus an Office container adapter, not an imported executable/OCX, when their native class/persistence mapping is supported. An unknown ActiveX control or arbitrary OLE server is a preservation-only object, not a fake replacement with a different behavior. No arbitrary COM activation, native companion invocation or network download to obtain a control.

#### Native persistence and ownership

Read the existing native object/site records and package relationships, including the relevant OOXML control properties, ActiveX XML/binary persistence streams, OLE preview, VML/DrawingML/fallback representations and app-specific placement and references. Reuse the MS-OFORMS codec for the Forms controls whose persisted data follows that format, with the correct outer control/site serialization (not the UserForm storage layout). Other native Form Control/field/action records have their own writer. Write the representation and placement that Office produces, using corpus evidence; a file accepted by a schema alone is not enough.

| Operation | Required save behavior |
|---|---|
| Unedited or unsupported control | Preserve control parts, binary streams, site, fallback/preview and bindings byte-for-byte where not affected by document movement; keep the established opaque path |
| Move/resize or document structure edit | Update the appropriate anchor and linked representations together; retain the native payload and binding identities |
| Edit supported properties / persisted value | Update the owned property records and preview as required; preserve unrelated binary records, fonts, assets, data bindings and event/control IDs |
| Create a control | Allocate real native class/site/shape/relationship identities and required property/preview parts; integrate with the document's normal writer, including any macro-enabled variant requirement |
| Rename, copy, move to another document, delete | Use a coordinated transaction for control, owning document/shape, native parts, CodeName/event and macro references. Remap identities/dependencies, preserve or explicitly resolve event and binding conflicts, and never silently transfer or execute code. Undo/redo must restore ownership and bindings |

If a controlled property edit cannot be faithfully persisted, block that edit or offer an explicit conversion/loss decision. Do not flatten a working control just because its geometry or neighboring content changed. Preserve unrelated control data and actual user-authored code in any case. Write no custom XML or JSON in place of the required native control part. Ensure the preview/fallback, control value and native payload agree after a save and after repeated round trips. All edits must use the existing history, clipboard, recovery-draft and loss-reporting contracts.

### 7.4 Shared editor

Migrate the Macros dialog from the flat legacy list to a procedure view of the active project's modules. Expand the existing Visual Basic IDE gradually to a project tree (Modules, Class Modules, host objects, Forms and References), source editor, project diagnostics, compile/run/reset/debug, import/export and designer editing. Share form/control designer services between the native VB6 and VBA project modes; use the same property and event metadata for document controls where the host exposes that member. Use our UI components, looks and i18n rules; the new UI is not dependent on Wolf Basic Studio or a complete standalone VB6 IDE embed. Current document and global/template scopes must be explicit; do not expose untrusted projects merely because another document is active.

## 8. Security

The distinction between *read*, *compile*, *enable*, *execute*, and *write* is mandatory. File reading, editing, diagnostics, completion, design-mode preview, save, autosave and recovery never execute macro code or resolve executable references. Treat all embedded code and designer bytes as untrusted, even if they are signed (signature presence is not proof of trust). Show imported macros disabled by default. The user must explicitly enable execution in Options ▸ Security for the particular open document; this trust applies to the unchanged project and supported control events (not external host capabilities); new or changed code, reopened/recovered projects and different files cannot silently inherit an unrelated authorization. Keep file-format recognition separate from trust state, and do not store a trusted flag in the OOXML document. Displaying an in-document control cannot activate a native OLE/ActiveX server or run its VBA event handler. Ordinary non-executable control operations use only the document's normal permission/protection rules; VBA events, macro assignments and form execution use the project/run authorization separately.

[Host abilities and audit](dom_api_security.md) remains the capability contract. Add the project/run origin to the permission context. Authorization to run a document macro does not grant arbitrary filesystem, network, COM or process capabilities; automatic event handlers and UDFs require a stricter policy than an explicit user-run script. No automatic privileged host call, and no privilege escalation through `Application.Run`, nested callbacks, forms, or another document. Existing agent approvals and workspace overrides still apply.

- No raw `eval`, JavaScript injection, native DLL/Declare activation, unrestricted COM/OCX, external process launching, or direct Tauri/VS Code commands.
- Host file/path operations retain the existing allow/approval/deny rules, with explicit review of externally supplied or event-initiated actions. Do not let an imported macro load its referenced path or access data outside approved scope automatically.
- Use bounded input parsing, instruction/time budgets, cancellation, cooperative yields, limit recursion and event queues, and release Automation handles at reset/close. Ensure outstanding asynchronous calls cannot mutate the document after cancellation, unauthorized context changes or close.
- Scope virtual filesystem, settings, object handles, callbacks and capability grants to the appropriate project/session; a document must not read a previous project's state by accident.
- Protected projects remain opaque or read-only until a legitimate supported workflow authorizes editing. No password cracking, cache execution, signature fabrication or silent sanitization of user source.

The first execution milestone shall run only explicit, authorized source macros. No auto-run events, VBA UDF execution, or new external side effects until their separate security and host tests pass. Unsupported or denied host operations retain meaningful errors rather than being treated as success.

## 9. Migration from private macro storage

The old custom XML format is a compatibility reader. It is not a second authoritative document macro store.

1. Recognize only Melina Office's identifiable legacy macro XML/relationships; do not consume unrelated custom XML.
2. Present the old macro source separately for explicit migration (or import it into a new project where no conflict exists and the user accepts the conversion). Group it into valid standard modules with the correct names and original source. Preserve comments, metadata that has a standard representation, and procedure identities.
3. If a native project also exists, merge only by explicit decision; resolve module/procedure/reference conflicts without overwriting either source. Melina-specific extensions and host calls may require a diagnostic or intentional rewrite by the user. A VB6 compiler success is not sufficient proof that the result runs in Office.
4. Require a macro-enabled save for the native project. Only after a successful, lossless/accepted migration may the writer retire the corresponding private XML part and properties/relationship. An unmigrated old file retains its original representation until a safe migration is accepted; do not generate new private macro parts or dual-write migrated VBA.
5. Keep the existing browser-wide macro collection as a separate local script/template migration concern. Do not implicitly embed global macros in every file. A later native template/project store may provide Office-style global macro scope.

Open, Save, Save As, browser autosave, recovery and desktop/VS Code save behavior must agree on the authoritative project. Cancelling a conversion does not discard old macros or alter the original file. Migration must be repeatable, without duplicate modules or dangling private parts.

## 10. Proposed source layout

Names are illustrative; keep one copy of shared code and use existing app hooks. Extract any generalized CFB/OVBA functionality from legacy modules with compatibility wrappers rather than retaining two implementations. Do not use app-name checks inside the shared codecs.

| Area | Proposed location |
|---|---|
| Shared binary format and project model | `public/common/vba/` (CFB integration, compression, directory/metadata, source streams, native project reader/writer) |
| Shared migration and project lifecycle | `public/common/vba/` and existing `public/common/macros.js` |
| Package/host-specific bindings | Existing `public/<app>/js/macros.js`, OOXML readers/writers, `vb-host.js`, DOM IR and object model |
| Engine dialect, compiler, module representation, native source tooling | `third_party/VB6/src/language/`, `src/runtime/`, `src/project/` |
| Engine bundle exports | Existing `tools/vb6/` entry/build scripts; no new runtime build requirement |
| Forms/editor | Existing shared `vb-forms.js`, `vb-ide.js`, `vb-complete.js` plus shared VBA form codec |
| Portable controls and designer integration | Reusable exports from `third_party/VB6/src/controls/`, `src/designer/` and source/project helpers; shared host adapters in `public/common/`, no per-app control library copies |
| In-document control codecs/sites | Shared MSForms/property/resource code under `public/common/vba/` (or a reusable control codec), app-specific object/anchor/relationship adapters alongside existing read/write/render code and Matheuse `js/objects.js` |
| Validation | `tests/legacy/`, `tests/ooxml/`, app-specific VB/DOM tests, shared `tests/vba/` (proposed) and VB6's own tests |

Maintain classic scripts, `window.L` and existing script-load ordering; Matheuse's HTML is generated from `tools/matheuse/build/`. Extend PWA/offline asset handling where necessary. Do not mount the standalone VB6 ApplicationHost in an Office app. Preserve UI localization, look settings, ribbon coverage, and command behavior according to AGENTS.md.

## 11. Milestones and acceptance

Start with Matheuse, whose OOXML reader/writer already retains VBA, workbook and sheet CodeName, and whose DOM/IR provides a useful Excel-shaped surface. Keep the file codec shared from the first milestone, and repeat the package conformance checks in all three apps rather than treating the Excel package as a generic template.

| Milestone | Deliverable / exit criterion |
|---|---|
| M1 — Native reader | Read real Office projects, enumerate modules/references and extract source with exact code page and attributes; no execution or write. Unedited binary retained byte-for-byte in all three apps |
| M2 — Native writer | Generate a source-only native project in an empty Matheuse workbook; edit an imported standard module without destroying unrelated content. Real Excel opens without repair, VBE displays the intended source, compiles and runs it. Verify corresponding Word and PowerPoint package variants and host metadata before enabling their writers |
| M3 — Explicit execution | Execute supported standard modules, public Sub/Function calls and cross-module calls via the existing VM and host IR, with disabled-by-default policy. Round-trip Office-authored source and new Melina Office source in both applications |
| M4 — Language profiles | Shared VB6/VBA6/VBA7 compiler and runtime conformance tests; classes, references, visibility, conditional compilation and VBA7 syntax/types as supported. Keep all existing VB6 tests green |
| M5 — Document modules | Bind host objects and CodeName, make ThisWorkbook/ThisDocument correct, resolve qualified Application.Run, and preserve bindings across copy/delete/save/reopen |
| M6 — Project editor and migration | Multi-module edit/compile/debug, class import/export, project/reference UI, native save and safe private-XML migration. Verify undo, draft, history, Save As and protected/unsupported-project behavior |
| M7a — Complete VB6 Forms | Reuse the VB6 portable control/form runtime and designer contracts, full supported VBP/FRM/FRX/class import/export, multiple forms, controls and property/event coverage audit. Run existing VB6 example projects in all three Office hosts and preserve their supported source/resources |
| M7b — Native UserForms | Read and preserve form storage, execute supported MSForms controls in the document project VM, design/edit them; create, open, edit, run and save/reopen UserForms in real Office. Share the portable form model with VB6 |
| M7c — In-document controls | Live native controls and bindings in all three apps; insert, operate, edit/design, assign macros/events, round-trip, and copy/undo/redo/draft tests. Verify Form Controls, ActiveX/MSForms and host-specific field/action families with native Office samples, independently of UserForms |
| M8 — Events and calculation | Explicitly authorized Office events and macro action bindings; controlled Excel UDF calculation, reentrancy, cancellation, permissions and error tests |

M1 and M2 can proceed independently of additions to the VM. M3 may start with the existing shared VB6/VBA syntax subset; do not block that end-to-end milestone on every VBA7 feature. Extend Ecrivaine and Oratrice after the first Excel proof, with independent host acceptance checks. M7a can proceed alongside the earlier VBA milestones using the existing engine; its reusable control/host contracts are the foundation of M7b and M7c. M7c's non-executable control renderer, persistence and document bindings can proceed before M8, but its event/macro actions require an authorized project and the relevant host/event contract. All three M7 tracks are required scope, not optional enhancements to the VBA UserForm milestone. Complete them against the applicable control inventory and record any genuinely unsupported host/native features separately.

### Compatibility and regression matrix

Test and report file, editor, execution and preservation results separately. For each milestone record actual numerator/denominator, unsupported cases and the Office version/architecture used. Do not advertise broad VBA support based on a single macro or our own writer/reader agreeing.

- **Binary:** independent OVBA compression and directory fixtures, real Office-authored VBA projects, round-trip source/attributes/references, multiple languages/code pages, malformed/truncated/oversized inputs, storage trees, source offsets, project locks, signatures, unknown designer data and unchanged binary hashes.
- **Package:** all listed macro-enabled variants, corresponding macro-free Save As, Word supplemental data, Excel CodeName and controls, PowerPoint macro actions, legacy conversion and changed/unchanged part ownership. Test history/copy, template/slideshow variants, encryption/drafts as supported, and repeated saves without duplicate parts/relationships.
- **Language/host:** identical source and expected results in Microsoft Office and the shared VM where supported; scalars/Variant, arrays, ByRef, named arguments, classes, default properties, errors, multi-document scope, UserForms and events by milestone. Test both VB6 and VBA profiles.
- **VB6 Forms:** compare against the pinned VB6 project's own portable control inventory, existing VBP/FRM/FRX examples and designer/regression tests. Exercise actual pointer/keyboard input, runtime properties/collections, dynamic controls, nested containers and tabs, images, drawing, data binding, multiple forms and modal/modeless dialogs; open/edit/export/reopen supported native VB6 projects. Report portable behavior coverage, not just initialized widgets or static screenshots.
- **Office UserForms:** Office-created form → read/edit and authorized run in Melina Office → native form save/reopen and run in Office, plus the reverse. Check nested pages, fonts/pictures, designer property edits, default members, form close/cancel/return, event wiring and opaque-control preservation on source-only edits.
- **In-document controls:** real control samples in Word documents, Excel sheets and PowerPoint slides. Verify each supported family's control type, names/IDs, location, binary/property payload, preview, linked value/range, macro assignment and event wiring before and after save. Use real input in edit/design, run, and slide-show states; cover scroll/zoom, focus, protection, sheet/slide switch, nested macro calls, disabled-macro non-executable controls, copy/delete across documents, history and recovery. Create and edit supported controls in both Office and Melina Office; independently verify Office recognition and working linked values/events, not only an intact fallback image.
- **Security:** open/inspect/save/recovery cannot trigger execution; explicit authorization boundaries, malicious or malformed inputs, cross-project isolation, quantity/time limits, Stop, stale handles, event dispatch and denied host operations.
- **Office acceptance:** create in Office → read/edit/save in Melina Office → open, compile and execute in Office. Create in Melina Office → open, inspect and execute in Office → edit/save in Office → reopen and execute in Melina Office. Verify unaffected data and macros, not only a lack of repair prompts.

Use the public Office-authored corpus, the previous writer's output as a diff baseline, the package checker in `tools/ooxml/package.py`, and LibreOffice as additional independent checks. Neither schema validation nor LibreOffice opening a file constitutes Microsoft Office acceptance. For every Office-discovered file defect add a checker rule, regression test and corpus scan as specified in AGENTS.md. Use small controlled acceptance batches with checklists, test regressions on the previous revision and follow [testing.md](testing.md). Update [ecrivaine.md](ecrivaine.md), [matheuse.md](matheuse.md), [oratrice.md](oratrice.md), relevant DOM/VB specifications and the security contract with actual capabilities and measured results as the implementation lands.

## 12. Specifications and reference material

Primary sources for an independent implementation:

- [MS-CFB — Compound File Binary File Format](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/53989ce4-7b05-4f8d-829b-d08d6148375b).
- [MS-OVBA — Office VBA File Format Structure](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/575462ba-bf67-4190-9fac-c275523c75fc), particularly sections 2.3 (project and module streams), 2.4 (compression), versioning and the write examples.
- [MS-OFFMACRO2 — Office Macro-Enabled File Format Version 2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-offmacro2/802a7c98-c802-41c6-8a13-987457098d8f).
- [MS-VBAL — VBA Language Specification](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-proglanglp/a0fa63f3-19ba-4525-a22f-f0ab65dc015d) (Microsoft language specifications index).
- [MS-OFORMS — Office Forms Binary File Formats](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/ba0814db-cdd8-4b96-9764-24a717e19366).
- [VBA7 and 64-bit Office](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/64-bit-visual-basic-for-applications-overview); [Excel ThisWorkbook](https://learn.microsoft.com/en-us/office/vba/api/excel.application.thisworkbook), [Worksheet.CodeName](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.codename) and [Application.Run](https://learn.microsoft.com/en-us/office/vba/api/excel.application.run).
- [Excel OLEObjects and control names](https://learn.microsoft.com/en-us/office/vba/api/excel.oleobjects), [Word OLEFormat object](https://learn.microsoft.com/en-us/office/vba/api/word.oleformat), [PowerPoint Shape.OLEFormat](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.oleformat), and the native Office document-control records and examples applicable to each host.
- Office-authored test files, our existing VB6 submodule (inspected revision `bf59ee3`), and the app DOM specifications. Retain the existing Apache OpenOffice provenance of the OVBA code already in `public/common/legacy/`; do not replace the standards-based workflow with a port of another runtime.

This specification does not introduce any external source code. Its proposed APIs, project representation, WASM decision and milestones describe design intent; no new codec, native macro writer, VBA profile, full VB6 Forms integration, MSForms or in-document control support, or Office acceptance is implied by this document.


## Implementation record — 2026-12-16

| Milestone | Implemented and tested | Outstanding |
|---|---|---|
| M1 — partial | Shared `legacy/vba-native.js`: CFB/dir/module source, code pages, hidden attributes, reference records, project protections, unchanged binary carry. Real Excel, PowerPoint and updated Word samples read, including Word NewMacros and ThisDocument. | More reference/encoding, protected, damaged, UserForm and host corpora; more genuine Word projects. |
| M2 — partial | Source-only rewrite with cache invalidation, raw stream preservation, from-scratch project, macro-enabled OPC relations/content types, Word supplemental part, Excel document modules and CodeNames, explicit legacy migration (including cancellation and removal of the private part, verified for all three apps). Three app writers exercised in Node, including adding a standard module to an imported native project and deleting an individual standard Sub. | Microsoft Office opens/compiles/runs without repair; verify generated references and document-module metadata there, signed projects (edits refused), general module removal and class/form creation in existing projects (individual macro deletion now supported), structural host bindings (the Excel writer now refuses changed sheet bindings instead of emitting an inconsistent project), macro-free discard of edited projects, all variants. |
| M3 — partial | Tools > Macro > Macros enumerates public zero-argument standard Subs, explicit per-run consent, real module names and shared VB6 VM, cross-module Sub and Function calls and project-level variables tested. Edit opens existing Run Script editor. Native use denies external file/network providers; no automatic execution on open, parse, save or sync. | Whole-project Visual Basic IDE/debugger integration, full VBA language and object-model conformance, robust enumeration/visibility, source & project editing beyond standard modules, real browser UI and Office execution. |
| M4/M5 | No dialect milestones claimed. Initial generated document modules and CodeNames are persistence metadata, not runtime bindings. | VBA6/VBA7 profiles, ThisWorkbook/ThisDocument, Me, Application.Run, CodeName bindings and structural edits. |
| M6–M8 | Explicit private-XML migration is an initial part of M6. Existing standalone scripts, forms and IDE continue using VB6. | All project/editor work and each of M7a, M7b, M7c, plus authorized events/calculation remain required. |

The immutable OPC package owns the original binary. The app history models contain source records
with module names and kinds; the original CFB is held in an adapter baseline. No performance-cache
code is executed. New projects currently use code page 1252; unrepresentable edits are refused rather
than replaced. Imported project source editing retains hidden attributes, and refuses protected/signed
projects. The reader does not claim to resolve external references or support every reference/code page.
Imported native and legacy private macros in the same package are not merged automatically.

Run `node --test tests/vba/native.test.mjs` for the shared codec and three actual app reader/writer/VM
integration harnesses. `VBA_EXPORT=1 node --test tests/vba/native.test.mjs` also generates twelve files
under `tmp/native-vba-manual/` for desktop Office acceptance, including carried/edited/new and added-module projects for all three hosts. The reference fixtures are checked in under `tests/vba/fixtures/` and are never rewritten by the tests.
All three were authored in Office, then anonymized: author and modification properties removed, local user paths in package XML and both VBA reference records and performance caches replaced with a neutral path, timestamps normalized. The original module source bytes, source offsets, reference structure and cache version were verified unchanged apart from the anonymized path. Word contains NewMacros.Hello.
The Excel original macro displays `hello world`, PowerPoint displays `Hello world`; both edited
projects display `hello world from MelinaOffice` when reopened in the Node VM. New projects display
`MELINA_NATIVE_CREATED`. The Node harness observes MsgBox at the existing UI boundary, not a browser
dialog; package checks and Node execution do not substitute for Microsoft Office acceptance.

Verification: focused native/legacy/macros/crypto/i18n regression tests: 52 passed,
1 skipped (unavailable pinned legacy corpus). All twelve exported
packages pass `tools/ooxml/package.py check`. Word, Excel and PowerPoint original/carry VBA binaries
have matching SHA-256; carry-to-edit differs only in the VBA bin for Excel, and VBA bin plus
semantically identical content-type XML for PowerPoint and semantically identical VBA relationship XML for Word. The previous HEAD loader cannot extract
the sample with the native API. The old large-sheet tests fail identically with HEAD public
scripts; the full quick suite also has unavailable server/Chromium checks and an unrelated
Windows XP license attribution failure. No browser or Office acceptance is claimed.

### Existing-project Create update (2026-12-16)
The Macros dialog enables Create for editable native projects. The shared codec appends
a standard module, updating the dir module count and records, PROJECT declaration and
PROJECTwm name map while retaining original source bytes, reference records and opaque
streams. Word additionally inserts a macro descriptor in its supplemental XML without
rewriting existing event or command metadata. Protected/signed/unreadable projects
remain non-editable. Native tests exercise the dialog host Create callback, compile its
stub, then save and reopen both Hello and the added Melina macro in each real sample.
Microsoft Office acceptance and browser interaction remain pending.


### Macro deletion (2026-12-16)
The Macros dialog enables Delete for editable, unambiguously bounded standard Subs.
Deletion removes the selected procedure (including its member attributes), preserves
the other procedures, declarations and original line endings, and is a normal
undoable document edit. An imported module is retained even when its last macro
is deleted, which avoids disturbing native module identity, references and host
bindings. A newly created module containing only its name attribute may be discarded.
Protected, signed, read-only, malformed and conditionally declared or otherwise
ambiguous source remains non-deletable from this dialog. Callers and external
assignments are not automatically rewritten. Word removes the matching supplemental
macro descriptor while retaining other descriptors and document events.

The three Office fixtures exercise deletion, undo (original binary restored),
redo, save/reopen, and preservation of other modules and same-module procedures.
The focused suite has 54 passes and one unrelated corpus skip; the three exported
`*-melina-delete` packages pass the OOXML structure checker. Microsoft Office desktop
verification is pending. Module tree removal remains separate future work.

## M4–M6 acceptance audit — 2026-12-17

Audited the main repository at `46bb0e3` with VB6 at `bf59ee3` plus its
uncommitted language/runtime changes. The audit added tests, not runtime fixes.
The pinned VB6 commit alone does not include the new language profile or its
tests; a clean checkout/release must pin a revision containing those changes.

| Milestone | Verified in the current working tree | Remaining acceptance work |
|---|---|---|
| M4 — partial | Explicit VB6/VBA6/VBA7 language profiles, virtual Win32 constants, VBA7 `LongPtr`/`CLngPtr`, `PtrSafe` parsing with DLL invocation refused; regular classes and methods; project-local qualified `Application.Run` of public Subs/Functions, return values and private/foreign project refusal in all three hosts. | Only virtual Win32 is implemented; Office hosts select VBA7, not VBA6. Win64/Mac targets, `LongLong`, project-supplied conditional constants, predeclared classes, reference resolution, Office type library conformance and the full language/Automation matrix remain incomplete or unverified. Macro listing disagrees with conditional compilation (below). |
| M5 — partial | Word `ThisDocument`, Excel `ThisWorkbook`, worksheet CodeName, owner identity across an active-workbook change during a call, and `Me` in imported owner/worksheet modules; save/reopen and explicit invocation of document-module routines in Node. | Per-open-project VM lifetime, unsaved CodeNames, coordinated sheet create/copy/delete and document-module edits. Structural changes to imported Excel bindings are refused on save, not reconciled. Stale handles, multiple open owners and all document/history bindings need further coverage. Office event dispatch is M8, not implemented here. |
| M6 — partial | Document VBA Project window is implemented: module tree, reference inspection, source editing, add/import/export regular modules/classes, compile, run and multi-module debugging. Node tests cover the shared transactions, preservation of source/reference records, stale draft rejection, undo/redo, save/reopen, class execution and a cross-module breakpoint and stack. Legacy private XML migration on explicit consent is tested. All seven macro-enabled variants pass the new-project writer/reader/VM probe. | Actual browser editor interaction was not verified. References are inspect-only; module removal/rename and extended class/import metadata are unsupported. Signed/protected/unknown project editing is restricted; more independent fixtures are needed. Draft recovery, the actual Save As dialog including explicit discard of edited projects, copy, imported template/slideshow round trips, repeated saves and real Office acceptance are not complete. |

### Reproduced defects (fix before completing M4–M6)

1. **Native host permission boundary (all three apps, high priority).**
   `restrictHost` refuses the VM's file/network providers, but `Application.GetOpenFilename`
   reaches `L.hostAudit` via the DOM bridge. A mock VS Code host received a `host-pick`
   request and returned a placeholder path, which VBA received with `Err.Number = 0`.
   No actual picker or file access occurred in the test. The native project capability
   context must reach the DOM dispatch and be tested for other host abilities as well;
   do not break the existing standalone/user-authorized VB6 host policy.
2. **Conditional macro enumeration.** With the same `Sub Hello` in both branches
   of `#If VBA7 Then`, and `LegacyOnly` in the inactive branch, the compiler sees
   only `Hello`; `nativeMacros.names` lists `Module1.Hello` twice and `LegacyOnly`,
   and unqualified `find('Hello')` returns null. Use active compiler declarations
   and preserve source when editing/deleting conditional procedures.
3. **Project globals across activation (Excel).** A workbook counter returns 1, 2;
   an independent second workbook returns 1; returning to the first returns 1
   instead of 3. The current single saved-macro VM is unloaded when the active
   workbook changes. Keep isolated execution contexts per open project, with
   explicit invalidation on project edits/close and safe handle disposal.
4. **First-save CodeName (Excel).** In a new workbook, a macro accessing `Sheet1.Name`
   gets error 438 before saving; after saving/reopening, it returns `Sheet1`
   with error 0. CodeNames are allocated in `prepare` at save time. Allocate
   and preserve identity in the model/transaction before compilation and execution.

`node --test tests/vba/audit.test.mjs` exercises these four defects as six TODO
regressions (the first is independently reproduced in each app). A TODO is not
an acceptance pass. The helper uses a mock host and does not touch real user files.

### Test results

| Test run | Result |
|---|---|
| `node --test tests/vba/native.test.mjs` | 12/12 passed, including three Office-authored samples and the three actual app adapters/writers/VMs. |
| `node --test tests/vba/audit.test.mjs` | 3 harness passes, 6 reproduced TODO failures; 7/7 new-project macro-enabled variants (`docm`, `dotm`, `xlsm`, `xltm`, `pptm`, `ppsm`, `potm`) saved, reopened and executed with the expected main content type. |
| VB6 `tests/core-*`, `language*`, `runtime-*`, `debugger-*` | 1,443 passed, 1 skipped (independent .NET reference unavailable); includes all three new profile tests. |
| VB6 all `tests/*.test.mjs` (from its own directory, direct Node test run) | 11,522 passed, 130 failed, 48 skipped of 11,700. Failures involve environment-restricted operations (including loopback servers, process execution and browser/native packaging), plus a Node v26.12.1 internal assertion crash in `data-gateway.test.mjs`; the full suite is not green in this environment. |
| Melina `macros`, `vb-calculator`, `vb-dom-ref`, `vb-forms`, `ribbon` tests | 17 passed, 3 ribbon browser checks blocked by CDP loopback permission. |
| Matheuse `vb-macros`, `macros-save`, `dom`, `vb-playground` tests | 6/6 passed. |
| `tests/ui/smoke.test.mjs` | All four blocked before app interaction (no reachable CDP). A separate Playwright launch also failed with macOS Mach port permission denial. |

No browser interaction, Microsoft Office execution, or independent Office acceptance
is claimed by this audit. The existing Office-authored fixtures are used; the
new audit did not produce a fresh set of Microsoft Office acceptance files.
Do not advance the milestones to accepted, or begin M7 dependent work as if
the four reproduced defects were resolved.

## M4–M6 stabilization — 2026-12-17

The six reproduced TODO regressions above are now regular passing tests.

- **M4:** enumerate active VBA7/virtual Win32 declarations via the engine's
  scanner; decline ambiguous conditional source deletion. Native saved, draft
  and debug runs deny machine capabilities at the Automation dispatch boundary
  as well as the VM providers. Standalone VB6 retains its existing policy.
- **M5:** isolate saved VMs and their Automation handle registries per open
  owner, retain globals when switching owner (including Word ThisDocument
  wrapper identity), invalidate on a changed project
  signature or close, and dispose of the corresponding handles. Excel allocates
  new-project CodeNames in the macro edit transaction, before the first save;
  undo and redo restore the names together with source. Newly added sheets of
  source-only projects receive names. Imported VBA workbook sheet addition,
  deletion and copying are refused at the editing entry points rather than
  allowing an edit that the writer cannot save safely. Rename/reorder are not
  structural binding changes.
- **M6:** the project editor can remove a source-only standard or regular class
  module (including undo/redo). Imported binary modules, document modules and
  forms are not removable. Macro-free writes of edited/new native projects
  continue to refuse rather than silently discard source. The actual explicit
  discard workflow remains pending.

Validation: `node --test tests/vba/{native,audit}.test.mjs` passes all 21 tests,
including the seven macro-enabled file variants, isolated globals, stale handle
disposal, CodeName undo/redo, removal and save/reopen, and mocked external host
denial on all three execution paths. The independent Python OOXML package
checker passes all 23 newly generated carry/edit/add/delete/new/owner/profile/
project-editor files. The combined three-app VB and English catalog regression
run passes 54/54. This is structural validation, not Office acceptance.
The broader Matheuse/Ecrivaine Node run had 164 passes, 83 skips, and two
large-sheet failures also reproduced using the unchanged HEAD model. The
quick check was not green: CDP/local server was unavailable, existing license
attribution validation failed, and other non-VBA failures remain to classify.
Neither interactive browser testing nor LibreOffice/Microsoft Office acceptance
was possible in this environment.

Remaining before acceptance: imported module removal/rename and structural
document-module reconciliation, reference editing/resolution, draft recovery and
history/copy coverage, explicit macro-free Save As, protected/unsupported project
fixtures, further platform/type and Office library conformance, and independent
Office execution and preservation tests. Native UserForms and automatic Office
events remain M7/M8; do not treat stabilization as milestone acceptance.

## M7 implementation progress

The M7 implementation and verification record follows. The acceptance criteria
in §7 and the milestone table remain in effect.

| Track | Integrated path | Still required before acceptance |
|---|---|---|
| M7a | Pinned VB6 project importer/exporter, source ZIP and full browser project export, source ZIP/directory selection, shared BrowserForm and control runtime, MDI controller, shared FormDesigner workspace with arrangement, tab order, properties and collections, control name and event source edits with history, event selection, source, clipboard, history and project debugging, source UserControls with internal child events, public members and explicitly authorized source property pages. Startup audit of the pinned example projects in all three browser hosts | Full per-control property/event and debugging conformance, the HTML5 browser and Win32 process-dependent examples, and remaining provider/resource coverage |
| M7b | MS-OFORMS reader and writer for supported flat controls, surgical native record updates with history, including stored text, StdFont, site strings, styles and range properties, native ID allocation for new flat sites, modal/modeless execution, native event selection and signatures, runtime Controls.Add/Remove/Clear, native Pages and Tabs collections, preview, native raster pictures, Frame and MultiPage storage reading and creation, TabStrip creation and editing of stored tabs, surgical edits of supported properties, leaf and container controls in imported nested designs, scoped control rename with unchanged storage IDs, page creation, removal, caption and order, native substorage and ID allocation | Full native resources and property coverage, lifecycle/default member/event conformance and Office execution acceptance |
| M7c | Word legacy fields with entry/exit macros, typed content-control values, editable title/tag/locks/list items, shared scalar XML bindings and native content-control events (OnEnter/OnExit with cancellation, AfterAdd, explicit BeforeDelete, BeforeStoreUpdate and BeforeContentUpdate), imported Word/Excel/PowerPoint Forms ActiveX controls, native worksheet Form Controls with linked cells and list ranges, worksheet button macro assignment in XML/VML, native Oratrice shape actions and interactive Forms controls during a slide show, embedded control insertion from the Classic menus and Developer ribbon in all three apps, design mode in Word and Excel, slide editing/show states in Oratrice, Word, worksheet and PowerPoint slide document-module event assignments and source editing, plus PowerPoint macro actions on supported control previews | Full host object-model/event conformance, generic deletion and undo/redo BeforeDelete dispatch, XML store mutation from external APIs, ambiguous cross-module rename references, verified floating Word ActiveX creation, preview coverage for unsupported formats and Office acceptance |

Consent for saved explicit macro runs is per open project and source/binding
signature; it is not a permanent document trust decision and does not permit
external access. Document actions/drafts require separate confirmation.

Node tests in `tests/vba/m7.test.mjs` exercise the pinned classic project
import/export, authorization scope, synthetic MS-OFORMS records and CFB
preservation, synthetic native UserForm execution/save in each real app
adapter, native caption/geometry edit with undo/redo and save/reopen in each host, and slide macro action round-trip/authorization. The form binary
fixture is constructed from the specification; it is not an Office-authored
UserForm and does not establish Office acceptance. Browser interaction and
Microsoft Office acceptance remain pending.

The native project editor exposes **Control Editor…** when a supported, editable
UserForm is selected. A standard module or a project without a form does not
have a visual design to edit. **Add UserForm** creates a flat designer;
**Import Form Project…** converts supported VB6 source files into a native VBA
project draft. The flat toolbox supports Label, TextBox, CommandButton, CheckBox,
OptionButton, ToggleButton, ComboBox, ListBox, Image, TabStrip, SpinButton and ScrollBar.
New and imported forms can contain Frame and MultiPage controls. MultiPage allows page
insertion, deletion and reordering before the form is saved. Imported controls
and nested containers can be renamed, removed or reordered, and insertion
uses the native site counter when it is present. Preview Form opens an interactive
preview without starting the project VM. Apply Changes commits one document history action. The writer creates
or patches native designer f/o streams, VBFrame and module records, not a
private XML representation. Signed/protected projects and opaque designs are
not editable. Unsupported properties and control families remain M7 work.

The `examples/vb/leverage_loss/` acceptance candidate is tested through the
actual Ecrivaine Node host: import three source files, convert Form_Load to
UserForm_Initialize and KeyPress to the MSForms ReturnInteger signature, preserve source in a suitable project code page, save a
macro-enabled Word document, reopen the form, run ShowLeverageLoss modeless,
calculate 2.2 and insert a table using the Word DOM. The test also saves and
reopens the table, adds a blank UserForm to an Office-authored macro project
without changing prior module source, and round-trips all three Word legacy
form field types. The KeyPress runtime adapter converts the signature back to
the portable mutable Integer cell without changing saved source. Chromium
also opened the generated DOCM, required Run confirmation, and handled the
Calculate and Insert to Word buttons through real pointer input. The result
was 2.2 and the macro inserted a table. Microsoft Word execution remains
pending.

Testing: targeted M7 tests include synthetic native record geometry/caption
writes (including Unicode and length changes), identity-change rejection, and
each app's real project edit/history and OOXML round-trip. The browser quick
check could not start Chromium/CDP in the current environment; visual UI
verification is still required.

Targeted regressions: 42/42 passed (native VBA tests, portable form host,
i18n, Ecrivaine/Oratrice VB host tests). A later M7/i18n subset including
the Control Editor entry changes passed 16/16. The broader Node run had
226 passes and six failures: two issue render tests and the locale test
could not start the local server; the license inventory and two Matheuse
large-sheet checks also failed in files outside this change. Those three
failures have not been independently reproduced at HEAD. The UI quick run
could not reach/start Chromium. No browser or Office visual acceptance is
claimed.

The pinned VB6 classic VBP loads in all three browser hosts. A pointer click
on its command button runs `Command1_Click` and unloads the form. The wider
portable control and resource audit remains open.

The later Word field tranche adds editing affordances for native text, check
box and drop-down fields, a Developer ribbon entry, and value-only updates
under Filling in forms protection. The Word writer retains the drop-down
default separately from the current selection. The real-input regression
covers double-click properties, value changes, protection, undo/redo, reading
view and saving the native values to DOCX in Chromium. LibreOffice opened a
generated DOCX and kept all three field types on conversion to ODT. Execution
and acceptance in Microsoft Office remain pending.

Matheuse and Oratrice now expose the document UserForm actions on the
Developer ribbon and in Tools ▸ Macro. The flat UserForm writer supports
CheckBox, OptionButton, ComboBox and ListBox alongside Label, TextBox and
CommandButton. Imported worksheet Form Controls can use workbook cell and
list ranges, and supported Forms ActiveX controls can read stream and
storage persistence in workbooks and slides. The tests cover linked-cell
history, the VML/property XML update, and a bounded edit of embedded native
binary properties. Creation of embedded controls, broader Forms control
coverage, preview regeneration and native host event wiring remain open.

### Forms continuation

The flat UserForm writer preserves the original site and object bytes of
surviving controls when the structure changes. Deleting a site does not make
its ID available for reuse. Imported forms can retain a DesignExtender record
after the edited site array. The writer stores supported raster resources in
native StdPicture records, and the VB6 source project test covers FRX import,
source export and migration of a raster Image control. [Microsoft Office Forms
binary format](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/9c79701a-8c3e-4429-a139-b60ac3a1d50a)

A public XLSM sample exercises Frame and MultiPage storage, including the
unnamed internal TabStrip, ordered page IDs and child controls on both pages.
Its unsupported bound list remains in the original designer storage, and all
17 designer streams were byte-identical after a source edit. The Chromium
preview switched pages through an actual click and reported the unavailable
list control. The bound list remains preservation-only. The editor can change supported nested properties, insert or remove supported leaf controls and containers, and change page counts, captions and order. The writer preserves surviving native storage IDs and uses the highest previously allocated site ID when allocating new substorages. New
nested forms created in each app survived a save/reopen through that app’s
writer and passed the independent OOXML package checker.
[Public nested UserForm fixture](https://github.com/WilliamSmithEdward/pyOpenVBA/blob/fe47c49/tests/live_excel_testing/nested_form.xlsm)

Real-input Chromium checks exercised Developer ▸ New UserForm, the native
Control Editor, reorder, MultiPage page insertion and reordering, preview and
Apply Changes in all three apps. Word and
Excel embedded check box values changed under pointer input and survived
save/reopen. The Word sample used an imported ActiveX stream in a generated
DOCX, and the Excel and PowerPoint samples were public Office-format fixtures.
An existing Excel Form Control button was assigned a workbook macro, requested
explicit consent and wrote 42 to the sheet. Its assignment survived XLSM
save/reopen. Oratrice’s real-input regression exercises the inactive annotation
canvas and verifies that the existing pen behavior still works.


### Document controls and source controls

The Developer ribbons insert inline Word controls, cell-anchored Excel
controls and slide-embedded PowerPoint controls. Chromium inserted a Forms
check box in each app, saved it and reopened the native control. The
packages passed the independent OOXML checker and LibreOffice opened all
three. Word, Excel and PowerPoint saved private control procedures in ThisDocument,
the owning worksheet module and the owning slide module. Chromium verified
that pointer input asked for permission and executed the scoped procedure,
including reading the current control value from the PowerPoint slide
module during Slide Show. Oratrice also retains native slide macro actions.
Slide module identities use the persistent numeric slide IDs and survive
slide reordering. Comparison with public PowerPoint projects confirmed
the slide module naming convention.
[PowerPoint quiz fixture](https://github.com/mailias/powerpoint_quiz) and
[whiteboard fixture](https://github.com/sooseongcom/jeoljeong3).

The nested form test patches a Frame child caption and reorders MultiPage
tabs and page metadata without changing storage IDs or rewriting the
unaffected page streams. Editing a Frame caption and a MultiPage caption
in the public FrmNested fixture left 13 of 17 designer streams byte-identical
and retained its unsupported bound list. The imported FrmNested fixture also survived creating and removing MultiPage
pages and Frame subtrees, including a newly inserted nested Label. The
writer creates native f/o/x storage streams and preserves surviving site IDs.
Native font edits preserve unrelated record fields and adjacent object bytes;
font-name and size changes and supported effects are stored in the original
font encoding.
The unsupported bound list remains available for preservation.

The pinned VB6 ControlsLab example exercises a source UserControl
with a Label, mouse input, a public property and method, and custom events.
The embedded source runner keeps separate instance state and the designer
renders the control without executing its source. Source property pages
use the same designer history after separate consent. Chromium ran Gauge
in all three hosts and changed its readout from 25% to 70% with pointer input.
In the designer, the Gauge settings page wrote an edited value of 63 back
to the selected control.

Chromium also copied imported Word and PowerPoint check boxes, edited the
copied value, saved and reopened them. Their names and native control
binaries were independent of the originals. The Excel object writer uses
private copied control data and VML identities. In each app, Control Properties
renamed the imported check box and its private event procedure together,
then saved and reopened the macro-enabled document. Undo restored both the
original name and event association. A name already in use, or ambiguous
references from another VBA module, are rejected before the transaction.

### Portable example startup audit

Chromium started all 28 pinned root and native `.vb6web` example projects
in each of Ecrivaine, Matheuse and Oratrice. In each host 26 started
successfully, covering the calculator, gallery, data forms, events, graphics,
MDI, rich text, language and virtual Win32 samples. The HTML5 WebBrowser
example requires a safe provider for sandboxed HTML and navigation. The
AotArithmetic example calls `GetCurrentProcessId` and `ExitProcess`, which
are absent from the pinned browser Win32 runtime. Both report their
unsupported operation. The REST and GraphQL forms start without granting
external data access; network operations remain unavailable in the shared
host. All 28 examples also round-trip through the full browser project format
with the normalized project unchanged. Of these, 25 export to native VB6
source ZIP and reopen with the same module names. The calculator has characters
outside Windows-1252, and the controls and data examples have structured tree
and grid properties with no native source serialization in the pinned engine.
Their browser projects preserve these values. The classic VBP and source UserControl/PropertyPage examples were
also exercised in separate real-input tests.

The Chromium inventory mounted all 38 of the pinned engine's supported
control types in each host, with no external requests in the inventory
check. The exact toolbox inventory and remaining provider boundaries are:

| Group | Portable types exercised | Host coverage |
|---|---|---|
| Intrinsic | Label, TextBox, CommandButton, CheckBox, OptionButton, ComboBox, ListBox | Shared control model, typed values and events; native Forms has its corresponding codec |
| Containers and graphics | Frame, PictureBox, Image, Shape, Line, TabStrip, SSTab | Shared rendering, parent ownership, graphics, native raster resources, MDI and design editing |
| Utility | Timer, HScrollBar, VScrollBar, UpDown, FileListBox, DirListBox, DriveListBox, CommonDialog | Shared event and virtual filesystem implementations; external access requires a host provider |
| Common and advanced | ProgressBar, Slider, TreeView, ListView, StatusBar, Toolbar, RichTextBox, MSFlexGrid, MSHFlexGrid, DataGrid, DTPicker, MonthView, ImageList, MSChart | Shared portable runtime and designer, exercised by the control inventory and existing example projects |
| Data | Data, Adodc | Shared data/recordset APIs, local project resources; host network provider unavailable |
| Custom source | UserControl and PropertyPage | Pinned source component adapters and explicitly authorized property pages; native binary OCX activation unavailable |
| Unavailable | OLE, WebBrowser | OLE has no portable implementation. WebBrowser requires an HTML/navigation provider that enforces the document host's external access policy. |

The form project designer has a debugger with source selection, breakpoints,
break on entry, step into/over/out, continue and stop. Chromium stepped a
form startup procedure and continued to its running control in all three
hosts. The isolated source UserControl runtime exposes its public members
and events, with separate instance state. Debugging into the isolated
component VM is not exposed by the pinned adapter.

A startup or mount audit establishes that the shared control implementation
loads in each document host. Individual control behaviors also use the
pinned engine's existing tests and representative real-input checks.

### Native Word field and control interaction

Word and Excel expose Design Mode to select controls without activating them.
Oratrice's slide editor is the design state and Slide Show is the runtime
state. Word Control Properties can change an inline ActiveX control's stored
size and font. Chromium saved and reopened a 144 × 36 pt check box with an
Arial 12 pt bold font and confirmed that toggling Design Mode preserved the
control value. The package passed the OOXML checker.

Word legacy form field entry and exit macro names are editable through Control
Editor and `Document.FormFields`. For typed Word content controls, `Document.ContentControls`
exposes the native ID, title, tag, type, range, lock state and supported check
box value. Content Control Events creates the native `Document_ContentControlOnEnter`
and `Document_ContentControlOnExit` procedures in ThisDocument. Actual user
input ran both procedures and verified the ByRef Cancel behavior. The legacy
field test ran assigned entry/exit macros and verified the saved native field
records. [Word ContentControlOnEnter](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolonenter)
and [Word ContentControlOnExit](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolonexit).

The native form codec supports changing stored control properties, including
Tag, ToolTipText, visibility and tab order, supported color and enabled flags,
range limits and values, text limits, password character, and OptionButton
GroupName. The native TabStrip editor can edit, insert, remove and reorder
stored tabs with their keys, flags and captions. The regression tests exercise
these properties and verify that adjacent native records remain readable. Native
OptionButton grouping is isolated by container, page and GroupName and was
exercised in all three browser hosts. The VB6 project designer exports either
native source ZIP or the complete `.vb6web` project for designs with structured
properties and resources. Chromium changed a TabStrip caption through its
zero-based Tabs collection, added a tab and executed its Change event. The
project export test reopened a `.vb6web` with a structured list edited in
the designer. The TabStrip property editor also saved edited tab names,
tooltips and enabled flags. The VB6 designer lists supported events and
can generate their handler signatures, including the source Gauge custom
events. A source Gauge instance was also renamed with its handler, and the
portable designer undo/redo restored both the instance and source.

The native UserForm event selector generates the selected Office event
signature. All three native hosts executed Initialize, Activate, a QueryClose
that cancelled the first unload, and Terminate on the subsequent unload.
At runtime, the native Controls collection accepts the supported Forms/MSForms
ProgIDs on the UserForm, Frame and MultiPage Page, and gives new controls an
independent identity and name. Chromium exercised Add, Remove, the page-specific
Controls collection, dynamic Name, Pages.Add/Remove, and the MultiPage AddControl
event. A document-owned VBA VM also executed a native AddControl signature,
cleared and added a MultiPage page and inserted a TextBox. Save/reopen retained
only the design-time control in the native designer. Runtime changes are
confined to the live form. See [MSForms Add](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/add-method-microsoft-forms) and [MSForms Remove](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/remove-method).

A real Office-authored nested Excel form was edited to rename its MultiPage
and a child button. The native site IDs and unknown bound list remained intact,
and the corresponding VBA event procedure was renamed. A regression also
checks nested Frame and MultiPage renames using the same native site records.
The native codec rejects inconsistent names and ambiguous source references
before applying the edit.

The Classic Controls menus expose insertion, design properties and event
commands in all three apps alongside the Developer ribbon. Word content
controls have a native Properties dialog that edits title, tag, both lock
settings and drop-down/combo-box list entries, and corresponding writable
DOM properties for title, tag and locks. Chromium verified native AfterAdd
including re-add on redo, and BeforeDelete on explicit Remove Content Control,
with the event receiving the existing control object. For scalar XML bindings,
controls sharing the same store and XPath update together. The BeforeStoreUpdate
handler can change the stored value, and BeforeContentUpdate can format a peer
control's display before it is refreshed; both ByRef string events were tested
with actual input and a saved XML store. Macro-produced binding changes have
their own undo step; stale updates are discarded. See [AfterAdd](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolafteradd), [BeforeDelete](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolbeforedelete), [BeforeStoreUpdate](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolbeforestoreupdate) and [BeforeContentUpdate](https://learn.microsoft.com/en-us/office/vba/api/word.document.contentcontrolbeforecontentupdate).

The final focused Node run passed 103 checks; 17 corpus-dependent checks were
skipped because the pinned files were absent. The three-app UI smoke run passed
all four tests. The OOXML checker accepted the edited nested workbook, Word
content-control metadata, shared XML binding, list choices and document-owned
dynamic UserForm files. LibreOffice opened and converted all five. These
results verify package readability; Microsoft Office ActiveX behavior still
requires the Office acceptance environment. The repository quick check also
reports failures outside the Forms tests, including layout, license attribution,
large-sheet formulas, existing ribbon menu omissions, and drag/selection
behavior reproduced on the preceding revision.

Remaining acceptance work includes ambiguous cross-module control references,
BeforeDelete dispatch for general selection deletion and history removal,
external custom XML store APIs, full individual control property/event
conformance, independently verified floating Word ActiveX insertion, and
repair-free saves and execution in Microsoft Office with its supported ActiveX
settings. Microsoft Office execution was unavailable in the macOS verification
environment.
