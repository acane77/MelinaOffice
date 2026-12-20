# VB6 forms

**Status.** M7a integration is in progress. The browser path now embeds the pinned VB6 portable control renderer and form designer, not the standalone ApplicationHost or Studio IDE. The previous limited renderer is retained only for the headless Node harness. See [Native VBA Support](native_vba_support_spec.md#m7-implementation-progress) for the acceptance gaps.

View ▸ Run Form (and the View ribbon's Macros group) opens files or a directory, including complete VBP and ZIP projects. The shared VB6 importer handles the supported module types and retains original source and companion resources. Run explicitly executes the project; Design opens a separate modeless form workspace. The workspace offers a module selector, toolbox, property editing, visual selection and placement, alignment, tab order, source editing, clipboard and undo/redo of form design, explicit Run and source ZIP export. It does not save a VBP into an Office document.

The calculator and food-energy examples still insert their result via the Office DOM module. `loadProject` also accepts the engine's schema-1 project. The imported project, including its native source metadata, is separate from the running VM. External network data access is unavailable on this host; imported data configuration and virtual files stay local.

The call stops a form already running, keeps the Immediate virtual machine, and starts a new one with the running budget (5,000,000 instructions). The app's DOM module (`EcrivaineDOM`, `MatheuseDOM` or `OratriceDOM`) is added. `startup` is the `.vbp` startup, or the first form. While that machine's stack is empty, or the machine is paused, the DOM Console's Visual Basic lines use its `immediate`. Closing the last loaded form stops the machine. While it is running, the VB Form toolbar appears on its own, as the Picture toolbar does for a picture, and the ribbon shows VB Form Tools. Both carry Stop. A script, a macro or the Visual Basic IDE asks "A VB form is running, do you want to stop it?" and continues only when the form machine stops.

`createForm`, `beginModal`, `msgBox` and `inputBox` stay null until `loadProject`. `openFile` and `saveFile` stay null.

## Window and controls

`createForm` returns an object whose `controlMap` the virtual machine stores on the form. A control is a JavaScript object with `__control` and `type`, so property values keep the VB types the virtual machine already applies. Events are `vm.dispatch(instance, Name_Event, args)`. A control array passes `Index` first. Closing the window calls `requestUnload`, so `Form_QueryUnload` and `Form_Unload` can cancel it. When the unload leaves no form loaded, the form machine stops. A modeless form leaves the document editable. `Show` with a modal argument uses a modal dialog, and `beginModal` marks the other VB forms inert.

The browser renderer uses the pinned VB6 control implementations and the shared MDI controller. OLE and WebBrowser controls are explicitly refused; arbitrary native ActiveX/OCX binaries are not activated. The actual control/property/event parity audit and FRX resource rendering verification are pending; unsupported behaviors must not be counted as working merely because a control can be instantiated.

`MsgBox` and `InputBox` use `ui.msg` and `ui.prompt`. The button values are OK 1, Cancel 2, Abort 3, Retry 4, Ignore 5, Yes 6, No 7. InputBox returns an empty string on Cancel. The document module's own `MsgBox` and `InputBox`, which macros call, are not copied into the form machine, so a form's call is the virtual machine's and goes through those host slots.

## Out of this round

Full designer property pages, event-signature generation, portable custom control registration and runtime/debug parity are pending verification. Document edits from a standalone form still go through the DOM module, not through an in-document control.

## Native Word UserForms and document fields

Shapes ▸ Controls ▸ New UserForm… or Import Form Project… opens the document's
native VBA project editor. Select a supported UserForm to enable Control
Editor…. A standard module has no control layout to edit. Add UserForm
creates a flat design; the toolbox supports Label, TextBox and CommandButton.
Existing saved forms currently support selected geometry and caption edits.
Apply Changes commits the draft; saving as .docm writes native VBA and designer
streams. Arbitrary VB6 projects, nested controls, ActiveX and full property
coverage are not supported by the native writer yet.

For the `examples/vb/leverage_loss/` sample, select its .frm and both .bas files
together in Developer ▸ Import Form Project…, apply, and save as .docm.
In File ▸ Customize ▸ Ribbon, select Home and Current Document, add
ShowLeverageLoss, then set its display name and icon. Enable execution for
this open document in Options ▸ Security before clicking the command or
running the macro from the document macro list. The headless integration test
imports browser-style File objects, exercises Calculate and Insert Word,
then saves and reopens the resulting table. Microsoft Word acceptance remains pending.

The same Controls menu offers native Word legacy text, checkbox and dropdown
form fields and a separate property editor. They are not VBA UserForms or
ActiveX controls. Their values and settings are saved in the Word field data.
