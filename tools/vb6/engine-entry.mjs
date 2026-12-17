/** Headless bundle entry for Melina Office. Re-exports the engine and the
 *  declaration scan the editor uses for completion. Not ApplicationHost. */
import { compileProject, VirtualMachine, AutomationRegistry, describe, unbox, NOTHING, MISSING, VBError, VBArray } from '../../third_party/VB6/src/runtime/engine-entry.js';
import { scanDeclarations } from '../../third_party/VB6/src/language/declaration-index.js';
import { statementBefore, expressionBefore, completionSpan, completionMatches } from '../../third_party/VB6/src/language/source-context.js';
import { intrinsicCatalog } from './intrinsic-catalog.js';

export { compileProject, VirtualMachine, AutomationRegistry, describe, unbox, NOTHING, MISSING, VBError, VBArray, scanDeclarations, statementBefore, expressionBefore, completionSpan, completionMatches, intrinsicCatalog };

// Portable project I/O, controls and MDI, not the standalone ApplicationHost.
import { importFiles, sourceFiles, listProjectEntries } from '../../third_party/VB6/src/project/formats.js';
import { readZip, writeZip } from '../../third_party/VB6/src/project/zip.js';
import { BrowserForm, createBrowserControl } from '../../third_party/VB6/src/controls/controls.js';
import { RuntimeMDI } from '../../third_party/VB6/src/runtime/mdi.js';
import { CONTROL_DEFAULTS } from '../../third_party/VB6/src/project/model.js';
export { importFiles, sourceFiles, listProjectEntries, readZip, writeZip, BrowserForm, createBrowserControl, RuntimeMDI, CONTROL_DEFAULTS };

import { FormDesigner } from '../../third_party/VB6/src/designer/designer.js';
import { designerPropertyValues } from '../../third_party/VB6/src/designer/property-model.js';
import { DEFAULT_EVENTS } from '../../third_party/VB6/src/controls/controls.js';
import { defaultEventSignature } from '../../third_party/VB6/src/editor/language-service.js';
export { FormDesigner, designerPropertyValues, DEFAULT_EVENTS, defaultEventSignature };
