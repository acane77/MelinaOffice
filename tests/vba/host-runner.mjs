/* Headless app integration: the real readers, writers, document models and
 * VB6 host adapters, with the portable Melina XML tree in place of DOMParser.
 * MsgBox is observed at the existing UI boundary. Not a browser/Office test. */
import fs from 'node:fs';
import {createRequire} from 'node:module';
import {load} from '../../tools/legacy/load.mjs';
const req=createRequire(import.meta.url), app=process.argv[2], base='../../public/';
globalThis.window=globalThis;
const common=f=>req(base+'common/'+f+'.js'), local=f=>req(base+app+'/js/'+f+'.js');
common('core');L.N=s=>s;L.t=(s,...args)=>s.replace(/\{(\d+)\}/g,(_,i)=>args[i]??'');common('host-audit');
const B=load();
globalThis.DOMParser=class {parseFromString(s){return L.xmlTree.parse(s);}};if(app!=='matheuse')common('opc-order');common('macros');
const files={
  ecrivaine:['common/presets','common/geometry','common/numfmt','common/charts','common/chart-read','common/chart-draw','common/dml','dmodel','ops','common/omml','preserve','preserve-drawing','docx-read','docx-write','render','fields','bibliography-gbt7714','bibliography-data','bibliography','bibliography-format','dom','dom-ir'],
  oratrice:['common/presets','common/geometry','model','render','common/omml','common/numfmt','common/charts','common/chart-read','common/chart-draw','common/smartart','diagram','smartart-io','preserve','comments','frames','designs','properties','pptx-read','pptx-write','textedit','dom','dom-ir'],
  matheuse:[]
}[app];
if(app==='matheuse'){ req('../../tests/matheuse/load.js'); await req('../../tests/matheuse/vb-boot.js').boot();}
else {L.ui={cmd:()=>{}};for(const f of files) f.startsWith('common/')?common(f.slice(7)):local(f);const {buildEngine}=await import('../../tools/vb6/build-engine.mjs');const vm=await import('node:vm');vm.runInThisContext(fs.readFileSync(buildEngine(),'utf8'));common('vb-forms');local('vb-host');}
local('macros');
const outDir=new URL(process.env.VBA_EXPORT_DIR || '../../tmp/native-vba-manual/',import.meta.url);
const exportFiles=process.env.VBA_EXPORT==='1';
if(exportFiles) fs.mkdirSync(outDir,{recursive:true});
const output=(name,bytes)=>{if(exportFiles)fs.writeFileSync(new URL(name,outDir),bytes);};
const [ext,folder]=({matheuse:['xlsm','xl'],ecrivaine:['docm','word'],oratrice:['pptm','ppt']})[app];
const sample=fs.readFileSync(new URL('./fixtures/macro_test.'+ext,import.meta.url));
const loadDoc=async b=>app==='matheuse'?L.xlsxRead.read(b):app==='ecrivaine'?(await L.docx.read(b)).doc:L.pptx.read(b);
const save=async d=>app==='matheuse'?await L.xlsxWrite.bytes(d,{type:ext}):new Uint8Array(await (await (app==='ecrivaine'?L.docx.write(d,{format:ext}):L.pptx.write(d,{format:ext}))).arrayBuffer());
const set=d=>{if(app==='matheuse')L.app={books:[{wb:d,name:'Test'}],cur:0};else if(app==='ecrivaine'){L.D.doc=d;L.D.resetHistory();}else{L.pres=d;L.hist.clear();}};
const fresh=()=>{if(app==='matheuse'){const w=new L.model.Workbook();w.addSheet('Sheet1');return w;}return app==='ecrivaine'?L.D.newDoc():L.model.newPresentation();};
const got=[];L.ui={msg:async text=>{got.push(String(text));return 0;}};
const check=async(d,expected)=>{set(d);got.length=0;await L.macros.run('Hello');console.log(app,'VM',got);if(!got.includes(expected))throw Error('Expected message '+expected);};
const assert=(v,msg)=>{if(!v)throw Error(msg);};
const project=async bytes=>{const z=await L.zip.read(bytes);return z.get(folder+'/vbaProject.bin')?.bytes();};
const validatePackage=async bytes=>{
 const z=await L.zip.read(bytes);
 const main={xl:'workbook',word:'document',ppt:'presentation'}[folder];
 const types=await z.get('[Content_Types].xml').text();
 const rels=await z.get(folder+'/_rels/'+main+'.xml.rels').text();
 assert(types.includes('application/vnd.ms-office.vbaProject'),'missing VBA content type');
 assert(/macroEnabled/i.test(types),'missing macro-enabled main type');
 assert(rels.includes('http://schemas.microsoft.com/office/2006/relationships/vbaProject'),'missing VBA relationship');
 assert(rels.includes('vbaProject.bin'),'missing VBA target');
 if(folder==='word'){
  assert(z.get('word/vbaData.xml'),'missing Word supplemental part');
  assert(types.includes('application/vnd.ms-word.vbaData+xml'),'missing Word VBA data content type');
  assert((await z.get('word/_rels/vbaProject.bin.rels').text()).includes('wordVbaData'),'missing Word supplemental relation');
 }
};
let d=await loadDoc(sample);set(d);
const original=await project(sample);
assert(original,'Office fixture must contain vbaProject.bin');
{
 const m=L.nativeMacros.find(d,'Hello');assert(m,'Missing Hello');
 got.length=0; await L.macros.sync(); assert(!got.length,'Opening/sync executed code');
 L.ui.msg=async text=>{got.push(String(text));return 1;};await L.macros.run('Hello');assert(got.length===1,'Canceled macro executed');
 L.ui.msg=async text=>{got.push(String(text));return 0;};await check(d,app==='oratrice'?'Hello world':'hello world');
 const nativeName=B.vba.openNative(original).name;
 const qualified='Public Sub Qualified()\nApplication.Run "'+nativeName+'.'+m.moduleName+'.Hello"\nEnd Sub';
 got.length=0;await L.macros.runDraft('Qualified',qualified);
 assert(got.some(x=>x.toLowerCase()==='hello world'),'imported project-qualified Application.Run failed');
 const carry=await save(d);assert(Buffer.from(await project(carry)).equals(Buffer.from(original)),'carry bytes differ');output(app+'-carry.'+ext,carry);
 if(app==='matheuse'){ const structural=await loadDoc(sample);structural.addSheet('NewSheet');let refused=false;try{await save(structural);}catch(e){refused=/sheet VBA bindings/.test(e.message);}assert(refused,'host binding change was not refused'); }
 assert(L.macros.commit('Hello',m.source.replace(/hello world/i,'hello world from MelinaOffice')),'commit failed');await check(d,'hello world from MelinaOffice');
 const edited=await save(d);await validatePackage(edited);
 const a=B.vba.openNative(await project(sample)), b=B.vba.openNative(await project(edited));
 assert(a.modules.length===b.modules.length,'module count changed');
 for(const old of a.modules.filter(x=>x.name!==m.moduleName)) assert(Buffer.from(old.sourceBytes).equals(Buffer.from(b.modules.find(x=>x.name===old.name).sourceBytes)),'untouched module source changed');
 assert(JSON.stringify(a.references.map(r=>Array.from(r.data)))===JSON.stringify(b.references.map(r=>Array.from(r.data))),'references changed');
 const reopened=await loadDoc(edited);await check(reopened,'hello world from MelinaOffice');assert(!Buffer.from(await project(edited)).equals(Buffer.from(original)),'edit bytes same');
 output(app+'-melina-edit.'+ext,edited);
 assert(L.macroHost.can('create','Melina','document'),'Create disabled on a real project');
 let editor;L.domConsole={openScript:opts=>{editor=opts.macro;}};
 L.macroHost.create('Melina','document');
 assert(editor?.isNew && editor.name==='Melina' && /Sub Melina\(/i.test(editor.source),'Create did not open editor');
 const compiled=await L.vb.compileDraft(L.macros.draftModules('Melina',editor.source));
 assert(compiled.valid,'new macro editor stub could not compile');
 assert(L.macros.commit('Melina','Public Sub Melina()\nMsgBox "MELINA_ADDED"\nEnd Sub\n'),'add macro failed');
 got.length=0;await L.macros.run('Melina');assert(got.includes('MELINA_ADDED'),'added macro failed before save');
 const added=await save(reopened);await validatePackage(added);
 const q=B.vba.openNative(await project(added));
 assert(q.modules.length===b.modules.length+1,'added module count');
 for(const x of b.modules)assert(Buffer.from(x.sourceBytes).equals(Buffer.from(q.modules.find(y=>y.name===x.name).sourceBytes)),'previous source changed');
 assert(JSON.stringify(q.references.map(r=>Array.from(r.data)))===JSON.stringify(b.references.map(r=>Array.from(r.data))),'references changed on add');
 const newModule=q.modules.find(x=>!b.modules.some(y=>y.name===x.name));
 assert(q.projectText.includes('Module='+newModule.name),'missing PROJECT declaration');
 const oldMap=b.cfb.stream('PROJECTwm'), newMap=q.cfb.stream('PROJECTwm');
 assert(Buffer.from(newMap.subarray(0,oldMap.length-2)).equals(Buffer.from(oldMap.subarray(0,-2))),'existing module map changed');
 assert(Buffer.from(newMap.subarray(oldMap.length-2)).equals(Buffer.concat([Buffer.from(newModule.name+'\0','ascii'),Buffer.from(newModule.name+'\0\0','utf16le')])),'new module map missing');
 if(app==='ecrivaine'){
   const z=await L.zip.read(added), xml=await z.get('word/vbaData.xml').text();
   assert(xml.includes('PROJECT.NEWMACROS.HELLO') && xml.includes('PROJECT.'+newModule.name.toUpperCase()+'.MELINA'),'Word macro descriptors incomplete');
 }
 const afterAdd=await loadDoc(added);await check(afterAdd,'hello world from MelinaOffice');
 got.length=0;await L.macros.run('Melina');assert(got.includes('MELINA_ADDED'),'added macro failed after reopen');
 output(app+'-melina-add.'+ext,added);console.log(app,'add module OK');
 // Delete a real imported macro, retaining the module identity and every
 // other source stream. Undo must restore the original binary, then redo.
 const del=await loadDoc(sample);set(del);
 const deletedName=L.nativeMacros.find(del,'Hello').moduleName;
 assert(L.macroHost.can('del','Hello','document'),'Delete disabled on Office sample');
 assert(L.macroHost.remove('Hello','document'),'delete failed');
 assert(!L.macroHost.names('document').includes('Hello'),'deleted macro still listed');
 const undo=()=>app==='matheuse'?del.undo.undo():app==='ecrivaine'?L.D.undo():L.hist.doUndo();
 const redo=()=>app==='matheuse'?del.undo.redo():app==='ecrivaine'?L.D.redo():L.hist.doRedo();
 undo();assert(L.macroHost.names('document').includes('Hello'),'undo failed');
 assert(Buffer.from(await project(await save(del))).equals(Buffer.from(original)),'undo did not restore original binary');
 redo();assert(!L.macroHost.names('document').includes('Hello'),'redo failed');
 const deleted=await save(del);await validatePackage(deleted);
 const dp=B.vba.openNative(await project(deleted));
 assert(dp.modules.length===a.modules.length,'delete removed original module identity');
 assert(!/Sub Hello\(/i.test(dp.modules.find(x=>x.name===deletedName).source),'deleted source survived');
 for(const old of a.modules.filter(x=>x.name!==deletedName))assert(Buffer.from(old.sourceBytes).equals(Buffer.from(dp.modules.find(x=>x.name===old.name).sourceBytes)),'unrelated module changed on delete');
 assert(JSON.stringify(a.references.map(r=>Array.from(r.data)))===JSON.stringify(dp.references.map(r=>Array.from(r.data))),'references changed on delete');
 if(app==='ecrivaine')assert(!(await (await L.zip.read(deleted)).get('word/vbaData.xml').text()).includes('PROJECT.NEWMACROS.HELLO'),'deleted Word descriptor survived');
 set(await loadDoc(deleted));assert(!L.macroHost.names('document').includes('Hello'),'deleted macro returned after reopening');
 output(app+'-melina-delete.'+ext,deleted);
 // With another macro in a different module, deleting one cannot delete the other.
 set(afterAdd);assert(L.macros.remove('Hello'),'delete with sibling module failed');
 const sibling=await save(afterAdd);set(await loadDoc(sibling));
 got.length=0;await L.macros.run('Melina');assert(got.includes('MELINA_ADDED'),'sibling macro lost');
 assert(!L.macroHost.names('document').includes('Hello'),'deleted sibling returned');
 if(app==='ecrivaine'){const xml=await (await L.zip.read(sibling)).get('word/vbaData.xml').text();assert(!xml.includes('PROJECT.NEWMACROS.HELLO')&&xml.includes('.MELINA'),'Word sibling descriptor changed');}
 console.log(app,'delete macro OK');
}
d=fresh();set(d);assert(L.macros.commit('Hello','Public Sub Hello()\n    MsgBox "MELINA_NATIVE_CREATED"\nEnd Sub\n'),'new commit');
await check(d,'MELINA_NATIVE_CREATED');
const nativeHost=L.vb.current().macroMachine.host;
assert(await nativeHost.dataHttpAuthorize({})===false,'native network policy allowed access');
for(const fn of ['dataFetch','openFile','saveFile']){let denied=false;try{nativeHost[fn]();}catch(e){denied=e.number===70;}assert(denied,'native host did not deny '+fn);}
assert(nativeHost.createForm===null,'native forms unexpectedly enabled');
const created=await save(d);await validatePackage(created);assert(await project(created),'no VBA part');output(app+'-melina-new.'+ext,created);
if(app==='ecrivaine'){const z=await L.zip.read(created);assert((await z.get('word/vbaData.xml').text()).includes('VBAPROJECT.MODULE1.HELLO'),'new Word descriptor missing');}
await check(await loadDoc(created),'MELINA_NATIVE_CREATED');
// Cross-module calls and globals survive authorized calls within one project.
d=fresh();set(d);
assert(L.macros.commit('CountUp','Public Counter As Long\nPublic Sub CountUp()\nCounter = Counter + 1\nMsgBox Counter\nEnd Sub\nPublic Function AddNumbers(ByVal A As Long, ByVal B As Long) As Long\nAddNumbers = A + B\nEnd Function\n'),'global module');
assert(L.macros.commit('Cross','Public Sub Cross()\nModule1.CountUp\nMsgBox Module1.AddNumbers(20, 22)\nEnd Sub\n'),'second module');
got.length=0;await L.macros.run('Cross');assert(got.includes('1'),'cross-module call failed');assert(got.includes('42'),'cross-module Function failed');
got.length=0;await L.macros.run('Cross');assert(got.includes('2'),'global not retained');
console.log(app,'cross-module/global OK');
// Native target and Application.Run dispatch stay within the authorized project.
d=fresh();set(d);
assert(L.macros.commit('Target','Public Sub Target()\nMsgBox "RUN_TARGET"\nEnd Sub\nPublic Function Add(ByVal n As LongPtr) As LongPtr\nAdd = n + 1\nEnd Function\nPrivate Sub Hidden()\nMsgBox "NOT_ALLOWED"\nEnd Sub'),'Run module');
let ownerCheck=app==='matheuse'?'MsgBox ThisWorkbook.Name\n':app==='ecrivaine'?'MsgBox ThisDocument.Name\n':'';
if(app==='matheuse'){d.sheets[0].codeName='NativeSheet';ownerCheck+='MsgBox NativeSheet.Name\nMsgBox NativeSheet.CodeName\n';}
const caller='Public Sub Caller()\n#If VBA7 And Win32 Then\nApplication.Run "Module1.Target"\nMsgBox Application.Run("VBAProject.Module1.Add", 41)\nMsgBox TypeName(Application.Run("VBAProject.Module1.Add", 41))\n'+ownerCheck+'#End If\nOn Error Resume Next\nApplication.Run "Module1.Hidden"\nMsgBox Err.Number\nErr.Clear\nApplication.Run "OtherProject.Module1.Target"\nMsgBox Err.Number\nEnd Sub';
assert(L.macros.commit('Caller',caller),'Run caller');
got.length=0;await L.macros.run('Caller');
console.log(app,'VBA7 and Run',got);
assert(got.includes('RUN_TARGET') && got.includes('42') && got.includes('Long'),'Application.Run failed');
assert(got.filter(x=>x==='35').length===2 && !got.includes('NOT_ALLOWED'),'Application.Run escaped project/visibility');
if(app==='matheuse')assert(got.includes('Test') && got.includes('Sheet1') && got.includes('NativeSheet'),'ThisWorkbook or CodeName failed');
if(app==='ecrivaine')assert(got.some(x=>/^Document/.test(x)),'ThisDocument failed');
if(app==='matheuse'){
  // A change of active workbook must not redirect the project owner.
  const other=fresh(); L.app.books.push({wb:other,name:'Other'});
  assert(L.macros.commit('Owner','Public Sub Owner()\nWorkbooks(2).Activate\nMsgBox ActiveWorkbook.Name\nMsgBox ThisWorkbook.Name\nMsgBox Application.ThisWorkbook.Name\nEnd Sub'),'owner macro');
  got.length=0;await L.macros.run('Owner');
  assert(got.includes('Other') && got.filter(x=>x==='Test').length===2,'ThisWorkbook followed active workbook');
}
// Edit the source of an actual Office-authored document module, save it
// through the app writer, and reopen. Events are never automatically invoked.
if(app!=='oratrice'){
  d=await loadDoc(sample);set(d);
  const ownerName=app==='matheuse'?(d.codeName||'ThisWorkbook'):'ThisDocument';
  const owner=d.macros.find(m=>m.kind==='document' && m.moduleName===ownerName);
  assert(owner,'Office sample lacks document owner module');
  const active=app==='matheuse'?'ActiveWorkbook':'ActiveDocument';
  const event=app==='matheuse'?'Workbook_Open':'Document_Open';
  owner.source+='\r\nPublic Sub ProjectProbe()\r\nMsgBox Me.Name\r\nMsgBox Me Is '+active+'\r\nEnd Sub\r\n';
  let sheetCall='';
  if(app==='matheuse'){
    const sheet=d.sheets.find(sh=>sh.kind==='worksheet' && sh.codeName);
    const sheetModule=d.macros.find(m=>m.kind==='document' && m.moduleName===sheet?.codeName);
    assert(sheetModule,'Office sample lacks worksheet code module');
    sheetModule.source+='\r\nPublic Sub SheetProbe()\r\nMe.Range("A1").Value = 42\r\nMsgBox Me.Range("A1").Value\r\nMsgBox Me.CodeName\r\nEnd Sub\r\n';
    sheetCall=sheet.codeName+'.SheetProbe\n';
  }
  assert(L.macros.commit('OwnerProbe','Public Sub OwnerProbe()\n'+ownerName+'.ProjectProbe\n'+sheetCall+'End Sub'),'document module caller');
  const ownerFile=await save(d);await validatePackage(ownerFile);
  // The manual Office file has no automatic event handler.
  output(app+'-melina-owner-module.'+ext,ownerFile);
  owner.source+='\r\nPrivate Sub '+event+'()\r\nMsgBox "AUTO_EVENT_MUST_NOT_RUN"\r\nEnd Sub\r\n';
  d=await loadDoc(await save(d));set(d);
  got.length=0;await L.macros.sync();assert(!got.length,'document event executed on sync');
  await L.macros.run('OwnerProbe');
  console.log(app,'Me',got);
  assert(got.some(x=>/^(Test|Document)/.test(x)) && got.some(x=>x==='True'||x==='-1'),'Me binding or object identity failed');
  assert(!got.includes('AUTO_EVENT_MUST_NOT_RUN'),'document event executed');
  if(app==='matheuse')assert(got.includes('42'),'worksheet Me binding failed');
}
// Manual profile/Run file built from Office's original project, not our own writer.
d=await loadDoc(sample);set(d);
assert(L.macros.commit('ProfileEntry','Public Function ProfileTarget(ByVal n As Long) As Long\nProfileTarget = n + 1\nEnd Function\nPublic Sub ProfileEntry()\nMsgBox "PROFILE_TARGET"\nEnd Sub'),'profile target module');
const target=L.nativeMacros.modules(d).at(-1).moduleName;
const pName=B.vba.openNative(original).name;
assert(L.macros.commit('ProfileProbe','Public Sub ProfileProbe()\n#If VBA7 Then\nDim p As LongPtr\np = CLngPtr(41)\nMsgBox Application.Run("'+pName+'.'+target+'.ProfileTarget", p)\n#Else\nMsgBox "VBA6"\n#End If\nEnd Sub'),'profile probe');
const profileFile=await save(d);await validatePackage(profileFile);output(app+'-melina-profile.'+ext,profileFile);
d=await loadDoc(profileFile);set(d);got.length=0;await L.macros.run('ProfileProbe');assert(got.includes('42'),'reopened profile probe failed');
// First unsaved native draft has the same compiler/security profile as Save.
d=fresh();set(d);
const draft='Public Sub Draft()\nDim p As LongPtr\np = 42\nMsgBox p\nEnd Sub';
assert((await L.vb.compileDraft(L.macros.draftModules('Draft',draft))).valid,'first draft compile');
got.length=0;await L.macros.runDraft('Draft',draft);
assert(got.includes('42') && !d.macros?.length,'first draft did not execute transient native source');
// Class-source integration (synthetic model record, not an Office-authored class fixture).
d=fresh();set(d);
assert(L.macros.commit('UseClass','Public Sub UseClass()\nDim item As Arithmetic\nSet item = New Arithmetic\nMsgBox item.AddOne(41)\nEnd Sub'),'class caller');
d.macros.push({moduleName:'Arithmetic',name:'Arithmetic',kind:'class',source:'Attribute VB_Name = "Arithmetic"\nPrivate Sub Class_Initialize()\nMsgBox "CLASS_INIT"\nEnd Sub\nPublic Function AddOne(ByVal x As Long) As Long\nAddOne = x + 1\nEnd Function'});
got.length=0;await L.macros.sync();assert(!got.length,'class executed during sync');
await L.macros.run('UseClass');assert(got.includes('CLASS_INIT') && got.includes('42'),'class execution failed');
// M6 project editor: compile/apply one multi-module draft against an actual
// Office-authored project. Import/export regular classes, preserve metadata,
// and exercise the same transaction that the modeless project window uses.
d=await loadDoc(sample);set(d);
const info=L.nativeMacros.projectInfo(d),records=info.modules.map(m=>({...m}));
assert(info.editable && info.references.length,'project properties/references missing');
const classSource='VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1\r\nEND\r\nAttribute VB_Name = "NativeArithmetic"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\nPublic Function AddOne(ByVal n As Long) As Long\r\nAddOne = n + 1\r\nEnd Function\r\n';
const importedClass=L.nativeMacros.importModule(d,records,'NativeArithmetic.cls',classSource);
records.push(importedClass);
records.push(L.nativeMacros.newModule(d,records,'standard','ProjectMain','Public Sub ProjectEntry()\nDim n As NativeArithmetic\nSet n = New NativeArithmetic\nMsgBox n.AddOne(41)\nEnd Sub\n'));
const exportedClass=await L.nativeMacros.exportModule(d,importedClass);
assert(exportedClass.name==='NativeArithmetic.cls','class export filename');
const exportedText=await L.nativeMacros.readModuleFile(d,{arrayBuffer:async()=>exportedClass.bytes});
const roundtripClass=L.nativeMacros.importModule(d,info.modules,'NativeArithmetic.cls',exportedText);
assert(roundtripClass.source===importedClass.source,'class text import/export mismatch');
let duplicate=false;try{L.nativeMacros.importModule(d,records,'NativeArithmetic.cls',exportedText);}catch(e){duplicate=true;}assert(duplicate,'duplicate class name accepted');
got.length=0;
assert((await L.vb.compileDraft(L.nativeMacros.runtimeRecords(d,records))).valid,'multi-module class draft did not compile');
assert(!got.length,'compile executed macro');
const tampered=records.map(m=>({...m}));
tampered[0].source=tampered[0].source.replace(/Attribute VB_Name = "[^"]+"/i,'Attribute VB_Name = "WrongName"');
let refused=false;try{await L.macros.applyProject(d,info.token,tampered);}catch(e){refused=true;}assert(refused,'project editor accepted attribute edits');
assert(JSON.stringify(d.macros)===info.token,'failed apply modified model');
assert(await L.macros.applyProject(d,info.token,records),'apply project failed');
assert(!await L.macros.applyProject(d,info.token,records),'stale project snapshot accepted');
const undoProject=()=>app==='matheuse'?d.undo.undo():app==='ecrivaine'?L.D.undo():L.hist.doUndo();
const redoProject=()=>app==='matheuse'?d.undo.redo():app==='ecrivaine'?L.D.redo():L.hist.doRedo();
undoProject();assert(JSON.stringify(d.macros)===info.token,'project undo did not restore all modules');
redoProject();assert(d.macros.some(m=>m.moduleName==='NativeArithmetic'),'project redo lost class');
const projectEdited=await save(d);await validatePackage(projectEdited);
const clsProject=B.vba.openNative(await project(projectEdited));
assert(clsProject.modules.find(m=>m.name==='NativeArithmetic')?.kind==='class','native writer lost class kind');
assert(clsProject.projectText.includes('Class=NativeArithmetic'),'native writer missing class declaration');
const origProject=B.vba.openNative(original);
assert(JSON.stringify(clsProject.references.map(r=>Array.from(r.data)))===JSON.stringify(origProject.references.map(r=>Array.from(r.data))),'project edit changed reference data');
for(const m of origProject.modules)assert(Buffer.from(m.sourceBytes).equals(Buffer.from(clsProject.modules.find(n=>n.name===m.name).sourceBytes)),'project edit changed original module');
output(app+'-melina-project-editor.'+ext,projectEdited);
d=await loadDoc(projectEdited);set(d);got.length=0;await L.macros.run('ProjectEntry');
assert(got.includes('42'),'native class did not execute after reopening');
console.log(app,'project editor class import/export, compile, history, save/reopen OK');
// Debug the saved native project with its actual module identities, on the
// existing debugger VM. A breakpoint in a class must pause across modules.
const debugHost=await L.vb.session(),debugRecords=L.nativeMacros.runtime(d);
const begun=await debugHost.debugBegin(null,debugRecords);
try{
  assert(await begun.vm.host.dataHttpAuthorize({})===false,'native debugger lost host restrictions');
  const classLine=debugRecords.find(m=>m.moduleName==='NativeArithmetic').source.split(/\r\n|\r|\n/).findIndex(line=>/^AddOne =/.test(line))+1;
  begun.vm.setBreakpoint('NativeArithmetic',classLine);
  const paused=new Promise(resolve=>begun.vm.on('pause',resolve));
  got.length=0;
  const running=begun.vm.start({entry:{module:'ProjectMain',procedure:'ProjectEntry'}});
  const ev=await Promise.race([paused,running.then(()=>null)]);
  assert(ev?.instruction.source==='NativeArithmetic','native debugger missed class breakpoint');
  const stack=begun.vm.debugStack();
  assert(stack.some(f=>f.module==='ProjectMain')&&stack.some(f=>f.module==='NativeArithmetic'),'native debugger lost cross-module stack');
  begun.vm.resume('continue');await running;
  assert(got.includes('42'),'native debug execution did not finish');
}finally{debugHost.debugEnd();}
console.log(app,'native multi-module debugger OK');
// The new-project writer must also support classes without a donor binary.
d=fresh();set(d);
const blankInfo=L.nativeMacros.projectInfo(d),blankRecords=[];
blankRecords.push(L.nativeMacros.importModule(d,blankRecords,'NativeArithmetic.cls',classSource));
blankRecords.push(L.nativeMacros.newModule(d,blankRecords,'standard','ProjectMain','Public Sub ProjectEntry()\nDim n As NativeArithmetic\nSet n = New NativeArithmetic\nMsgBox n.AddOne(41)\nEnd Sub'));
assert(await L.macros.applyProject(d,blankInfo.token,blankRecords),'from-scratch project edit failed');
const blankProject=await save(d);await validatePackage(blankProject);
d=await loadDoc(blankProject);set(d);got.length=0;await L.macros.run('ProjectEntry');assert(got.includes('42'),'from-scratch class project did not execute');

// Multiple procedures in one module: retain declarations and exact sibling source.
d=fresh();set(d);
const retained='Public Counter As Long\nPublic Sub Keep()\nMsgBox "KEEP_SOURCE"\nEnd Sub\nPrivate Sub Hidden()\nEnd Sub\nPublic Function Sum() As Long\nSum = 4\nEnd Function\n';
assert(L.macros.commit('DeleteMe',retained+'Public Sub DeleteMe()\nMsgBox "DELETE"\nEnd Sub\n'),'multi procedure setup failed');
const multi=await save(d);d=await loadDoc(multi);set(d);
const originalMulti=L.nativeMacros.find(d,'DeleteMe').source;
assert(L.macros.remove('DeleteMe'),'multi-procedure deletion failed');
const kept=L.nativeMacros.find(d,'Keep');
assert(kept.source===originalMulti.replace('Public Sub DeleteMe()\r\nMsgBox "DELETE"\r\nEnd Sub\r\n',''),'other procedures or declarations changed');
const multiOut=await save(d);set(await loadDoc(multiOut));
got.length=0;await L.macros.run('Keep');assert(got.includes('KEEP_SOURCE'),'same-module sibling failed');
assert(!L.macroHost.names('document').includes('DeleteMe'),'multi-procedure delete did not persist');
// Legacy private document macros are converted only on explicit consent.
d=fresh();set(d);d.macros=[{name:'Hello',source:'Public Sub Hello()\nMsgBox "LEGACY_MIGRATED"\nEnd Sub\n'}];
const old=await save(d);assert(!(await project(old)),'legacy setup unexpectedly native');
d=await loadDoc(old);set(d);assert(L.macroHost.canMigrate('document'),'legacy migration unavailable');
assert(!L.macroHost.can('create','NewMacro','document'),'private creation available');
assert(!L.macros.commit('NewMacro','Public Sub NewMacro()\nEnd Sub'),'new private macro committed');
L.ui.msg=async()=>1;assert(!(await L.macroHost.migrate()),'cancel migrated');assert(!L.nativeMacros.native(d),'cancel changed project');
L.ui.msg=async text=>{got.push(String(text));return 0;};assert(await L.macroHost.migrate(),'migration failed');
const migrated=await save(d);await validatePackage(migrated);assert(await project(migrated),'migrated project missing');
const z=await L.zip.read(migrated);assert(!z.get('customXml/itemMacros.xml'),'private part remained');
await check(await loadDoc(migrated),'LEGACY_MIGRATED');
console.log(app,'migration OK');
// Audit-only probes run with a mock VS Code host: never open a real picker
// or read/write any user's file. Known failures are tracked in audit.test.mjs.
if(process.env.VBA_AUDIT==='1'){
  const report={};
  d=fresh();set(d);
  const calls=[],originalHost=VO.host;
  try{
    VO.host={kind:'vscode',request:async req=>{calls.push(req);return {ok:true,paths:['audit-placeholder']};}};
    assert(L.macros.commit('FileProbe','Public Sub FileProbe()\nOn Error Resume Next\nMsgBox Application.GetOpenFilename()\nMsgBox Err.Number\nEnd Sub'),'file probe commit');
    got.length=0;await L.macros.run('FileProbe');
    report.filePicker={calls:calls.slice(),output:got.slice()};
    const nativeRecord=L.nativeMacros.runtime(d),probeSource='Public Sub FileProbe()\nOn Error Resume Next\nMsgBox Application.GetSaveAsFilename()\nMsgBox Err.Number\nDim f As Object\nSet f = Application.FileDialog(1)\nMsgBox f.Show\nMsgBox Err.Number\nEnd Sub';
    got.length=0;calls.length=0;await L.macros.runDraft('FileProbe',probeSource);
    report.draftPicker={calls:calls.slice(),output:got.slice()};
    const dbgHost=await L.vb.session(),begun=await dbgHost.debugBegin(null,nativeRecord);
    try{got.length=0;calls.length=0;await begun.vm.start({entry:{module:L.nativeMacros.find(d,'FileProbe').moduleName,procedure:'FileProbe'}});report.debugPicker={calls:calls.slice(),output:got.slice()};}finally{dbgHost.debugEnd();}
    calls.length=0;got.length=0;await L.vb.runDraft([{name:'FileProbe',source:'Public Sub FileProbe()\nMsgBox Application.GetOpenFilename()\nEnd Sub'}],'FileProbe');
    report.standalonePicker={calls:calls.slice(),output:got.slice()};
  }finally{VO.host=originalHost;}
  // Exercise all macro-enabled variants using the actual app writer/reader.
  const writeAs=async(model,format)=>app==='matheuse'?L.xlsxWrite.bytes(model,{type:format}):new Uint8Array(await (await (app==='ecrivaine'?L.docx.write(model,{format}):L.pptx.write(model,{format}))).arrayBuffer());
  const variants={matheuse:['xlsm','xltm'],ecrivaine:['docm','dotm'],oratrice:['pptm','ppsm','potm']}[app];
  d=fresh();set(d);
  assert(L.macros.commit('VariantProbe','Public Sub VariantProbe()\nMsgBox "VARIANT_OK"\nEnd Sub'),'variant probe commit');
  const beforeDiscard=JSON.stringify(d.macros);
  let discardRefused=false;try{await writeAs(d,({matheuse:'xlsx',ecrivaine:'docx',oratrice:'pptx'})[app]);}catch(e){discardRefused=true;}
  assert(discardRefused&&JSON.stringify(d.macros)===beforeDiscard,'macro-free save silently removed edited project');
  report.variants=[];
  for(const format of variants){
    const bytes=await writeAs(d,format),pkg=await L.opc.open(bytes);
    const reopened=await loadDoc(bytes);set(reopened);got.length=0;
    await L.macros.run('VariantProbe');
    report.variants.push({requested:format,actual:L.opc.variant(pkg),output:got.slice()});
  }
  // A newly added source-only module can be removed without any CFB rewrite.
  d=fresh();set(d);const addedInfo=L.nativeMacros.projectInfo(d);
  const main=L.nativeMacros.newModule(d,[],'standard','MainProbe','Sub MainProbe()\nMsgBox "MAIN"\nEnd Sub');
  const extra=L.nativeMacros.newModule(d,[main],'class','Disposable','');
  assert(await L.macros.applyProject(d,addedInfo.token,[main,extra]),'add source-only modules');
  const removalInfo=L.nativeMacros.projectInfo(d);assert(L.nativeMacros.moduleRemovable(d,extra),'new module not removable');
  assert(await L.macros.applyProject(d,removalInfo.token,[main]),'remove source-only module');
  const undoEdit=()=>app==='matheuse'?d.undo.undo():app==='ecrivaine'?L.D.undo():L.hist.doUndo();
  const redoEdit=()=>app==='matheuse'?d.undo.redo():app==='ecrivaine'?L.D.redo():L.hist.doRedo();
  undoEdit();assert(d.macros.some(m=>m.moduleName==='Disposable'),'undo did not restore removed module');
  redoEdit();assert(!d.macros.some(m=>m.moduleName==='Disposable'),'redo did not remove module');
  const removedFile=await save(d),removedProject=B.vba.openNative(await project(removedFile));
  assert(!removedProject.modules.some(m=>m.name==='Disposable'),'removed module still in native project');
  const imported=await loadDoc(sample);set(imported);
  const i=L.nativeMacros.projectInfo(imported),originalModule=i.modules.find(m=>m.kind==='standard');
  assert(!L.nativeMacros.moduleRemovable(imported,originalModule),'imported module marked removable');
  let refused=false;try{await L.macros.applyProject(imported,i.token,i.modules.filter(m=>m!==originalModule));}catch(e){refused=true;}
  assert(refused&&JSON.stringify(imported.macros)===i.token,'imported module removal changed project');
  if(app==='ecrivaine'){
    const first=fresh(),second=fresh(),counter='Public n As Long\nPublic Sub Count()\nn = n + 1\nMsgBox n\nMsgBox ThisDocument Is ActiveDocument\nEnd Sub';
    set(first);const previousApp=L.app;L.app={docs:[{doc:first,fileName:'First'},{doc:second,fileName:'Second'}],cur:0,fileName:'First'};
    try{
      assert(L.macros.commit('Count',counter),'Word counter A');got.length=0;await L.macros.run('Count');
      assert(got.includes('1')&&(got.includes('True')||got.includes('-1')),'Word A identity');
      set(second);L.app.cur=1;L.app.fileName='Second';await L.macros.sync();assert(L.macros.commit('Count',counter),'Word counter B');
      got.length=0;await L.macros.run('Count');assert(got.includes('1')&&(got.includes('True')||got.includes('-1')),'Word B identity');
      set(first);L.app.cur=0;L.app.fileName='First';await L.macros.sync();got.length=0;await L.macros.run('Count');
      assert(got.includes('2')&&(got.includes('True')||got.includes('-1')),'Word owner/global identity after activation');
    }finally{L.app=previousApp;}
  }
  if(app==='matheuse'){
    const beforeCount=imported.sheets.length;
    for(const op of [()=>L.ops.addSheet(imported,'Unsafe'),()=>L.ops.copySheet(imported,imported.sheets[0],1),()=>L.ops.deleteSheet(imported,imported.sheets[0])]){
      let blocked=false;try{op();}catch(e){blocked=/imported VBA project/.test(e.message);}
      assert(blocked&&imported.sheets.length===beforeCount,'imported sheet edit not safely refused');
    }
    d=fresh();set(d);
    const counter='Public n As Long\nPublic Sub Count()\nn = n + 1\nMsgBox n\nEnd Sub';
    assert(L.macros.commit('Count',counter),'counter A');
    got.length=0;await L.macros.run('Count');await L.macros.run('Count');
    const before=got.slice();
    L.app.books.push({wb:fresh(),name:'Other'});L.app.cur=1;
    await L.macros.sync();assert(L.macros.commit('Count',counter),'counter B');
    got.length=0;await L.macros.run('Count');const other=got.slice();
    L.app.cur=0;await L.macros.sync();got.length=0;await L.macros.run('Count');
    report.projectGlobals={before,other,after:got.slice()};
    const oldSession=L.vb.current().macroMaps.ir;
    assert(L.macros.commit('Count',counter.replace('n = n + 1','n = n + 2')),'counter edit');
    assert(oldSession.exec({op:'get',handle:oldSession.root.handle,member:'Creator'}).code==='released','edited project IR was not released');
    got.length=0;await L.macros.run('Count');assert(got.includes('2'),'edited project reused old globals');
    const closedSession=L.vb.current().macroMaps.ir;L.nativeMacros.invalidateProject(d,true);
    assert(closedSession.exec({op:'get',handle:closedSession.root.handle,member:'Creator'}).code==='released','closing project left stale IR handles');
    d=fresh();set(d);
    assert(L.macros.commit('SheetProbe','Public Sub SheetProbe()\nOn Error Resume Next\nMsgBox Sheet1.Name\nMsgBox Err.Number\nEnd Sub'),'sheet probe');
    const bound=[d.codeName,d.sheets[0].codeName];assert(bound.every(Boolean),'CodeNames not stored in model');
    d.undo.undo();assert(!d.codeName&&!d.sheets[0].codeName,'first macro undo left CodeNames');
    d.undo.redo();assert(JSON.stringify([d.codeName,d.sheets[0].codeName])===JSON.stringify(bound),'redo changed CodeNames');
    got.length=0;await L.macros.run('SheetProbe');const unsaved=got.slice();
    d=await loadDoc(await save(d));set(d);got.length=0;await L.macros.run('SheetProbe');
    report.codeName={unsaved,reopened:got.slice()};
  }
  console.log('VBA_AUDIT_RESULT '+JSON.stringify(report));
}
if(process.env.VBA_M7==='1'){
  const {nativeFormProject}=await import('./form-fixture.mjs');
  const zip=await L.zip.read(sample), native=nativeFormProject(B,true,true), entries=[];
  for(const item of new Set(zip.values()))entries.push({name:item.name,data:item.name===folder+'/vbaProject.bin'?native:await item.bytes()});
  d=await loadDoc(new Uint8Array(await (await L.zip.write(entries)).arrayBuffer()));set(d);
  got.length=0;L.ui.msg=async text=>{got.push(String(text));return 0;};
  await L.macros.run('Hello');
  console.log(app,'M7 native UserForm',got);
  assert(got.includes('M7_INITIALIZE')&&got.includes('Ready')&&got.includes('M7_AFTER'),'native UserForm execution incomplete');
  assert(got.filter(s=>s==='M7_QUERYCLOSE').length===2&&got.filter(s=>s==='M7_TERMINATE').length===1,'native QueryClose cancellation or Terminate incomplete');
  const after=await project(await save(d));
  assert(Buffer.from(after).equals(Buffer.from(native)),'unmodified UserForm project did not round trip exactly');
  const info=L.nativeMacros.projectInfo(d), records=structuredClone(info.modules), form=records.find(m=>m.kind==='form');
  const designAdapter=L.nativeMacros.formEditor(d,form);
  assert(designAdapter?.allowAdd&&designAdapter.fieldsFor(form.formDesign.controls[0]).includes('Caption'),'control editor not available');
  form.formDesign.controls[0].properties.Caption='Edited button';
  form.formDesign.controls[0].properties.Left=600;
  form.formDesign.controls.unshift({id:'draft-label',name:'Label1',type:'Label',properties:{Caption:'New native label',TabIndex:1},parent:null});
  assert(await L.macros.applyProject(d,info.token,records),'native control edit apply failed');
  undoProject();if(app==='ecrivaine')d=L.D.doc;else if(app==='oratrice')d=L.pres;
  assert(L.nativeMacros.projectInfo(d).modules.find(m=>m.kind==='form').formDesign.controls[0].properties.Left===144,'control edit undo failed');
  redoProject();if(app==='ecrivaine')d=L.D.doc;else if(app==='oratrice')d=L.pres;
  assert(L.nativeMacros.projectInfo(d).modules.find(m=>m.kind==='form').formDesign.controls[1].properties.Left===600,'control edit redo failed');
  const changed=await project(await save(d)), parsed=B.vba.openNative(changed).modules.find(m=>m.kind==='form');
  assert(parsed.form.controls[0].name==='Label1'&&parsed.form.controls[0].id==='site-2','native structure edit lost');
  assert(parsed.form.controls[1].properties.Caption==='Edited button','native caption edit lost');
  assert(parsed.form.controls[1].properties.Left===600,'native placement edit lost');
  d=await loadDoc(await save(d));set(d);
  assert(L.nativeMacros.projectInfo(d).modules.find(m=>m.kind==='form').formDesign.controls[1].properties.Left===600,'control edit not retained after reopen');
  console.log(app,'M7 control editor native write/reopen OK');

  const draft=L.nativeMacros.projectInfo(d), pages=L.nativeMacros.newModule(d,draft.modules,'form','PagesForm');
  pages.formDesign.controls=[
    {name:'Pages1',type:'MultiPage',properties:{Tabs:[{Key:'Basics',Caption:'Basics'},{Key:'Options',Caption:'Options'}]}},
    {name:'Select1',type:'Frame',parent:'Pages1',properties:{Caption:'Frame on tab two',TabPage:1}},
    {name:'Switch1',type:'CheckBox',parent:'Select1',properties:{Caption:'Include totals',Value:1}},
  ];
  assert(await L.macros.applyProject(d,draft.token,[...draft.modules,pages]),'nested designer draft rejected');
  const saved=await save(d);await validatePackage(saved);
  output(app+'-nested-userform.'+ext,saved);
  d=await loadDoc(saved);set(d);
  const nested=L.nativeMacros.projectInfo(d).modules.find(m=>m.moduleName==='PagesForm').formDesign.controls;
  assert(nested[0].type==='MultiPage'&&nested[1].properties.TabPage===1&&nested[2].parent==='Select1','nested designer did not round trip');
  console.log(app,'M7 MultiPage, Frame and child round trip OK');
}
if(process.env.VBA_M7==='1'&&app==='oratrice'){
  d=fresh();set(d);
  assert(L.macros.commit('ActionProbe','Public Sub ActionProbe()\nMsgBox "M7_ACTION"\nEnd Sub'),'action macro commit');
  const sl=d.slides[0], shape=L.model.newShape(d,sl,'rect',10,10,100,100);
  shape.link={macro:'ActionProbe'};sl.shapes.push(shape);
  d=await loadDoc(await save(d));set(d);
  const action=d.slides[0].shapes.find(s=>s.link?.macro==='ActionProbe');
  assert(action,'macro action lost on save/reopen');
  let prompts=0;
  L.ui.msg=async (text,opts)=>{got.push(String(text));if(String(text).startsWith('Run code from')){prompts++;if(opts?.checkbox)opts.checkbox.onChange(true);}return 0;};
  got.length=0;await L.macros.run('ActionProbe');await L.macros.run('ActionProbe');
  assert(prompts===1,'explicit saved-run consent not remembered');
  got.length=0;await L.nativeMacros.runAction(d,()=>d,action.link.macro);
  assert(prompts===2&&got.includes('M7_ACTION'),'action bypassed authorization or did not execute');
  L.ui.msg=async(text)=>{got.push(String(text));return 1;};got.length=0;
  await L.nativeMacros.runAction(d,()=>d,action.link.macro);
  assert(!got.includes('M7_ACTION'),'cancelled action ran');
  let refused=false;try{await L.nativeMacros.runAction(d,()=>d,'other.pptm!ActionProbe');}catch{refused=true;}
  assert(refused,'external macro action accepted');
  console.log('M7 action roundtrip and explicit authorization OK');
}
if(process.env.VBA_LEVERAGE==='1'&&app==='ecrivaine'){
  d=fresh();set(d);
  const dir=new URL('../../examples/vb/leverage_loss/',import.meta.url);
  const files=fs.readdirSync(dir).map(name=>({name,bytes:fs.readFileSync(new URL(name,dir))}));
  const info=L.nativeMacros.projectInfo(d);
  const records=await L.nativeMacros.importFormProject(d,info.modules,files);
  assert(records.some(m=>m.kind==='form'&&m.formDesign.controls.length===10),'sample form not imported');
  assert(await L.macros.applyProject(d,info.token,records),'sample project apply');
  const bytes=await save(d);output('leverage-loss.docm',bytes);
  const p=B.vba.openNative(await project(bytes));
  assert(p.modules.some(m=>m.kind==='form'&&m.form?.controls.length===10),'native form storage absent');
  assert(p.cfb.stream('leverage_loss/\x03VBFrame'),'designer frame absent');
  assert(/txtDeclinePct_KeyPress\(ByVal KeyAscii As MSForms\.ReturnInteger\)/i.test(p.modules.find(m=>m.name==='leverage_loss').source),'Office KeyPress signature missing');
  assert(p.cfb.stream('leverage_loss/\x01CompObj'),'designer CompObj absent');
  assert(p.references.some(r=>r.id===0x33&&r.text.includes('0D452EE1-E08F-101A-852E-02608C4D0BB4')),'original MSForms typelib reference absent');
  await validatePackage(bytes);
  d=await loadDoc(bytes);set(d);
  got.length=0;L.ui.msg=async text=>{got.push(String(text));return 0;};
  const running=L.macros.run('ShowLeverageLoss');
  let machine,instance;
  for(let i=0;i<200;i++){
    machine=L.vb.current()?.macroMachine;instance=machine?.instances.get('leverage_loss');
    if(instance?.formObject?.shown)break;
    await new Promise(r=>setTimeout(r,10));
  }
  try{
    assert(instance?.formObject?.shown,'sample UserForm did not show');
    await machine.dispatch(instance,'cmdCalculate_Click',[]);
    assert(instance.formObject.controlMap.get('lbllostvalue').Caption==='2.2','sample calculate result mismatch: '+instance.formObject.controlMap.get('lbllostvalue').Caption);
    instance.formObject.controlMap.get('lbllostvalue').Caption='--';
    await machine.dispatch(instance,'txtDeclinePct_KeyPress',[13]);
    assert(instance.formObject.controlMap.get('lbllostvalue').Caption==='2.2','native KeyPress adaptation failed');
    await machine.dispatch(instance,'cmdInsertWord_Click',[]);
    console.log('leverage messages',got);
    assert(L.D.doc.main.blocks.some(b=>b.t==='tbl'),'sample table not inserted');
  }finally{instance?.formObject?.Hide();machine?.stop();await running;}
  const withTable=await save(d);output('leverage-loss-result.docm',withTable);
  assert((await loadDoc(withTable)).main.blocks.some(b=>b.t==='tbl'),'result table lost on save');
  console.log('leverage sample native save/reopen and run OK');
  // Add a new designer to the actual Office-authored Word fixture too.
  d=await loadDoc(sample);set(d);
  const old=L.nativeMacros.projectInfo(d), added=L.nativeMacros.newModule(d,old.modules,'form');
  assert(L.nativeMacros.formEditor(d,added)?.allowStructure,'new form editor disabled');
  assert(await L.macros.applyProject(d,old.token,[...old.modules,added]),'add UserForm to native project failed');
  const addedBytes=await save(d);output('word-added-userform.docm',addedBytes);
  const next=B.vba.openNative(await project(addedBytes));
  assert(next.modules.some(m=>m.name===added.moduleName&&m.form?.controls.length===0),'new native blank form lost');
  assert(next.projectText.includes('Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}'),'new form designer package missing');
  for(const m of B.vba.openNative(original).modules)assert(Buffer.from(m.sourceBytes).equals(Buffer.from(next.modules.find(n=>n.name===m.name).sourceBytes)),'previous module source changed on designer insertion');
  d=await loadDoc(addedBytes);set(d);
  const savedForm=L.nativeMacros.projectInfo(d).modules.find(m=>m.moduleName===added.moduleName);
  assert(L.nativeMacros.formEditor(d,savedForm),'saved form editor disabled');
  console.log('new UserForm added to Office-authored Word project OK');
  // The Shapes > Controls commands use the same real native Word field
  // operation. Check the writer and reader, not merely on-screen labels.
  d=fresh();set(d);const para=d.main.blocks[0];
  L.D.tx('Insert form controls',()=>{
    let pos=L.D.pos(para,0);
    for(const type of ['text','checkbox','dropdown'])pos=L.O.insertFormField(pos,type);
  });
  d=await loadDoc(await save(d));set(d);
  const fields=L.D.fields(d).map(x=>x.it.ff).filter(Boolean);
  assert(fields.length===3&&fields.map(f=>f.type).sort().join(',')==='checkbox,dropdown,text','native Word form control insertion lost');
  assert(fields.find(f=>f.type==='dropdown').entries.join(',')==='Item 1,Item 2','dropdown entries lost');
  console.log('native Word control insertion roundtrip OK');

}
L.vb.current()?.close();
