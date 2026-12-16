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
  ecrivaine:['common/presets','common/geometry','common/numfmt','common/charts','common/chart-read','common/chart-draw','common/dml','dmodel','ops','common/omml','preserve','preserve-drawing','docx-read','docx-write','fields','bibliography-gbt7714','bibliography-data','bibliography','bibliography-format','dom','dom-ir'],
  oratrice:['common/presets','common/geometry','model','render','common/omml','common/numfmt','common/charts','common/chart-read','common/chart-draw','common/smartart','diagram','smartart-io','preserve','comments','frames','designs','properties','pptx-read','pptx-write','textedit','dom','dom-ir'],
  matheuse:[]
}[app];
if(app==='matheuse'){ req('../../tests/matheuse/load.js'); await req('../../tests/matheuse/vb-boot.js').boot();}
else {L.ui={cmd:()=>{}};for(const f of files) f.startsWith('common/')?common(f.slice(7)):local(f);const {buildEngine}=await import('../../tools/vb6/build-engine.mjs');const vm=await import('node:vm');vm.runInThisContext(fs.readFileSync(buildEngine(),'utf8'));common('vb-forms');local('vb-host');}
local('macros');
const outDir=new URL('../../tmp/native-vba-manual/',import.meta.url);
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
L.vb.current()?.close();
