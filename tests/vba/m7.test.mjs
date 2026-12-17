import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {spawnSync} from 'node:child_process';
import {load} from '../../tools/legacy/load.mjs';
import {formStreams,nativeFormProject} from './form-fixture.mjs';
import * as engine from '../../tools/vb6/engine-entry.mjs';

const B=load();
globalThis.VB6Engine=engine;
await import('../../public/common/macros.js');
await import('../../public/common/vb-forms.js');
const {nativeMacros:M}=L;
test('Never ask again is explicit, owner and source scoped, not inherited by actions/drafts',async()=>{
  const doc={macros:[{kind:'standard',moduleName:'Module1',source:'Public Sub Hello()\nEnd Sub'}]};
  let current=doc, prompts=0, answer=0;
  L.ui={msg:async(_,options)=>{prompts++;options.checkbox?.onChange(true);return answer;}};
  assert.equal(await M.authorize(doc,()=>current,true),true);
  assert.equal(await M.authorize(doc,()=>current,true),true);
  assert.equal(prompts,1);
  assert.equal(await M.authorize(doc,()=>current,false),true);
  assert.equal(prompts,2);
  current={macros:structuredClone(doc.macros)};answer=1;
  assert.equal(await M.authorize(current,()=>current,true),false);
  assert.equal(await M.authorize(current,()=>current,true),false);
  current=doc;doc.macros[0].source+='\n\'changed';
  assert.equal(await M.authorize(doc,()=>current,true),false);
  answer=0;assert.equal(await M.authorize(doc,()=>current,true),true);
  M.invalidateProject(doc,true);
  assert.equal(await M.authorize(doc,()=>current,true),true);
  assert.equal(prompts,7);
});

test('pinned VB6 classic project imports, compiles and round trips through Melina project I/O',async()=>{
  const dir=new URL('../../third_party/VB6/examples/classic/',import.meta.url);
  const files=fs.readdirSync(dir).map(name=>({name,bytes:fs.readFileSync(new URL(name,dir))}));
  const imported=await VO.vbForms.importProject(engine,files);
  const project=imported.project||imported;
  assert.ok(project.modules.some(m=>m.kind==='form'));
  assert.ok(project.modules.some(m=>m.kind==='module'));
  assert.equal(engine.compileProject(project).valid,true);
  const zipped=engine.writeZip(engine.sourceFiles(project));
  const reopened=await VO.vbForms.importProject(engine,[{name:'project.zip',bytes:zipped}]);
  const next=reopened.project||reopened;
  assert.deepEqual(next.modules.map(m=>m.name).sort(),project.modules.map(m=>m.name).sort());
  assert.equal(engine.compileProject(next).valid,true);
});

test('MSForms form storage decodes streamed button and refuses truncation',()=>{
  const {f,object}=formStreams();
  const form=B.vba.readForm(f,object,'UserForm1');
  assert.equal(form.properties.Caption,'Test');
  assert.equal(form.properties.ClientWidth,2880);
  assert.deepEqual(form.unsupported,[]);
  assert.equal(form.controls[0].name,'Button1');
  assert.equal(form.controls[0].properties.Caption,'OK');
  assert.equal(form.controls[0].properties.Left,144);
  assert.throws(()=>B.vba.readForm(f,object.subarray(1),'UserForm1'),/Truncated object stream/);
});

test('synthetic native BaseClass storage remains byte-identical on source edit',()=>{
  const V=B.vba, bytes=nativeFormProject(B), p=V.openNative(bytes);
  const form=p.modules.find(m=>m.name==='UserForm1');
  assert.equal(form.kind,'form');
  assert.equal(form.form.controls[0].name,'Button1');
  const edited=V.openNative(V.writeNative(p,{Module1:p.modules[0].source.replace('M7_AFTER','edited')}));
  for(const path of ['UserForm1/f','UserForm1/o'])assert.deepEqual(edited.cfb.stream(path),p.cfb.stream(path));
});

test('native control editor writes geometry and variable-length Unicode captions to f/o records',()=>{
  const V=B.vba,p=V.openNative(nativeFormProject(B)),m=p.modules.find(x=>x.name==='UserForm1');
  const form=structuredClone(m.form),c=form.controls[0];
  form.properties.Caption='New UserForm caption';
  form.properties.ClientWidth=3600;
  c.properties.Caption='Longer caption – ✓';
  c.properties.Left=300;c.properties.Top=450;c.properties.Width=1700;c.properties.Height=500;
  const bytes=V.writeNative(p,{},[],{UserForm1:form}),next=V.openNative(bytes);
  assert.deepEqual(next.modules.find(x=>x.name==='UserForm1').form,form);
  assert.notDeepEqual(next.cfb.stream('UserForm1/f'),p.cfb.stream('UserForm1/f'));
  assert.notDeepEqual(next.cfb.stream('UserForm1/o'),p.cfb.stream('UserForm1/o'));
  assert.equal(next.modules[0].source,p.modules[0].source);
  const invalid=structuredClone(form);invalid.controls[0].name='Renamed';
  assert.throws(()=>V.writeNative(p,{},[],{UserForm1:invalid}),/identity/);
});

test('native draft UserForms write the supported checkbox, option and list control classes',()=>{
  const V=B.vba, variants={
    CheckBox:{Caption:'Included',Value:2},
    OptionButton:{Caption:'First',Value:1},
    ComboBox:{Text:'Initial',Style:2},
    ListBox:{Text:''},
  };
  const controls=Object.entries(variants).map(([type,properties])=>({name:type+'1',type,properties}));
  const {f,o}=V.writeForm({name:'Options',type:'Form',properties:{Caption:'Options'},controls});
  const result=V.readForm(f,o,'Options');
  assert.deepEqual(result.unsupported,[]);
  assert.deepEqual(result.controls.map(c=>c.type),Object.keys(variants));
  for(const c of result.controls)for(const [key,value] of Object.entries(variants[c.type]))assert.equal(c.properties[key],value);
  controls[2].properties.List=['A','B'];
  assert.throws(()=>V.writeForm({name:'Options',type:'Form',properties:{},controls}),/Unsupported list/);
});

test('embedded MSForms properties can be edited in a CLSID-prefixed binary stream',()=>{
  const V=B.vba,K=L.opc,ns='http://schemas.microsoft.com/office/2006/activeX';
  const clsid='8BD21D40-EC42-11CE-9E0D-00AA006002F3';
  const prefix=Buffer.from('401dd28b42ecce119e0d00aa006002f3','hex');
  const {o}=V.writeForm({name:'Sample',type:'Form',properties:{},controls:[{type:'CheckBox',name:'Check1',properties:{Caption:'Original',Value:1}}]});
  const node=K.parse(`<ax:ocx xmlns:ax="${ns}" xmlns:r="${K.NS.rel}" ax:classid="{${clsid}}" ax:persistence="persistStreamInit" r:id="rId1"/>`);
  let payload=Buffer.concat([prefix,o]);
  const pkg={xml:()=>node,bytes:()=>payload,rels:owner=>owner==='sheet.xml'?
    [{id:'rId7',type:K.NS.rel+'/control',part:'ax.xml'}]:[{id:'rId1',type:'http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary',part:'ax.bin'}]};
  assert.equal(V.readEmbeddedControl(pkg,'sheet.xml','rId7','Check1').properties.Value,1);
  const next=V.patchEmbeddedControl(pkg,'sheet.xml','rId7','Check1',{Caption:'Updated ✓',Value:0});
  assert.equal(next.part,'ax.bin');
  payload=next.bytes;
  assert.deepEqual(Buffer.from(payload.subarray(0,16)),prefix);
  const check=V.readEmbeddedControl(pkg,'sheet.xml','rId7','Check1');
  assert.equal(check.properties.Caption,'Updated ✓');
  assert.equal(check.properties.Value,0);
});

for(const app of ['ecrivaine','matheuse','oratrice'])test(app+': native UserForm project run and preservation',()=>{
  const r=spawnSync(process.execPath,[new URL('./host-runner.mjs',import.meta.url).pathname,app],{encoding:'utf8',timeout:60000,env:{...process.env,VBA_M7:'1',VBA_EXPORT:'0'}});
  assert.equal(r.status,0,r.stdout+r.stderr);
  assert.match(r.stdout,/M7 native UserForm/);
  if(app==='oratrice')assert.match(r.stdout,/M7 action roundtrip and explicit authorization OK/);
});

test('leverage_loss imports to Word native VBA, calculates and inserts a table, and Word controls roundtrip',()=>{
  const r=spawnSync(process.execPath,[new URL('./host-runner.mjs',import.meta.url).pathname,'ecrivaine'],{encoding:'utf8',timeout:60000,env:{...process.env,VBA_LEVERAGE:'1',VBA_EXPORT:'0'}});
  assert.equal(r.status,0,r.stdout+r.stderr);
  assert.match(r.stdout,/leverage sample native save\/reopen and run OK/);
  assert.match(r.stdout,/native Word control insertion roundtrip OK/);
  assert.match(r.stdout,/new UserForm added to Office-authored Word project OK/);
});
