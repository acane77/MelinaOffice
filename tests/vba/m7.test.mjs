import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {spawnSync} from 'node:child_process';
import {load} from '../../tools/legacy/load.mjs';
import {formStreams,nativeFormProject,nestedFormStorage} from './form-fixture.mjs';
import * as engine from '../../tools/vb6/engine-entry.mjs';

const B=load();
globalThis.VB6Engine=engine;
await import('../../public/common/macros.js');
await import('../../public/common/vb-forms.js');
const {nativeMacros:M}=L;
test('document trust is opt-in, owner and source scoped, revocable and not prompted',async()=>{
  const doc={macros:[{kind:'standard',moduleName:'Module1',source:'Public Sub Hello()\nEnd Sub'}]};
  let current=doc, prompts=0;
  L.ui={msg:async()=>{prompts++;return 0;}};
  assert.equal(await M.authorize(doc,()=>current),false);
  M.setTrusted(doc,true);
  assert.equal(await M.authorize(doc,()=>current),true);
  assert.equal(await M.authorize(doc,()=>current,false),true);
  current={macros:structuredClone(doc.macros)};
  assert.equal(await M.authorize(current,()=>current),false);
  assert.equal(await M.authorize(doc,()=>current),false);
  current=doc;
  doc.macros[0].source+="\n'changed";
  assert.equal(await M.authorize(doc,()=>current),false);
  M.setTrusted(doc,true);
  M.setTrusted(doc,false);
  assert.equal(await M.authorize(doc,()=>current),false);
  assert.equal(prompts,0);
});


test('Security checkbox applies only on OK to the unchanged active document',()=>{
  const a={macros:[{kind:'standard',moduleName:'Main',source:'Sub Go()\nEnd Sub'}]},b={macros:structuredClone(a.macros)};
  let current=a;
  const oldUi=L.ui,oldMacros=L.macros,oldH=L.h;
  L.macros={projectDocument:()=>current};
  L.h=()=>({});
  L.ui={check:(_,checked)=>({input:{checked}}),group:(_,check)=>check};
  try{
    let field=M.securityField(a);
    assert.equal(field.el.input.checked,false);
    field.el.input.checked=true;
    assert.equal(M.isTrusted(a),false); // Cancel never calls apply.
    current=b;field.apply();
    assert.equal(M.isTrusted(a),false);
    current=a;a.macros[0].source+="\n' changed";
    field.apply();assert.equal(M.isTrusted(a),false);
    field=M.securityField(a);field.el.input.checked=true;field.apply();
    assert.equal(M.isTrusted(a),true);assert.equal(M.isTrusted(b),false);
    field=M.securityField(a);assert.equal(field.el.input.checked,true);
    field.el.input.checked=false;field.apply();assert.equal(M.isTrusted(a),false);
  }finally{L.ui=oldUi;L.macros=oldMacros;L.h=oldH;}
});

test('renaming a native control rewrites its own event source and rejects ambiguous project references',()=>{
  const prior=L.dom,placement={},control={name:'CheckBox1'},source='Attribute VB_Name = "Sheet1"\r\nPrivate Sub CheckBox1_Click()\r\n  MsgBox CheckBox1.Value & "CheckBox1"\r\nEnd Sub';
  const d={macros:[{kind:'document',moduleName:'Sheet1',source}]};
  L.dom={projectObjects:()=>[{name:'Sheet1',placement}],projectControls:()=>[{name:'CheckBox1'},{name:'CheckBox2'}]};
  try{
    const records=M.renameEmbeddedControl(d,placement,control,'AcceptTerms');
    assert.match(records[0].source,/Sub AcceptTerms_Click\(\)/);
    assert.match(records[0].source,/AcceptTerms\.Value & "CheckBox1"/);
    assert.equal(d.macros[0].source,source);
    assert.throws(()=>M.renameEmbeddedControl(d,placement,control,'CheckBox2'),/already exists/);
    d.macros.push({kind:'standard',moduleName:'Module1',source:'Sub Other()\r\n  MsgBox CheckBox1.Value\r\nEnd Sub'});
    assert.throws(()=>M.renameEmbeddedControl(d,placement,control,'AcceptTerms'),/cannot be safely renamed/);
  }finally{L.dom=prior;}
});

test('renaming UserForm controls rewrites scoped event source and refuses ambiguous external references',()=>{
  const control={id:'site-1',name:'Button1'},module={kind:'form',moduleName:'UserForm1',formDesign:{controls:[control]},source:'Private Sub Button1_Click()\r\nButton1.Caption = "Button1"\r\nEnd Sub'};
  const design={controls:[{...control,name:'ConfirmButton'}]};
  assert.equal(M.renameUserFormSource([module],module,design),'Private Sub ConfirmButton_Click()\r\nConfirmButton.Caption = "Button1"\r\nEnd Sub');
  assert.throws(()=>M.renameUserFormSource([module,{kind:'standard',source:'Sub Main()\r\nUserForm1.Button1.Caption = "New"\r\nEnd Sub'}],module,design),/cannot be safely renamed/);
  assert.match(module.source,/Button1_Click/);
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

test('VB6 FRX raster resources survive source export and conversion to a native Image record',async()=>{
  const picture=Buffer.from('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7','base64');
  const frx=Buffer.alloc(12+picture.length);
  frx.writeUInt32LE(picture.length+8,0);frx.writeUInt32LE(0x746c,4);frx.writeUInt32LE(picture.length,8);picture.copy(frx,12);
  const source=[
    'VERSION 5.00','Begin VB.Form ImageForm','   Caption = "Resource test"',
    '   ClientHeight = 2500','   ClientWidth = 3800','   Begin VB.Image IconPreview',
    '      Height = 360','      Left = 120','      Picture = "ImageForm.frx":0000',
    '      Top = 120','      Width = 360','   End','End','Attribute VB_Name = "ImageForm"','',
  ].join('\r\n');
  const files=[
    {name:'Images.vbp',text:'Type=Exe\r\nForm=ImageForm.frm\r\nStartup="ImageForm"\r\n'},
    {name:'ImageForm.frm',text:source},{name:'ImageForm.frx',bytes:frx},
  ];
  const {project,diagnostics}=await VO.vbForms.importProject(engine,files);
  assert.deepEqual(diagnostics,[]);
  const expected='data:image/gif;base64,'+picture.toString('base64');
  assert.equal(project.modules[0].form.controls[0].properties.Picture,expected);
  assert.deepEqual(Buffer.from(engine.sourceFiles(project)['ImageForm.frx']),frx);
  const design=B.vba.writeForm(project.modules[0].form).design;
  assert.equal(design.controls[0].properties.Picture,expected);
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
  assert.throws(()=>V.writeNative(p,{},[],{UserForm1:invalid}),/Invalid control name/);
});

test('native UserForm font edits resize only the stored text properties record',()=>{
  const V=B.vba,name='FontForm',key='{12345678-1234-4234-8234-123456789ABC}';
  const original=V.openNative(V.createNative([{name,kind:'form',source:'',form:{name,type:'Form',properties:{FontName:'Tahoma',FontSize:10},controls:[
    {name:'FirstLabel',type:'Label',properties:{Caption:'First',FontName:'Arial',FontSize:9}},
    {name:'SecondLabel',type:'Label',properties:{Caption:'Second',FontName:'Tahoma',FontSize:8.25}},
  ]}}],key));
  const design=structuredClone(original.modules[0].form),first=design.controls[0];
  Object.assign(design.properties,{FontName:'Times New Roman',FontSize:12,FontItalic:-1});
  Object.assign(first.properties,{FontName:'Arial Unicode MS',FontSize:14,FontBold:-1,FontUnderline:-1});
  const reopened=V.openNative(V.writeNative(original,{},[],{[name]:design}));
  assert.deepEqual(reopened.modules[0].form,design);
  assert.deepEqual(reopened.modules[0].form.controls[1],original.modules[0].form.controls[1]);
});

test('native stored styles, option groups, ranges and site strings survive creation and imported edits',()=>{
  const V=B.vba,name='PropertiesForm',original=V.writeForm({name,type:'Form',properties:{BackColor:0x445566},controls:[
    {name:'Choice',type:'OptionButton',properties:{Caption:'One',GroupName:'FirstGroup',Tag:'Initial tag',ToolTipText:'Initial tip',Enabled:0,BackColor:0x112233,Visible:-1}},
    {name:'Entry',type:'TextBox',properties:{Text:'Hello',MaxLength:30,PasswordChar:'*',Locked:-1,ForeColor:0x102030}},
    {name:'Scroll',type:'ScrollBar',properties:{Min:1,Max:100,Value:10,SmallChange:2,LargeChange:5}},
  ]});
  const design=structuredClone(original.design),[choice,entry,scroll]=design.controls;
  assert.equal(design.properties.BackColor,0x445566);
  assert.equal(choice.properties.GroupName,'FirstGroup');assert.equal(choice.properties.Enabled,0);assert.equal(choice.properties.BackColor,0x112233);
  assert.equal(entry.properties.MaxLength,30);assert.equal(entry.properties.Locked,-1);assert.equal(entry.properties.PasswordChar,'*');
  Object.assign(choice.properties,{GroupName:'SecondGroup',Tag:'Longer native tag',ToolTipText:'Revised tip',Enabled:-1,Visible:0,BackColor:0x334455});
  Object.assign(entry.properties,{MaxLength:40,PasswordChar:'#',Locked:0,ForeColor:0x203040});
  Object.assign(scroll.properties,{Min:20,Max:120,Value:40,SmallChange:4,LargeChange:10});
  design.properties.BackColor=0x556677;
  const edited=V.patchForm(original.f,original.o,name,design);
  assert.deepEqual(edited.design,design);
});

test('native draft UserForms write choice, list, toggle and range control classes',()=>{
  const V=B.vba, variants={
    CheckBox:{Caption:'Included',Value:2},
    OptionButton:{Caption:'First',Value:1},
    ComboBox:{Text:'Initial',Style:2},
    ListBox:{Text:''},
    ToggleButton:{Caption:'Toggle',Value:1},
    SpinButton:{Min:-5,Max:5,Value:-2,SmallChange:2,Orientation:0},
    ScrollBar:{Min:1,Max:40,Value:20,SmallChange:1,LargeChange:4,Orientation:1},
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

test('reordering native sites preserves unchanged object records and the native ID counter',()=>{
  const V=B.vba, controls=['First','Middle','Last'].map(name=>({name,type:'Label',properties:{Caption:name}}));
  const original=V.writeForm({name:'Layout',type:'Form',properties:{},controls});
  const [first,,last]=original.design.controls;
  const design={...original.design,controls:[last,first]};
  const tail=Uint8Array.of(1,2,3,4), f=Buffer.concat([original.f,tail]);
  const moved=V.patchForm(f,original.o,'Layout',design);
  assert.deepEqual(moved.design,design);
  assert.deepEqual(moved.f.slice(-tail.length),tail);
  assert.deepEqual(moved.o,V.writeForm(design).o);
  const draft={id:'draft-new',name:'NewLabel',type:'Label',properties:{Caption:'Fresh',TabIndex:4},parent:null};
  const added=V.patchForm(moved.f,moved.o,'Layout',{...design,controls:[...design.controls,draft]});
  assert.equal(added.design.controls[2].id,'site-4');
  assert.equal(added.design.controls[2].properties.TabIndex,4);
  assert.deepEqual(V.patchForm(moved.f,moved.o,'Layout',added.design).f,added.f);
  const {f:withoutCounter,object}=formStreams();
  const without=V.readForm(withoutCounter,object,'Counterless');
  assert.equal(V.canAddFormControls(withoutCounter,object,'Counterless'),false);
  assert.throws(()=>V.patchForm(withoutCounter,object,'Counterless',{...without,controls:[...without.controls,draft]}),/ID counter/);
});

test('native Image pictures use StdPicture records and retain neighboring control bytes',async()=>{
  const V=B.vba;
  const pixel='R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
  const other='R0lGODlhAQABAIAAAP8AAAAAAAAAACH5BAAAAAAALAAAAAABAAEAAAICRAEAOw==';
  const picture=await V.formPicture(new Blob([Buffer.from(pixel,'base64')]));
  const original=V.writeForm({name:'PictureForm',type:'Form',properties:{Picture:picture},controls:[
    {name:'Picture1',type:'Image',properties:{Picture:picture}},
    {name:'Label1',type:'Label',properties:{Caption:'After picture'}},
  ]});
  assert.equal(original.design.controls[0].properties.Picture,picture);
  const design=structuredClone(original.design);
  design.controls[0].properties.Picture='data:image/gif;base64,'+other;
  design.properties.Picture=design.controls[0].properties.Picture;
  const edited=V.patchForm(original.f,original.o,'PictureForm',design);
  assert.deepEqual(edited.design,design);
  const label=V.writeForm({...design,controls:[design.controls[1]]}).o;
  assert.deepEqual(edited.o.slice(-label.length),label);
  design.controls[0].properties.Picture='data:image/png;base64,'+other;
  assert.throws(()=>V.patchForm(original.f,original.o,'PictureForm',design),/image format/);
});

test('native MultiPage binds page content by storage ID and x-stream order',()=>{
  const V=B.vba,cfb=nestedFormStorage(V);
  const design=V.readFormStorage(cfb,'Nested','Nested');
  assert.deepEqual(design.unsupported,[]);
  assert.deepEqual(design.controls.map(c=>[c.name,c.parent,c.properties.TabPage]),[
    ['Frame1',null,undefined],['InFrame','Frame1',undefined],['Pages',null,undefined],
    ['InSecond','Pages',0],['InFirst','Pages',1],
  ]);
  const tabs=design.controls[2].properties.Tabs;
  assert.deepEqual(tabs.map(t=>[t.Key,t.Caption]),[['SecondPage','First'],['FirstPage','Second']]);
  const damaged=V.readFormStorage({stream:path=>path.endsWith('/x')?cfb.stream(path).subarray(0,-1):cfb.stream(path)},'Nested','Nested');
  assert.deepEqual(damaged.controls.map(c=>c.name),['Frame1','InFrame']);
  assert.match(damaged.unsupported[0].reason,/Truncated/);
});

test('new native TabStrip stores ordered Unicode captions, names and tab flags',()=>{
  const V=B.vba, tabs=[
    {Caption:'Résumé',Key:'Summary',ToolTipText:'Page 1',Tag:'a',Accelerator:'R',Enabled:-1,Visible:-1},
    {Caption:'状態',Key:'Status',ToolTipText:'Page 2',Tag:'b',Accelerator:'S',Enabled:0,Visible:-1},
  ];
  const {f,o}=V.writeForm({name:'TabForm',type:'Form',controls:[{type:'TabStrip',name:'Tabs1',properties:{Tabs:tabs,Tab:1}}]});
  const roundtrip=V.readForm(f,o,'TabForm');
  assert.equal(roundtrip.controls[0].properties.Tab,1);
  assert.deepEqual(roundtrip.controls[0].properties.Tabs,tabs);
});

test('imported TabStrip can add, remove and reorder tabs without changing surrounding control data',()=>{
  const V=B.vba,name='TabForm',original=V.writeForm({name,type:'Form',controls:[
    {type:'TabStrip',name:'Tabs1',properties:{Tabs:[{Caption:'First',Key:'First'},{Caption:'Second',Key:'Second',Tag:'retained'}],Tab:1}},
    {type:'Label',name:'Label1',properties:{Caption:'Unchanged'}},
  ]});
  const design=structuredClone(original.design),tabs=design.controls[0].properties.Tabs;
  tabs.reverse();tabs[0].Caption='Revised';tabs.splice(1,1,{Caption:'New',Key:'Third',ToolTipText:'',Tag:'',Accelerator:'',Enabled:-1,Visible:-1});
  design.controls[0].properties.Tab=0;
  const edited=V.patchForm(original.f,original.o,name,design);
  assert.deepEqual(edited.design,design);
  design.controls[0].properties.Tabs.push({Caption:'Additional',Key:'Fourth',ToolTipText:'Tip',Tag:'',Accelerator:'',Enabled:-1,Visible:0});
  const expanded=V.patchForm(edited.f,edited.o,name,design);
  assert.deepEqual(expanded.design,design);
  assert.deepEqual(expanded.design.controls[1],original.design.controls[1]);
});

test('imported MultiPage edits retain storage IDs and untouched object streams',()=>{
  const V=B.vba,cfb=nestedFormStorage(V),design=V.readFormStorage(cfb,'Nested','Nested');
  const [frame,child,pages,first,second]=design.controls;
  child.properties.Caption='Longer caption';
  pages.properties.Tabs.reverse();
  pages.properties.Tabs[0].Caption='Revised page';
  first.properties.TabPage=1;second.properties.TabPage=0;
  const saved=V.patchFormStorage(cfb,'Nested',design);
  assert.equal(saved.design.controls.find(c=>c.id===child.id).properties.Caption,'Longer caption');
  assert.equal(saved.design.controls.find(c=>c.id===pages.id).properties.Tabs[0].Caption,'Revised page');
  assert.deepEqual(saved.design.controls.filter(c=>c.parent===pages.name).map(c=>c.id),[second.id,first.id]);
  assert.ok(![...saved.streams.keys()].some(path=>path.split('/').length>3));
  assert.equal(saved.design.controls[0].id,frame.id);
});

test('renaming imported nested controls changes site names without reallocating storage or object records',()=>{
  const V=B.vba,cfb=nestedFormStorage(V),design=V.readFormStorage(cfb,'Nested','Nested');
  const [frame,child,pages,first,second]=design.controls;
  const rename=(control,name)=>{
    for(const c of design.controls)if(c.parent===control.name)c.parent=name;
    if(control===pages)control.properties.Caption=name;
    control.name=control.properties.Name=name;
  };
  rename(frame,'LongerPanelName');rename(child,'EditedChild');rename(pages,'OptionsPages');
  const saved=V.patchFormStorage(cfb,'Nested',design);
  assert.deepEqual(saved.design,design);
  assert.equal(saved.design.controls.find(c=>c.id===first.id).parent,'OptionsPages');
  assert.equal(saved.design.controls.find(c=>c.id===second.id).parent,'OptionsPages');
  for(const [path,bytes] of saved.streams)if(!path.endsWith('/f'))assert.deepEqual(bytes,cfb.stream(path),path);
  const flat=V.writeForm({name:'Flat',type:'Form',properties:{},controls:[{name:'Button1',type:'CommandButton',properties:{Caption:'OK'}}]});
  flat.design.controls[0].name=flat.design.controls[0].properties.Name='LongerButtonName';
  const patched=V.patchForm(flat.f,flat.o,'Flat',flat.design);
  assert.deepEqual(patched.design,flat.design);assert.deepEqual(patched.o,flat.o);
});

test('imported MultiPage creates and removes page substorages without reusing IDs',()=>{
  const V=B.vba,name='WithPages';
  const bytes=V.createNative([{name,kind:'form',source:'',form:{name,type:'Form',controls:[
    {name:'Pages',type:'MultiPage',properties:{Tabs:[{Key:'Old1',Caption:'One'},{Key:'Old2',Caption:'Two'}]}},
    {name:'Label1',type:'Label',parent:'Pages',properties:{TabPage:0,Caption:'Retained'}},
    {name:'Label2',type:'Label',parent:'Pages',properties:{TabPage:1}},
  ]}}],'{12345678-1234-4234-8234-123456789ABC}');
  const project=V.openNative(bytes),design=structuredClone(project.modules[0].form);
  const [pages,first,second]=design.controls;
  const oldPath=name+'/'+second.id.split('/').slice(0,-1).map(id=>'i'+id.slice(5).padStart(2,'0')).join('/');
  pages.properties.Tabs.splice(1,1,{Key:'NewPage',Caption:'Three'});
  design.controls=design.controls.filter(c=>c!==second);
  design.controls.push({id:'draft-new',name:'NewLabel',type:'Label',parent:pages.name,nativeParentId:pages.id,properties:{Caption:'New',TabPage:1}});
  const written=V.writeNative(project,{},[],{[name]:design}),next=V.openNative(written);
  const result=next.modules[0].form;
  assert.deepEqual(result.controls[0].properties.Tabs.map(tab=>tab.Key),['Old1','NewPage']);
  assert.equal(result.controls[1].id,first.id);
  assert.equal(result.controls[2].name,'NewLabel');
  assert.notEqual(result.controls[2].id,second.id);
  assert.ok(!next.cfb.entries.some(e=>e.path===oldPath||e.path.startsWith(oldPath+'/')));
  assert.ok(next.cfb.entries.some(e=>e.path.endsWith('/\x01CompObj')&&e.path.includes('i')));
});

test('imported UserForm adds and removes complete nested control storage trees',()=>{
  const V=B.vba,name='ImportedForm';
  const bytes=V.createNative([{name,kind:'form',source:'',form:{name,type:'Form',controls:[
    {name:'OldFrame',type:'Frame',properties:{}},
    {name:'OldLabel',type:'Label',parent:'OldFrame',properties:{}},
    {name:'KeepButton',type:'CommandButton',properties:{Caption:'Keep me'}},
  ]}}],'{12345678-1234-4234-8234-123456789ABC}');
  const project=V.openNative(bytes),design=structuredClone(project.modules[0].form);
  const old=design.controls[0],kept=design.controls[2];
  design.controls=[kept,
    {id:'draft-pages',name:'NewPages',type:'MultiPage',parent:null,properties:{Tabs:[{Key:'PageOne',Caption:'One'}]}},
    {id:'draft-frame',name:'NewFrame',type:'Frame',parent:'NewPages',properties:{TabPage:0,Caption:'Nested'}},
    {id:'draft-check',name:'NewCheck',type:'CheckBox',parent:'NewFrame',properties:{Caption:'Check'}},
  ];
  const validated=V.patchFormStorage(project.cfb,name,design).design;
  const edited=V.openNative(V.writeNative(project,{},[],{[name]:validated}));
  assert.deepEqual(edited.modules[0].form,validated);
  assert.equal(validated.controls[0].id,kept.id);
  assert.deepEqual(validated.controls.map(c=>c.name),['KeepButton','NewPages','NewFrame','NewCheck']);
  assert.ok(!edited.cfb.entries.some(e=>e.path.startsWith(name+'/i'+old.id.slice(5).padStart(2,'0')+'/')));
});

test('a new native UserForm writes Frame storage and retains children on project reopen',()=>{
  const V=B.vba, design={name:'WithFrame',type:'Form',properties:{Caption:'Nested form'},controls:[
    {name:'Frame1',type:'Frame',properties:{Caption:'Choices',Width:2400,Height:1500}},
    {name:'Check1',type:'CheckBox',parent:'Frame1',properties:{Caption:'Include totals',Top:144}},
  ]};
  const file=V.createNative([{name:design.name,kind:'form',form:design,source:''}],'{12345678-1234-4234-8234-123456789ABC}');
  const p=V.openNative(file), [frame,check]=p.modules[0].form.controls;
  assert.equal(frame.type,'Frame');
  assert.equal(frame.properties.Caption,'Choices');
  assert.equal(check.nativeParentId,frame.id);
  assert.equal(check.parent,frame.name);
  assert.equal(check.properties.Top,144);
  assert.equal(p.cfb.stream('WithFrame/i01/o').length>0,true);
  assert.equal(p.cfb.stream('WithFrame/o').length,0);
  assert.match(Buffer.from(p.cfb.stream('WithFrame/i01/\x01CompObj')).toString('latin1'),/Forms\.Frame\.1/);
  const cyclic=structuredClone(design);
  cyclic.controls[0].parent='Frame1';
  assert.throws(()=>V.writeForm(cyclic),/Cyclic/);
});

test('new native MultiPage writes the x stream and opens its ordered page designers',()=>{
  const V=B.vba, design={name:'WithPages',type:'Form',controls:[
    {name:'MultiPage1',type:'MultiPage',properties:{Width:3400,Height:2900,Tab:1,Tabs:[
      {Caption:'First tab',Key:'FirstPage'},{Caption:'Second tab',Key:'SecondPage'},
    ]}},
    {name:'SecondBox',type:'Frame',parent:'MultiPage1',properties:{TabPage:1,Caption:'Second page frame'}},
    {name:'InnerLabel',type:'Label',parent:'SecondBox',properties:{Caption:'In the frame'}},
    {name:'FirstCheck',type:'CheckBox',parent:'MultiPage1',properties:{TabPage:0}},
  ]};
  const file=V.createNative([{name:design.name,kind:'form',form:design,source:''}],'{12345678-1234-4234-8234-123456789ABC}');
  const p=V.openNative(file), [page,first,second,inner]=p.modules[0].form.controls;
  assert.deepEqual(page.properties.Tabs.map(t=>t.Key),['FirstPage','SecondPage']);
  assert.equal(page.properties.Tab,1);
  assert.deepEqual([first.name,first.properties.TabPage,second.name,second.properties.TabPage,inner.parent],['FirstCheck',0,'SecondBox',1,'SecondBox']);
  assert.ok(p.cfb.stream('WithPages/i01/x'));
  assert.match(Buffer.from(p.cfb.stream('WithPages/i01/\x01CompObj')).toString('latin1'),/Forms\.MultiPage\.1/);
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
