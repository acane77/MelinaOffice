import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {spawnSync} from 'node:child_process';
import {load} from '../../tools/legacy/load.mjs';
import {scanDeclarations} from '../../third_party/VB6/src/language/declaration-index.js';
globalThis.VB6Engine={scanDeclarations};

const B=load(), V=B.vba;
await import('../../public/common/macros.js');
test('OVBA native compression: literal, overlapping, raw and padded final chunks',()=>{
  const data=Uint8Array.from({length:7000},(_,i)=>i%19);
  assert.deepEqual(V.decompress(V.compress(data)),data);
  let seed=1792281;
  const random=Uint8Array.from({length:8000},()=>{seed=(Math.imul(seed,1664525)+1013904223)|0;return seed>>>24;});
  const decoded=V.decompress(V.compress(random));
  assert.deepEqual(decoded.slice(0,random.length),random);
  assert.ok(decoded.slice(random.length).every(n=>n===0));
});
test('code page edits refuse unrepresentable characters rather than substitute',()=>{
  for(const [cp,s] of [[1252,'café €'],[10000,'Résumé'],[932,'日本語'],[936,'中文'],[949,'한글'],[950,'繁體中文']])
    assert.equal(B.decode(V.encode(s,cp),cp),s);
  assert.throws(()=>V.encode('日本語',1252),{code:'VBA_NATIVE'});
});
test('source-only project can be built without a donor binary',()=>{
  const bytes=V.createNative([{name:'Module1',source:'Sub Hello()\nMsgBox "hi"\nEnd Sub\n'}],'{12345678-1234-4234-8234-123456789ABC}');
  const p=V.openNative(bytes);
  assert.equal(p.modules.length,1);
  assert.match(p.modules[0].source,/MsgBox "hi"/);
  assert.equal(p.modules[0].offset,0);
  assert.equal(V.writeNative(p),bytes);
  const additional={name:'Module2',kind:'standard',source:'Attribute VB_Name = "Module2"\r\nSub Melina()\r\nEnd Sub\r\n'};
  const added=V.openNative(V.writeNative(p,{},[additional]));
  assert.equal(added.modules.length,2);
  assert.deepEqual(added.modules[0].sourceBytes,p.modules[0].sourceBytes);
  assert.equal(added.modules[1].source,additional.source);
  assert.match(added.projectText,/Module=Module2/);
  assert.throws(()=>V.writeNative(p,{},[{...additional,name:'Module1'}]),{code:'VBA_NATIVE'});
  assert.throws(()=>V.writeNative({...p,protected:true},{},[additional]),{code:'VBA_NATIVE'});
  assert.deepEqual(p.cfb.stream('VBA/_VBA_PROJECT'),Uint8Array.of(0xcc,0x61,0xff,0xff,0,1,0));
  assert.throws(()=>V.writeNative({...p,protected:true},{Module1:p.modules[0].source.replace('hi','edited')}),{code:'VBA_NATIVE'});
  assert.throws(()=>V.writeNative(p,{Module1:'Attribute VB_Name = "Different"\r\n'}),{code:'VBA_NATIVE'});
});
test('source-only project supports regular class module metadata',()=>{
  const cls={name:'Arithmetic',kind:'class',source:'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\nPublic Function AddOne(ByVal n As Long) As Long\r\nAddOne = n + 1\r\nEnd Function\r\n'};
  const p=V.openNative(V.createNative([cls],'{12345678-1234-4234-8234-123456789ABC}'));
  assert.equal(p.modules[0].kind,'class');
  assert.match(p.projectText,/^Class=Arithmetic$/m);
  assert.match(p.modules[0].source,/Attribute VB_PredeclaredId = False/);
  assert.deepEqual(V.writeNative(p),p.bytes);
});
test('delete a selected Sub without deleting other procedures, attributes or declarations',()=>{
  const source=[
    'Attribute VB_Name = "Module1"',
    'Option Explicit',
    'Public count As Long',
    'Public Sub Hello()',
    'Attribute Hello.VB_Description = "Delete only this"',
    '    MsgBox "End Sub"',
    "    ' End Sub",
    'End Sub',
    '',
    'Private Sub Helper()',
    'End Sub',
    'Public Sub Keep()',
    'Attribute Keep.VB_Description = "Keep me"',
    'End Sub',
    ''
  ].join('\r\n');
  const m={moduleName:'Module1',name:'Module1',kind:'standard',source}, d={macros:[m]};
  const change=(label,fn)=>{const next=d.macros.map(x=>({...x}));fn(next);d.macros=next;return true;};
  assert.equal(L.nativeMacros.remove(d,'hello',change),true);
  assert.equal(d.macros.length,1);
  assert.equal(d.macros[0].source,source.replace(/Public Sub Hello\(\)[\s\S]*?^End Sub\r\n/m,''));
  assert.deepEqual(L.nativeMacros.names(d),['Keep']);
  assert.equal(L.nativeMacros.remove(d,'Missing',change),false);
});
test('macro deletion refuses unsafe boundaries, read-only and ambiguous names',()=>{
  const model=(source,props={})=>({macros:[{moduleName:'Module1',kind:'standard',source,...props}]});
  assert.equal(L.nativeMacros.deletion(model('Sub Hello()\nSub Keep()\nEnd Sub\n'),'Hello'),null);
  assert.equal(L.nativeMacros.deletion(model('#If VBA7 Then\nSub Hello()\nEnd Sub\n#End If\n'),'Hello'),null);
  assert.equal(L.nativeMacros.deletion(model('Sub Hello()\nEnd Sub\n',{readOnly:true}),'Hello'),null);
  assert.ok(L.nativeMacros.deletion(model('Sub Hello()\n#If VBA7 Then\nMsgBox 1\n#Else\nMsgBox 2\n#End If\nEnd Sub\n'),'Hello'));
  const d=model('Sub Hello()\nEnd Sub\n');
  d.macros.push({...d.macros[0],moduleName:'Module2'});
  assert.equal(L.nativeMacros.deletion(d,'Hello'),null);
  assert.equal(L.nativeMacros.deletion(d,'Module2.Hello').moduleName,'Module2');
});
for(const [app,ext,folder] of [['matheuse','xlsm','xl'],['oratrice','pptm','ppt'],['ecrivaine','docm','word']]){
  test(app+' real Office sample: source extraction',async()=>{
    const file=new URL('./fixtures/macro_test.'+ext,import.meta.url);
    const zip=await L.zip.read(fs.readFileSync(file)), part=zip.get(folder+'/vbaProject.bin');
    assert.ok(part,'Office fixture must contain vbaProject.bin');
    const bytes=await part.bytes(), p=V.openNative(bytes);
    assert.match(p.modules.find(m=>m.kind==='standard').source,/Sub Hello\(\)[\s\S]*MsgBox "hello world"/i);
    assert.equal(V.writeNative(p),bytes);
    const m=p.modules.find(m=>m.kind==='standard');
    const b=V.openNative(V.writeNative(p,{[m.name]:m.source.replace(/hello world/i,'hello world from MelinaOffice')}));
    assert.match(b.modules.find(x=>x.name===m.name).source,/hello world from MelinaOffice/);
    assert.deepEqual(b.references.map(r=>r.data),p.references.map(r=>r.data));
    const mutable=new Set(['VBA/DIR','VBA/_VBA_PROJECT',...p.modules.map(x=>'VBA/'+x.stream.toUpperCase())]);
    for(const e of p.cfb.entries.filter(e=>e.type===2 && !mutable.has(e.path.toUpperCase()) && !/^VBA\/__SRP_/i.test(e.path)))
      assert.deepEqual(b.cfb.stream(e.path),p.cfb.stream(e.path),'opaque stream '+e.path);
    for(const x of p.modules.filter(x=>x!==m))assert.deepEqual(b.modules.find(y=>y.name===x.name).sourceBytes,x.sourceBytes);
    // Add directly to Office's version-dependent project, not just an
    // already source-only Melina rewrite.
    const added=V.openNative(V.writeNative(p,{},[{name:'MelinaModule',kind:'standard',source:'Attribute VB_Name = "MelinaModule"\r\nSub Melina()\r\nEnd Sub\r\n'}]));
    assert.equal(added.modules.length,p.modules.length+1);
    assert.deepEqual(added.references.map(r=>r.data),p.references.map(r=>r.data));
    for(const x of p.modules)assert.deepEqual(added.modules.find(y=>y.name===x.name).sourceBytes,x.sourceBytes);
    for(const e of p.cfb.entries.filter(e=>e.type===2 && !mutable.has(e.path.toUpperCase()) && !/^VBA\/__SRP_/i.test(e.path) && !['PROJECT','PROJECTWM'].includes(e.path.toUpperCase())))
      assert.deepEqual(added.cfb.stream(e.path),p.cfb.stream(e.path),'opaque stream '+e.path);

  });
  test(app+' actual host adapter, writer and VM (Node)',()=>{
    const r=spawnSync(process.execPath,[new URL('./host-runner.mjs',import.meta.url).pathname,app],{encoding:'utf8',timeout:60000});
    assert.equal(r.status,0,r.stdout+r.stderr);
    assert.match(r.stdout,/MELINA_NATIVE_CREATED/);
    assert.match(r.stdout,/cross-module\/global OK/);
    assert.match(r.stdout,/migration OK/);
    assert.match(r.stdout,/add module OK/);
    assert.match(r.stdout,/delete macro OK/);
    assert.match(r.stdout,/project editor class import\/export, compile, history, save\/reopen OK/);
    assert.match(r.stdout,/native multi-module debugger OK/);
  });
}
