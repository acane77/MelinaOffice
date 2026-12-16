// Regression coverage for the M4–M6 acceptance gaps found on 2026-12-17.
import test from 'node:test';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {compileProject} from '../../third_party/VB6/src/language/compiler.js';
import {scanDeclarations} from '../../third_party/VB6/src/language/declaration-index.js';
globalThis.VB6Engine={scanDeclarations};

await import('../../public/common/macros.js');

test('M4: macro listing follows the active conditional compilation branch',()=>{
  const source='#If VBA7 Then\nPublic Sub Hello()\nEnd Sub\n#Else\nPublic Sub Hello()\nEnd Sub\nPublic Sub LegacyOnly()\nEnd Sub\n#End If';
  const doc={macros:[{moduleName:'Module1',kind:'standard',source}]};
  const program=compileProject({name:'Audit',settings:{dialect:'vba7',platform:'win32'},modules:[{name:'Module1',kind:'module',code:source}]});
  assert.equal(program.valid,true);
  assert.deepEqual([...program.modules.get('module1').procedures.keys()],['hello']);
  assert.deepEqual(L.nativeMacros.names(doc),['Hello']);
  assert.ok(L.nativeMacros.find(doc,'Hello'));
});

for(const app of ['matheuse','ecrivaine','oratrice']){
  let report;
  test(app+': M4–M6 audit harness',()=>{
    const r=spawnSync(process.execPath,[new URL('./host-runner.mjs',import.meta.url).pathname,app],{
      env:{...process.env,VBA_AUDIT:'1',VBA_EXPORT:'0'},encoding:'utf8',timeout:60000,
    });
    assert.equal(r.status,0,r.stdout+r.stderr);
    const result=r.stdout.split('\n').find(line=>line.startsWith('VBA_AUDIT_RESULT '));
    assert.ok(result,r.stdout);
    report=JSON.parse(result.slice('VBA_AUDIT_RESULT '.length));
    const variants={matheuse:['xlsm','xltm'],ecrivaine:['docm','dotm'],oratrice:['pptm','ppsm','potm']}[app];
    assert.deepEqual(report.variants.map(v=>v.requested),variants);
    for(const v of report.variants){
      assert.equal(v.actual,v.requested,'macro-enabled variant content type');
      assert.ok(v.output.includes('VARIANT_OK'),'variant lost executable source: '+v.requested);
    }
  });
  test(app+': native project cannot invoke the VS Code host picker through the Office DOM',()=>{
    assert.ok(report);
    for(const result of [report.filePicker,report.draftPicker,report.debugPicker]){
      assert.deepEqual(result.calls,[]);
      assert.ok(!result.output.includes('audit-placeholder'));
      assert.ok(result.output.includes('70'),'native policy should report permission denied');
    }
    assert.equal(report.standalonePicker.calls.length,1,'standalone scripting host was unintentionally restricted');
    assert.ok(report.standalonePicker.output.includes('audit-placeholder'));
  });
  if(app==='matheuse'){
    test('M5: each open workbook retains its own VBA globals across activation',()=>{
      assert.ok(report);
      assert.ok(report.projectGlobals.before.includes('1')&&report.projectGlobals.before.includes('2'));
      assert.ok(report.projectGlobals.other.includes('1'));
      assert.ok(report.projectGlobals.after.includes('3'));
    });
    test('M5: new workbook CodeName binding works before its first save',()=>{
      assert.ok(report);
      assert.ok(report.codeName.reopened.includes('Sheet1'));
      assert.ok(report.codeName.unsaved.includes('Sheet1'));
    });
  }
}
