/* Saving a new workbook that has a native macro twice; no donor package. */
const { test } = require('node:test');
const assert = require('node:assert/strict');

test('a native macro on a new workbook survives two saves', async () => {
  global.window = global;
  const L = require('./load.js');
  L.layout = { invalidate() {}, touchMerges() {} };
  if (!L.t) L.t = (s, ...args) => s.replace(/\{(\d+)\}/g, (_, i) => (args[i] != null ? String(args[i]) : ''));
  require('../../public/common/macros.js');
  require('../../public/matheuse/js/macros.js');
  const {load} = await import('../../tools/legacy/load.mjs');load();
  const wb = new L.model.Workbook();
  wb.addSheet('Sheet1');
  wb.macros = [L.nativeMacros.record(wb,'Fill','Public Sub Fill()\nEnd Sub\n')];
  const once = await L.xlsxWrite.bytes(wb,{type:'xlsm'});
  const twice = await L.xlsxWrite.bytes(wb,{type:'xlsm'});
  const pkg = await L.opc.open(twice);
  const rel = pkg.rels(pkg.main).find((r) => /\/vbaProject$/.test(r.type));
  assert.ok(rel, 'native workbook relationship');
  assert.ok(!pkg.rels(pkg.main).some(r=>/\/customXml$/.test(r.type)));
  const back = L.legacy.vba.openNative(pkg.bytes(rel.part));
  assert.match(back.modules.find(m=>m.kind==='standard').source,/Public Sub Fill\(\)\r\nEnd Sub/);
  const first = await L.opc.open(once);
  assert.deepEqual(first.bytes(rel.part),pkg.bytes(rel.part));
});
