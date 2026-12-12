const { test } = require('node:test');
const assert = require('node:assert/strict');
const L = require('./load.js');
L.N = L.t = (text, ...args) => text.replace(/\{(\d+)\}/g, (_, i) => args[i]);
for (const file of ['layout', 'ops', 'styles', 'cf']) require('../../public/matheuse/js/' + file + '.js');

const M = L.model, O = L.ops;
const rect = (r1, c1, r2, c2) => ({ r1, c1, r2, c2 });
function sample() {
  const wb = new M.Workbook();
  return { wb, sh: wb.addSheet('Sheet1') };
}
const reopen = async (wb) => L.xlsxRead.read(await L.xlsxWrite.bytes(wb));

test('Format as Table creates a real table across the full empty selection', async () => {
  const { wb, sh } = sample();
  const range = rect(7, 14, 27, 21);
  const table = O.createTable(sh, range, false, 'TableStyleLight1');
  assert.deepEqual(table.ref, range);
  assert.deepEqual(table.columns.map((c) => c.name), Array.from({ length: 8 }, (_, i) => 'Column' + (i + 1)));
  assert.equal(sh.val(7, 14), 'Column1');
  assert(L.tstyle.at(sh, 26, 16).fill);
  assert(wb.undo.undo());
  assert.equal(wb.tables.length, 0);
  assert.equal(sh.val(7, 14), null);
  assert(wb.undo.redo());
  O.setTableStyle(table, 'TableStyleDark5');
  wb.undo.undo();
  assert.equal(table.style.name, 'TableStyleLight1');
  wb.undo.redo();
  const restored = await reopen(wb);
  assert.deepEqual(restored.tables[0].ref, range);
  assert.equal(restored.tables[0].style.name, 'TableStyleDark5');
  assert.equal(restored.tables[0].autoFilter, true);
});

test('adding headers shifts data only inside the chosen columns and rejects occupied destinations', async () => {
  const { wb, sh } = sample();
  const range = rect(2, 2, 4, 3);
  O.tx(wb, 'Fixture', () => {
    O.put(sh, 2, 2, { v: 4 });
    O.enter(sh, 3, 2, '=C3+1');
    O.enter(sh, 2, 4, '=C3');
    O.put(sh, 6, 2, { v: 'keep below' });
    O.put(sh, 5, 2, { v: 'collision' });
  });
  assert.throws(() => O.createTable(sh, range, false), /make room/);
  assert.equal(wb.tables.length, 0);
  assert.equal(sh.val(2, 2), 4);
  O.tx(wb, 'Remove collision', () => O.put(sh, 5, 2, null));
  const table = O.createTable(sh, range, false);
  assert.deepEqual(table.ref, rect(2, 2, 5, 3));
  assert.equal(sh.val(2, 2), 'Column1');
  assert.equal(sh.val(3, 2), 4);
  assert.equal(sh.val(4, 2), 5);
  assert.equal(sh.get(2, 4).f, 'C4');
  assert.equal(sh.val(6, 2), 'keep below');
  assert.throws(() => O.createTable(sh, rect(1, 1, 3, 2), true), /overlap/);
  wb.undo.undo();
  assert.equal(sh.val(2, 2), 4);
  assert.equal(sh.get(2, 4).f, 'C3');
  assert.equal(wb.tables.length, 0);
  wb.undo.redo();
  assert.equal(sh.val(3, 2), 4);
  const restored = await reopen(wb);
  assert.equal(restored.sheets[0].val(4, 2), 5);
  assert.equal(restored.sheets[0].val(6, 2), 'keep below');
});

test('named cell style includes survive saving and leave other formatting intact', async () => {
  const { wb, sh } = sample();
  const CS = L.cellStyle;
  O.tx(wb, 'New style', () => CS.save(wb, {
    name: 'My fill', includes: ['fill'], value: { ...wb.styles.get(0), fill: { pattern: 'solid', fg: M.rgb('#008000') } },
  }));
  O.format(sh, [rect(0, 0, 0, 0)], { nf: '0.00', font: { b: true } });
  CS.apply(sh, [rect(0, 0, 0, 0)], CS.resolve(wb, { name: 'My fill' }));
  const restored = await reopen(wb);
  const style = CS.resolve(restored, { name: 'My fill' });
  assert.deepEqual(style.includes, ['fill']);
  const copy = restored.sheets[0];
  const cell = restored.styles.get(copy.get(0, 0).s);
  assert.equal(cell.nf, '0.00');
  assert.equal(cell.font.b, true);
  assert.equal(cell.xs, 'My fill');
  assert.equal(M.colorHex(restored, cell.fill.fg), '#008000');
  CS.apply(copy, [rect(1, 1, 1, 1)], CS.resolve(restored, CS.groups()[0][1][2]));
  O.tx(restored, 'Unused style', () => CS.save(restored, {
    name: 'Just created', value: restored.styles.get(0), includes: ['font'],
  }));
  const again = await reopen(restored);
  assert.equal(again.cellStyles.find((c) => c.name === 'Good').builtinId, 26);
  assert.deepEqual(again.cellStyles.find((c) => c.name === 'Just created').includes, ['font']);
  const previousXf = again.pkg.xml('xl/styles.xml').getElementsByTagName('cellStyle').find((el) => el.getAttribute('name') === 'My fill').getAttribute('xfId');
  O.tx(again, 'Replace style', () => CS.save(again, { name: 'My fill', value: { ...again.styles.get(0), font: { b: true } }, includes: ['font'] }));
  const changed = await reopen(again);
  assert.equal(changed.pkg.xml('xl/styles.xml').getElementsByTagName('cellStyle').find((el) => el.getAttribute('name') === 'My fill').getAttribute('xfId'), previousXf);
  assert.deepEqual(changed.cellStyles.find((c) => c.name === 'My fill').includes, ['font']);
});

test('clearing selected conditional formatting keeps remaining relative references and style', async () => {
  const { wb, sh } = sample();
  wb.dxfs.push({ font: { b: true } });
  O.tx(wb, 'Fixture rule', () => {
    for (const r of [0, 1, 2]) O.put(sh, r, 1, { v: 1 });
    O.setCF(sh, [{ ranges: [rect(0, 0, 2, 0)], rules: [{ type: 'expression', f: ['B1=1'], dxf: 0, priority: 1 }] }]);
  });
  O.tx(wb, 'Clear selected', () => O.clearConditionalRanges(sh, [rect(0, 0, 0, 0)]));
  assert.deepEqual(sh.cf[0].rules[0].f, ['B2=1']);
  const copy = (await reopen(wb)).sheets[0];
  assert.deepEqual(copy.cf[0].ranges, [rect(1, 0, 2, 0)]);
  assert.equal(L.cf.at(copy, 1, 0, null).dxf.font.b, true);
  assert.equal(L.cf.at(copy, 0, 0, null), null);
});

test('custom table style elements and defaults survive an OOXML round trip', async () => {
  const { wb, sh } = sample();
  wb.dxfs.push({ font: { b: true }, fill: { pattern: 'solid', fg: M.rgb('#6DA413') } });
  wb.tableStyles = { def: 'Local green', custom: [{ name: 'Local green', table: true, pivot: false, elements: [{ type: 'headerRow', dxf: 0, size: 1 }] }] };
  O.createTable(sh, rect(1, 1, 9, 2), false);
  const copy = await reopen(wb);
  assert.equal(copy.tableStyles.def, 'Local green');
  assert.equal(copy.tableStyles.custom[0].pivot, false);
  assert.equal(copy.tables[0].style.name, 'Local green');
  assert.equal(M.colorHex(copy, L.tstyle.at(copy.sheets[0], 1, 1).fill.fg), '#6DA413');
  copy.tableStyles = { ...copy.tableStyles, def: 'Local gray', custom: copy.tableStyles.custom.concat({
    name: 'Local gray', table: true, pivot: false, elements: [{ type: 'headerRow', dxf: 0, size: 1 }],
  }) };
  const again = await reopen(copy);
  assert.equal(again.tableStyles.def, 'Local gray');
  assert.deepEqual(again.tableStyles.custom.map((t) => t.name), ['Local green', 'Local gray']);
  assert.equal(again.tables[0].style.name, 'Local green');
});
