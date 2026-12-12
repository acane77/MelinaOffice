const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const publicDir = process.env.MELINA_TEST_PUBLIC || path.resolve(__dirname, '../../public');

globalThis.window = globalThis;
for (const file of ['core', 'xml', 'zip', 'opc', 'opc-order', 'dml']) require(path.join(publicDir, 'common', file + '.js'));
L.xml = { parse: text => L.xmlTree.parse(text, { strict: true }) };
L.N = text => text;
L.layout = {};
globalThis.document = { addEventListener() {} };
for (const file of ['dmodel', 'ops', 'preserve', 'docx-read', 'docx-write', 'render', 'editor', 'tables']) {
  require(path.join(publicDir, 'ecrivaine/js', file + '.js'));
}
delete globalThis.document;

const { D, ed: E, tables: T } = L;
const select = (p, o, end = p, last = o) => {
  E.sel = { a: D.pos(p, o), f: D.pos(end, last) };
  E.cellSel = null;
};
const save = async doc => new Uint8Array(await (await L.docx.write(doc)).arrayBuffer());
const reopen = async doc => (await L.docx.read(await save(doc))).doc;

test('Shading follows the selection and persists as run, paragraph, and cell properties', async () => {
  const d = D.doc = D.newDoc();
  const p = D.para([D.text('One two three')]);
  const q = D.para([D.text('Next paragraph')]);
  const cells = [D.cell([D.para([D.text('Cell one')])]), D.cell([D.para([D.text('Cell two')])])];
  const table = D.table([D.row(cells)], [100, 100]);
  d.main.blocks = [p, q, table];
  D.resetHistory();

  const theme = { themeFill: 'accent1', themeFillTint: '99', fill: D.themeShadingColor(d, 'accent1', '99').slice(1) };
  select(p, 4, p, 7);
  E.shade(theme);
  assert.deepEqual(p.runs.map(r => [r.text, r.rPr.shd?.themeFill]), [['One ', undefined], ['two', 'accent1'], [' three', undefined]]);
  assert.equal(p.pPr.shd, undefined);

  select(p, 0, q, 0);
  E.shade({ fill: 'FFCC00' });
  assert.equal(p.pPr.shd.fill, 'FFCC00');
  assert.equal(q.pPr.shd, undefined);
  assert.equal(D.undo(), true);
  assert.equal(p.pPr.shd, undefined);
  assert.equal(D.redo(), true);
  assert.equal(p.pPr.shd.fill, 'FFCC00');

  const [left, right] = cells.map(c => c.blocks[0]);
  select(left, 0, left, 4);
  E.shade({ fill: 'FF0000' });
  assert.equal(left.runs[0].rPr.shd.fill, 'FF0000');
  assert.equal(cells[0].tcPr.shd, undefined);
  E.shade(theme, true);
  assert.equal(cells[0].tcPr.shd.themeFillTint, '99');
  select(left, 0, right, 3);
  assert.equal(T.range().cells.length, 2);
  E.cellSel = T.range();
  E.shade({ fill: '00B050' });
  assert.equal(cells[1].tcPr.shd.fill, '00B050');
  select(right, 1);
  E.shade(null);
  assert.equal(L.R.shadeCSS(cells[1].tcPr.shd), '');

  const [rp, rq, rt] = (await reopen(d)).main.blocks;
  assert.equal(rp.runs[1].rPr.shd.themeFillTint, '99');
  assert.equal(rp.runs[1].rPr.shd.fill, theme.fill);
  assert.equal(rp.pPr.shd.fill, 'FFCC00');
  assert.equal(rq.pPr.shd, undefined);
  assert.deepEqual(rt.rows[0].cells.map(c => c.tcPr.shd.val), ['clear', 'nil']);
  assert.equal(rt.rows[0].cells[0].blocks[0].runs[0].rPr.shd.fill, 'FF0000');
});

test('shading retains its theme reference when the document color mapping differs', async () => {
  const doc = D.doc = D.newDoc();
  doc.settings.colorMap = { bg1: 'dark2' };
  const p = D.para([D.text('Themed paragraph')]);
  doc.main.blocks = [p];
  const fill = D.themeShadingColor(doc, 'background1', null, '80').slice(1);
  assert.notEqual(fill, L.dml.DEFAULT_THEME.lt1.slice(1));
  select(p, 0);
  E.shade({ themeFill: 'background1', themeFillShade: '80', fill });
  const first = await reopen(doc);
  const second = await reopen(first);
  for (const d of [first, second]) {
    assert.equal(d.settings.colorMap.bg1, 'dark2');
    assert.equal(d.main.blocks[0].pPr.shd.themeFill, 'background1');
    assert.equal(d.main.blocks[0].pPr.shd.themeFillShade, '80');
    assert.equal(d.main.blocks[0].pPr.shd.fill, fill);
  }
});
