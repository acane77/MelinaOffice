/* Opening a large sheet must not build a formula string per shared cell, and a zero-height
   sheet must not treat the rest of the grid as visible. node --test tests/matheuse/large-sheet.test.js */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const L = require('./load.js');

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const RTYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function sheetXml(n) {
  const rows = [];
  for (let i = 1; i <= n; i++) {
    const f = i === 1
      ? `<f t="shared" ref="A1:A${n}" si="0">B1*2</f>`
      : `<f t="shared" si="0"/>`;
    rows.push(`<row r="${i}"><c r="A${i}">${f}<v>${i * 2}</v></c><c r="B${i}"><v>${i}</v></c></row>`);
  }
  return `<worksheet xmlns="${NS}"><sheetData>${rows.join('')}</sheetData></worksheet>`;
}

function valuesXml(n) {
  const rows = [];
  for (let i = 1; i <= n; i++) rows.push(`<row r="${i}"><c r="A${i}"><v>${i}</v></c><c r="B${i}"><v>${i * 3}</v></c></row>`);
  return `<worksheet xmlns="${NS}"><sheetData>${rows.join('')}</sheetData></worksheet>`;
}

async function pack(sheet) {
  const blob = await L.zip.write([
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>` },
    { name: '_rels/.rels', data: `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${RTYPE}/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `<workbook xmlns="${NS}" xmlns:r="${RTYPE}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${RTYPE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>` },
    { name: 'xl/worksheets/sheet1.xml', data: sheet },
  ]);
  const bytes = new Uint8Array(await blob.arrayBuffer());
  return L.xlsxRead.read(bytes);
}
const book = (n) => pack(sheetXml(n));

test('shared formulas stay on the master until a cell is asked for its text', async () => {
  const wb = await book(400);
  const sh = wb.sheets[0];
  const slave = sh.get(9, 0);
  assert.ok(slave.sf, 'slave keeps the shared offset');
  assert.equal(Object.getOwnPropertyDescriptor(slave, 'f').get, Object.getOwnPropertyDescriptor(sh.get(1, 0), 'f').get);
  assert.equal(L.formula.toText(L.calc.astOf(slave)), 'B10*2');
  assert.ok(slave.sf, 'calculating does not copy the formula onto the cell');
  L.calc.rebuild(wb);
  const node = wb.graph.byCell.get(slave);
  assert.ok(node, 'the slave is in the calc graph');
  node.cell.dirty = true;
  L.calc.evalCell(sh, 9, 0, slave);
  assert.equal(slave.v, 20);
  assert.equal(slave.f, 'B10*2');
  assert.equal(slave.sf, null);
  const other = sh.get(20, 0);
  assert.ok(other.sf, 'reading one cell does not expand the rest');
  sh.get(0, 1).v = 50;
  L.calc.changed(wb, [{ sh, r: 0, c: 1 }]);
  assert.equal(sh.get(0, 0).v, 100);
  assert.equal(sh.get(1, 0).v, 4);
  assert.ok(sh.get(1, 0).sf, 'recalculating one precedent does not expand the other slaves');
  const saved = await L.xlsxWrite.write(wb, { type: 'xlsx' });
  const again = await L.xlsxRead.read(new Uint8Array(await saved.arrayBuffer()));
  const back = again.sheets[0].get(20, 0);
  assert.ok(back.sf, 'saving writes the shared formula back');
  assert.equal(L.formula.toText(L.calc.astOf(back)), 'B21*2');
});

test('a sheet bigger than one read chunk keeps the cells on both sides of the cut', async () => {
  const n = 60000;
  const wb = await pack(valuesXml(n));
  const sh = wb.sheets[0];
  assert.equal(wb._heavy, true);
  assert.equal(sh.maxR, n - 1);
  assert.equal(sh.get(0, 0).v, 1);
  assert.equal(sh.get(0, 1).v, 3);
  assert.equal(sh.get(25000, 0).v, 25001);
  assert.equal(sh.get(n - 1, 0).v, n);
  assert.equal(sh.get(n - 1, 1).v, n * 3);
});
