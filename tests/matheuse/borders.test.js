/* A border command covers every cell of a finite selection, and a shared edge is one line. */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const L = require('./load.js');
require('../../public/matheuse/js/layout.js');
require('../../public/matheuse/js/ops.js');
const M = L.model, O = L.ops;

function sheet() {
  const wb = new M.Workbook();
  return wb.addSheet('Sheet1');
}
function side(sh, r, c, k) {
  const cell = sh.get(r, c);
  if (!cell || cell.s == null) return undefined;
  const b = sh.wb.styles.get(cell.s).border;
  return b && b[k];
}

test('a border fills every cell of a selection on an empty sheet', () => {
  const sh = sheet();
  assert.equal(sh.maxR, -1);
  O.borders(sh, [{ r1: 0, c1: 0, r2: 2, c2: 2 }], { all: true, line: { style: 'thin' } });
  for (let r = 0; r < 3; r++) for (let c = 0; c < 3; c++) {
    for (const k of ['t', 'b', 'l', 'r']) assert.equal(side(sh, r, c, k) && side(sh, r, c, k).style, 'thin');
  }
});

test('a border fills cells past the used range', () => {
  const sh = sheet();
  sh.put(0, 0, { v: 1 });
  O.borders(sh, [{ r1: 0, c1: 0, r2: 2, c2: 2 }], { all: true, line: { style: 'thin' } });
  assert.equal(side(sh, 2, 2, 'b').style, 'thin');
  assert.equal(sh.get(0, 0).v, 1);
});

test('the bottom edge is written on the cell below as well', () => {
  const sh = sheet();
  O.borders(sh, [{ r1: 0, c1: 0, r2: 0, c2: 1 }], { bottom: { style: 'medium' } });
  assert.equal(side(sh, 0, 0, 'b').style, 'medium');
  assert.equal(side(sh, 0, 1, 'b').style, 'medium');
  assert.equal(side(sh, 1, 0, 't').style, 'medium');
  assert.equal(side(sh, 1, 1, 't').style, 'medium');
  assert.equal(side(sh, 0, 0, 't'), undefined);
});

test('the heavier line wins a shared edge', () => {
  const thin = { style: 'thin' }, thick = { style: 'thick' };
  assert.equal(M.borderWins(thick, thin), thick);
  assert.equal(M.borderWins(thin, thick), thick);
  assert.equal(M.borderWins(null, thin), thin);
  const red = { style: 'thin', color: { rgb: 'FF0000' } };
  const blue = { style: 'thin', color: { rgb: '0000FF' } };
  assert.equal(M.borderWins(red, blue), red);
  assert.equal(M.borderWins(null, null), null);
  assert.equal(M.borderWins({ style: 'none' }, thin), thin);
});
