// Excel and PowerPoint put a picture of a copied range on the clipboard beside the HTML table.
// The paste is the table (what those programs paste into each other), not that picture.
// node --test tests/ecrivaine/office-paste.test.mjs
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';

let page, stop;
before(async () => { stop = await ensureServer(); page = await openPage('ecrivaine', { persistence: false, automated: true }); });
after(async () => { try { await page?.close(); } finally { stop?.(); } });

const EXCEL = `<html><head><meta name="ProgId" content="Excel.Sheet"><style>
td { font-family: Calibri; font-size: 11pt; border: none; }
.xl65 { font-weight: 700; background: yellow; border: .5pt solid windowtext; }
.xl66 { color: #FF0000; text-align: right; border: .5pt solid #000000; }
</style></head><body><table border="0">
<tr><td class="xl65">Name</td><td class="xl65">Qty</td></tr>
<tr><td class="xl66">Apples</td><td class="xl66" align="right">12</td></tr>
</table></body></html>`;
const PPT = `<html><head><meta name="ProgId" content="PowerPoint.Slide"></head><body>
<table><tr><td style="border:1pt solid #000000"><b>Title</b></td><td style="border:1pt solid #000000">Body</td></tr>
<tr><td colspan="2" style="border:1pt solid #000000;background:#FFF2CC">Merged</td></tr></table></body></html>`;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const run = (fn, arg) => page.evaluate(`(${fn.toString()})(${JSON.stringify(arg)})`);

function paste(arg) {
  L.app.loadDoc(L.D.newDoc(), 'Paste', { saved: true });
  const png = Uint8Array.from(atob(arg.png), (c) => c.charCodeAt(0));
  const file = new File([png], 'clip.png', { type: 'image/png' });
  const event = new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: new DataTransfer() });
  if (arg.html) event.clipboardData.setData('text/html', arg.html);
  if (arg.text) event.clipboardData.setData('text/plain', arg.text);
  if (arg.image) event.clipboardData.items.add(file);
  const files = event.clipboardData.files.length;
  L.layout.root.dispatchEvent(event);
  return new Promise((resolve) => {
    const read = () => {
      const blocks = L.D.doc.main.blocks;
      const tbl = blocks.find((b) => b.t === 'tbl');
      const textOf = (c) => c.blocks.filter((b) => b.t === 'p').map((p) => (p.runs || []).map((r) => r.text || '').join('')).join('\n');
      const bold = (c) => c.blocks.some((b) => (b.runs || []).some((r) => r.rPr && r.rPr.b));
      const color = (c) => c.blocks.flatMap((b) => b.runs || []).map((r) => (r.rPr && r.rPr.color) || '').find(Boolean) || '';
      const imgs = blocks.reduce((n, b) => n + (b.t === 'p' ? (b.runs || []).filter((r) => r.t === 'img').length : 0), 0);
      return {
        files,
        imgs,
        paras: blocks.filter((b) => b.t === 'p').map((p) => (p.runs || []).map((r) => r.t === 'img' ? '[img]' : (r.text || '')).join('')),
        table: tbl ? {
          style: tbl.tblPr.style,
          rows: tbl.rows.map((r) => r.cells.filter((c) => c.tcPr.vMerge !== 'continue').map((c) => ({
            t: textOf(c), b: bold(c), color: color(c), fill: (c.tcPr.shd && c.tcPr.shd.fill) || '',
            border: !!(c.tcPr.borders && c.tcPr.borders.top), span: c.tcPr.span || 1,
          }))),
        } : null,
      };
    };
    let n = 0;
    const tick = () => { const out = read(); if (out.table || out.imgs || out.paras.some((p) => p) || ++n > 40) resolve(out); else setTimeout(tick, 25); };
    tick();
  });
}

test('an Excel range pastes as a table when the clipboard also holds its picture', async () => {
  const r = await run(paste, { html: EXCEL, text: 'Name\tQty\r\nApples\t12\r\n', image: true, png: PNG });
  assert.equal(r.files, 1, 'the picture was on the clipboard');
  assert.equal(r.imgs, 0);
  assert.deepEqual(r.table.rows.map((row) => row.map((c) => c.t)), [['Name', 'Qty'], ['Apples', '12']]);
  assert.equal(r.table.rows[0][0].b, true);
  assert.equal(r.table.rows[0][0].fill, 'FFFF00');
  assert.equal(r.table.rows[0][0].border, true);
  assert.equal(r.table.rows[1][0].color, 'FF0000');
  assert.equal(r.table.style, 'TableNormal');
});

test('a PowerPoint table pastes as a table, and a picture with no table stays a picture', async () => {
  const table = await run(paste, { html: PPT, text: 'Title\tBody\r\nMerged\r\n', image: true, png: PNG });
  assert.equal(table.imgs, 0);
  assert.equal(table.table.rows[0][0].t, 'Title');
  assert.equal(table.table.rows[0][0].b, true);
  assert.equal(table.table.rows[1][0].t, 'Merged');
  assert.equal(table.table.rows[1][0].span, 2);
  assert.equal(table.table.rows[1][0].fill, 'FFF2CC');
  const picture = await run(paste, { html: '<html><body><img src="file:///clip.png" alt="Slide"></body></html>', text: '', image: true, png: PNG });
  assert.equal(picture.table, null);
  assert.equal(picture.imgs, 1);
});

test('tab-separated text that arrives with the picture, and no HTML table, becomes a table', async () => {
  const r = await run(paste, { html: '', text: 'A\tB\r\n1\t2\r\n', image: true, png: PNG });
  assert.equal(r.imgs, 0);
  assert.deepEqual(r.table.rows.map((row) => row.map((c) => c.t)), [['A', 'B'], ['1', '2']]);
});
