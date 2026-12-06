// Excel and PowerPoint put a picture of a copied range on the clipboard beside the HTML table.
// Oratrice pastes the table onto the slide, including while text is being edited.
// node --test tests/oratrice/office-paste.test.mjs
import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { ensureServer, openPage } from '../../tools/ooxml/cdp.mjs';

let page, stop;
before(async () => { stop = await ensureServer(); page = await openPage('oratrice', { persistence: false, automated: true }); });
after(async () => { try { await page?.close(); } finally { stop?.(); } });

const EXCEL = `<html><head><meta name="ProgId" content="Excel.Sheet"><style>
td { font-family: Calibri; font-size: 11pt; border: none; }
.xl65 { font-weight: 700; background: yellow; border: .5pt solid #000000; }
.xl66 { color: #FF0000; text-align: right; border: .5pt solid #000000; }
</style></head><body><table border="0">
<tr><td class="xl65" width="80">Name</td><td class="xl65" width="60">Qty</td></tr>
<tr><td class="xl66">Apples</td><td class="xl66" align="right">12</td></tr>
</table></body></html>`;
const PPT = `<html><head><meta name="ProgId" content="PowerPoint.Slide"></head><body>
<table><tr><td style="border:1pt solid #000000;font-size:18pt"><b>Title</b></td><td style="border:1pt solid #000000">Body</td></tr>
<tr><td colspan="2" style="border:1pt solid #000000;background:#FFF2CC">Merged</td></tr></table></body></html>`;
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const run = (fn, arg) => page.evaluate(`(${fn.toString()})(${JSON.stringify(arg)})`);

function exercise(arg) {
  function dispatch(target) {
    const png = Uint8Array.from(atob(arg.png), (c) => c.charCodeAt(0));
    const event = new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: new DataTransfer() });
    if (arg.html) event.clipboardData.setData('text/html', arg.html);
    if (arg.text != null) event.clipboardData.setData('text/plain', arg.text);
    if (arg.image) event.clipboardData.items.add(new File([png], 'clip.png', { type: 'image/png' }));
    (target || document).dispatchEvent(event);
    return event.clipboardData.files.length;
  }
  function snapshot() {
    const slide = L.pres.slides[L.ed.idx];
    const cell = (c) => ({
      t: L.txt.plain(c.tx), b: !!(c.tx.ps[0] && c.tx.ps[0].rs[0] && c.tx.ps[0].rs[0].b),
      color: (c.tx.ps[0] && c.tx.ps[0].rs[0] && c.tx.ps[0].rs[0].color) || '',
      font: (c.tx.ps[0] && c.tx.ps[0].rs[0] && c.tx.ps[0].rs[0].font) || '',
      algn: (c.tx.ps[0] && c.tx.ps[0].pp && c.tx.ps[0].pp.algn) || '',
      fill: c.fill && c.fill.t === 'solid' ? c.fill.c : '',
      border: !!(c.bd && c.bd.t && c.bd.t.c), gs: c.gs || 1, hm: !!c.hm,
    });
    return {
      editing: !!L.te.state,
      images: slide.shapes.filter((s) => s.type === 'image').length,
      tables: slide.shapes.filter((s) => s.type === 'table').map((s) => s.tbl.rows.map((r) => r.cells.map(cell))),
      text: slide.shapes.filter((s) => s.tx && !s.ph).map((s) => L.txt.plain(s.tx)),
    };
  }
  function wait() {
    return new Promise((resolve) => {
      let n = 0;
      const tick = () => {
        const out = snapshot();
        if (out.tables.length || out.images || ++n > 80) resolve(out);
        else setTimeout(tick, 25);
      };
      tick();
    });
  }
  L.app.loadPres(L.model.newPresentation(), 'Paste', { saved: true });
  if (arg.edit) {
    const body = L.pres.slides[0].shapes.find((s) => s.tx);
    L.te.begin(body.id);
    if (!L.te.state) throw new Error('text editing did not start');
    const files = dispatch(L.te.state.root);
    const out = snapshot();
    out.files = files;
    return out;
  }
  const files = dispatch(document);
  if (arg.picture) return wait().then((out) => Object.assign(out, { files }));
  const out = snapshot();
  out.files = files;
  return out;
}

test('an Excel range pastes as a slide table when its picture is also on the clipboard', async () => {
  const r = await run(exercise, { html: EXCEL, text: 'Name\tQty\r\nApples\t12\r\n', image: true, png: PNG });
  assert.equal(r.files, 1);
  assert.equal(r.images, 0);
  assert.equal(r.tables.length, 1);
  const rows = r.tables[0];
  assert.deepEqual(rows.map((row) => row.filter((c) => !c.hm).map((c) => c.t)), [['Name', 'Qty'], ['Apples', '12']]);
  assert.equal(rows[0][0].b, true);
  assert.equal(rows[0][0].font, 'Calibri');
  assert.equal(rows[0][0].fill, '#FFFF00');
  assert.equal(rows[0][0].border, true);
  assert.equal(rows[1][1].color, '#FF0000');
  assert.equal(rows[1][1].algn, 'r');
});

test('a PowerPoint table pastes as a table, from the slide and from inside text', async () => {
  const slide = await run(exercise, { html: PPT, text: 'Title\tBody\r\nMerged\r\n', image: true, png: PNG });
  assert.equal(slide.images, 0);
  assert.equal(slide.tables[0][0][0].t, 'Title');
  assert.equal(slide.tables[0][0][0].b, true);
  assert.equal(slide.tables[0][1][0].t, 'Merged');
  assert.equal(slide.tables[0][1][0].gs, 2);
  assert.equal(slide.tables[0][1][1].hm, true);
  assert.equal(slide.tables[0][1][0].fill, '#FFF2CC');
  const editing = await run(exercise, { html: PPT, text: 'Title\tBody\r\nMerged\r\n', image: true, png: PNG, edit: true });
  assert.equal(editing.editing, false);
  assert.equal(editing.images, 0);
  assert.equal(editing.tables[0][0][0].t, 'Title');
});

test('a copied picture stays a picture, and one cell pastes as text', async () => {
  const picture = await run(exercise, { html: '<html><body><img src="file:///clip.png"></body></html>', text: '', image: true, png: PNG, picture: true });
  assert.equal(picture.tables.length, 0);
  assert.equal(picture.images, 1);
  const one = await run(exercise, { html: '<html><body><table><tr><td style="font-weight:bold">Only</td></tr></table></body></html>', text: 'Only', image: true, png: PNG });
  assert.equal(one.tables.length, 0);
  assert.ok(one.text.includes('Only'));
});
