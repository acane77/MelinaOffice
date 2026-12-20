import test from 'node:test';
import assert from 'node:assert/strict';
globalThis.window = globalThis;
for (const f of ['core','xml','zip','opc','opc-order','dml','geometry','sha','charts','chart-read']) await import('../../public/common/' + f + '.js');
L.N = L.t = s => s;
// The deck here contains no compatibility alternatives. The repository's XML
// tree supplies the read interface without a browser for this round-trip.
globalThis.DOMParser = class {
  parseFromString(s) {
    const r = L.xmlTree.parse(s, { strict: true });
    return { documentElement: r, getElementsByTagName: n => r.getElementsByTagName(n), getElementsByTagNameNS: (ns, n) => r.getElementsByTagNameNS(ns, n) };
  }
};
for (const f of ['model','properties','frames','comments','designs','preserve','render','pptx-read','pptx-write']) await import('../../public/oratrice/js/' + f + '.js');

const save = async p => new Uint8Array(await (await L.pptx.write(p)).arrayBuffer());
const read = data => L.pptx.read(data);
const xml = async data => (await L.opc.open(data)).text('ppt/slides/slide1.xml');
test('aspect ratio locks on new and imported shapes survive a PowerPoint round-trip', async () => {
  const p = L.model.newPresentation(), slide = p.slides[0];
  const a = L.model.newShape(p, slide, 'rect', 20, 30, 120, 60);
  const b = L.model.newShape(p, slide, 'rect', 220, 30, 80, 40);
  a.lockAspect = true;
  slide.shapes = [a,b];
  const initial = await save(p);
  assert.match(await xml(initial), /spLocks noChangeAspect="1"/);
  const reopened = await read(initial), [ra, rb] = reopened.slides[0].shapes;
  assert.equal(ra.lockAspect, true);
  assert.ok(!rb.lockAspect);
  ra.lockAspect = false;
  rb.lockAspect = true;
  const edited = await save(reopened);
  const [ea, eb] = (await read(edited)).slides[0].shapes;
  assert.equal(ea.lockAspect, false);
  assert.equal(eb.lockAspect, true);
  assert.deepEqual([ea.x, ea.y, ea.w, ea.h, ea.fill.c], [20,30,120,60,'accent1']);
});
