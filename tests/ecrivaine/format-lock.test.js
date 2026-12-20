const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const publicDir = process.env.MELINA_TEST_PUBLIC || path.resolve(__dirname, '../../public');
globalThis.window = globalThis;
for (const f of ['core','xml','zip','opc','opc-order','dml','geometry']) require(path.join(publicDir, 'common', f + '.js'));
L.xml = { parse: text => L.xmlTree.parse(text, { strict: true }) };
L.N = s => s;
for (const f of ['dmodel','ops','preserve','preserve-drawing','docx-read','docx-write']) require(path.join(publicDir, 'ecrivaine/js', f + '.js'));
const { D, opc: K } = L;
const save = async d => new Uint8Array(await (await L.docx.write(d)).arrayBuffer());
const reopen = async data => (await L.docx.read(data)).doc;

test('shape aspect lock saves, reopens, and can be cleared without changing its drawing', async () => {
  const d = D.newDoc();
  const shape = D.item('shape', { geom: 'rect', w: 100, h: 60, fill: { t: 'solid', c: '#123456' }, line: { t: 'none' }, lockAspect: true });
  d.main.blocks = [D.para([shape])];
  const data = await save(d), p = await K.open(data);
  assert.match(p.text(p.main), /graphicFrameLocks[^>]*noChangeAspect="1"/);
  const read = await reopen(data), it = read.main.blocks[0].runs.find(x => x.t === 'shape');
  assert.equal(it.lockAspect, true);
  it.lockAspect = false;
  const again = await save(read), q = await K.open(again);
  assert.match(q.text(q.main), /graphicFrameLocks[^>]*noChangeAspect="0"/);
  const reopened = (await reopen(again)).main.blocks[0].runs.find(x => x.t === 'shape');
  assert.equal(reopened.lockAspect, false);
  assert.deepEqual([reopened.w, reopened.h, reopened.fill.c], [100, 60, '#123456']);
});
