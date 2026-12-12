const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const publicDir = process.env.MELINA_TEST_PUBLIC || path.resolve(__dirname, '../../public');

globalThis.window = globalThis;
for (const file of ['core', 'xml', 'zip', 'opc', 'opc-order', 'dml']) require(path.join(publicDir, 'common', file + '.js'));
L.xml = { parse: text => L.xmlTree.parse(text, { strict: true }) };
L.N = text => text;
for (const file of ['dmodel', 'ops', 'preserve', 'docx-read', 'docx-write', 'render']) require(path.join(publicDir, 'ecrivaine/js', file + '.js'));

const { D, O, R, docx: Word } = L;
const features = { ligatures: 'standardContextual', numForm: 'oldStyle', numSpacing: 'tabular', stylisticSets: [1, 4], cntxtAlts: true };
const selectedFeatures = r => Object.fromEntries(Object.keys(features).map(key => [key, r[key]]));
const save = async d => new Uint8Array(await (await Word.write(d)).arrayBuffer());
const reopen = async d => (await Word.read(await save(d))).doc;

test('OpenType settings render and round-trip in both styles and direct formatting', async () => {
  const d = D.newDoc();
  d.styles.Normal.rPr = { ...d.styles.Normal.rPr, ...features };
  d.main.blocks = [D.para([D.text('office 0123', { ...features, ligatures: 'none', stylisticSets: [], cntxtAlts: false })])];
  const reopened = await reopen(d);
  assert.equal(reopened.settings.enableOpenTypeFeatures, true);
  assert.deepEqual(selectedFeatures(reopened.styles.Normal.rPr), features);
  const [p] = reopened.main.blocks;
  const r = D.rProps(reopened, p, p.runs[0]);
  assert.deepEqual(selectedFeatures(r), { ...features, ligatures: 'none', stylisticSets: [], cntxtAlts: false });
  assert.match(R.runCSS(features), /font-feature-settings:"liga" 1, "clig" 1, "hlig" 0, "dlig" 0, "onum", "tnum", "ss01", "ss04", "calt" 1/);
  assert.match(R.runCSS(r), /font-feature-settings:"liga" 0, "clig" 0, "hlig" 0, "dlig" 0, "onum", "tnum", "calt" 0/);
});

test('editing one OpenType setting preserves the other features and legacy animation', async () => {
  const d = D.newDoc();
  d.main.blocks = [D.para([D.text('office 0123', { ...features, effect: 'shimmer' })])];
  D.doc = await reopen(d);
  const [p] = D.doc.main.blocks;
  O.setRunProps(D.pos(p, 0), D.pos(p, 6), { numSpacing: 'proportional' });
  const updated = await reopen(D.doc);
  const runs = updated.main.blocks[0].runs;
  assert.deepEqual(runs.map(r => r.text), ['office', ' 0123']);
  assert.deepEqual(selectedFeatures(runs[0].rPr), { ...features, numSpacing: 'proportional' });
  assert.deepEqual(selectedFeatures(runs[1].rPr), features);
  assert.ok(runs.every(r => r.rPr.effect === 'shimmer'));
});
