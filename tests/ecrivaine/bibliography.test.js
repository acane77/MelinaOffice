const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const publicDir = process.env.MELINA_TEST_PUBLIC || path.resolve(__dirname, '../../public');

globalThis.window = globalThis;
for (const file of ['core', 'xml', 'zip', 'opc', 'opc-order', 'dml']) require(path.join(publicDir, 'common', file + '.js'));
for (const file of ['dmodel', 'ops', 'preserve', 'docx-read', 'docx-write', 'rtf']) require(path.join(publicDir, 'ecrivaine/js', file + '.js'));
L.xml = { parse: text => L.xmlTree.parse(text, { strict: true }) };
L.t ||= s => s;
L.N ||= s => s;
L.panes = { task: { register() {} } };
L.ed = {
  collapsed: () => true,
  deleteSelection() { return this.sel.f; },
  refocus() {},
  edit(label, fn) { return L.D.tx(label, () => { const end = fn(); if (end) this.sel = { a: end, f: end }; }); },
};
for (const file of ['fields', 'bibliography-data', 'bibliography', 'bibliography-format', 'bibliography-ui']) {
  require(path.join(publicDir, 'ecrivaine/js', file + '.js'));
}

const { D, ed: E, opc: K, bibliography: C, bibliographyData: N } = L;
const sample = (tag = 'Lee24', last = 'Lee', title = 'Tides') => ({
  tag, type: 'Book', guid: '{E6A17EAB-6E7C-49F7-980B-17FD799E9F7B}', lcid: '1033', placeholder: false,
  fields: { 'role:Author': { names: [{ first: 'Alex', last }] }, Title: title, City: 'Boston', Publisher: 'Harbor Press', Year: '2024' },
});
function newDoc(...sources) {
  const d = D.newDoc();
  d.main.blocks = [D.para()];
  d.bibliography = { style: 'apa', sources };
  D.doc = d;
  D.resetHistory();
  D.reindex(d);
  const at = D.pos(d.main.blocks[0], 0);
  E.sel = { a: at, f: at };
  return d;
}
const plain = runs => runs.map(r => r.text).join('');
const bytes = async blob => new Uint8Array(await blob.arrayBuffer());
const partOf = (pkg, owner, type) => pkg.rels(owner).find(r => r.type.endsWith('/' + type))?.part;
const bibPart = pkg => partOf(pkg, pkg.main, 'customXml');

test('Word citations keep switches per source, source renames and copy collisions', () => {
  const d = newDoc(sample('Lee24'), sample('Fox24', 'Fox', 'Storms'));
  const field = D.item('fb', { instr: ' CITATION Lee24 \\l 1033 \\p "12–14" \\m Fox24 \\n \\p 53 ' });
  d.main.blocks[0].runs = [field];
  const parsed = C.citation(field.instr);
  assert.equal(parsed[1].tag, 'Fox24');
  assert.deepEqual(parsed[1].switches, [{ sw: '\\n', arg: undefined }, { sw: '\\p', arg: '53' }]);
  assert.deepEqual(C.citation(C.instruction(parsed)), parsed);
  assert.equal(plain(C.formatCitation(d, field.instr)), '(Lee, 2024, pp. 12–14; 2024, p. 53)');
  D.tx('Edit source', () => {
    C.change(d).sources[1].tag = 'Fox Revised';
    C.rename(d, 'Fox24', 'Fox Revised');
  });
  assert.equal(C.citation(field.instr)[1].tag, 'Fox Revised');
  const copy = D.para([D.item('fb', { instr: field.instr })]);
  const sources = C.clipboard(d, [copy]);
  assert.equal(sources.length, 2);
  const other = newDoc(sample('Lee24', 'Other', 'Different work'));
  D.tx('Paste source', () => C.paste(other, [copy], sources));
  assert.deepEqual(C.citation(copy.runs[0].instr).map(c => c.tag), ['Lee241', 'Fox Revised']);
  assert.equal(C.source(other, 'Lee241').fields.Title, 'Tides');
  D.undo();
  assert.equal(other.bibliography.sources.length, 1);
});

test('all source types and styles have default fields and produce an entry', () => {
  assert.equal(N.styles.length, 12);
  assert.equal(Object.keys(N.sources).length, 17);
  for (const [type, config] of Object.entries(N.sources)) {
    const d = newDoc({ ...sample(), type });
    assert.equal(config.defaults.length, N.styles.length);
    for (const [index, style] of N.styles.entries()) {
      assert.ok(config.defaults[index].every(i => config.fields[i]), type + ' ' + style.id);
      d.bibliography.style = style.id;
      assert.ok(plain(C.formatCitation(d, 'CITATION Lee24')).length);
      assert.match(plain(C.bibliographyEntries(d)[0]), /Tides/);
    }
  }
});

test('insertion writes native fields and a source store, and opening and editing the saved file preserves its identities', async () => {
  const d = newDoc(sample(), { ...sample('Fox24', 'Fox', 'Storms'), guid: '{442B6C3F-C0FE-4508-BFDD-9D8BE58DADEC}' });
  C.insertCitation('Lee24');
  assert.equal(D.ptext(d.main.blocks[0]), '(Lee, 2024)');
  assert.equal(E.sel.f.o, 11);
  C.insertBibliography('Works Cited');
  const contents = d.main.blocks.map(p => D.ptext(p)).join('\n');
  assert.match(contents, /Tides.*Harbor Press/);
  assert.doesNotMatch(contents, /Storms/);
  const fields = [...C.fields(d)];
  assert.deepEqual(fields.map(f => D.fieldType(f.it.instr)), ['CITATION', 'BIBLIOGRAPHY']);
  const data = await bytes(await L.docx.write(d));
  const pkg = await K.open(data);
  const item = bibPart(pkg), props = partOf(pkg, item, 'customXmlProps');
  assert.ok(item && props);
  assert.match(pkg.text(pkg.main), /<w:citation\s*\/>/);
  assert.match(pkg.text(pkg.main), /<w:bibliography\s*\/>/);
  assert.match(pkg.text(pkg.main), /BIBLIOGRAPHY \\m Lee24/);
  const { doc: reopened } = await L.docx.read(data);
  assert.deepEqual(reopened.bibliography.sources.map(s => s.tag), ['Lee24', 'Fox24']);
  assert.ok([...C.fields(reopened)].every(f => !f.it.lock));
  const unchanged = await K.open(await bytes(await L.docx.write(reopened)));
  assert.equal(unchanged.text(item), pkg.text(item));
  D.doc = reopened;
  D.reindex(reopened);
  D.tx('Change citation style and source', () => {
    const state = C.change(reopened);
    state.style = 'ieee';
    state.sources[0].fields.Title = 'Coastal Tides';
    C.refresh(reopened);
  });
  const next = await K.open(await bytes(await L.docx.write(reopened)));
  assert.equal(bibPart(next), item);
  assert.equal(next.text(props), pkg.text(props));
  assert.match(next.text(item), /IEEE2006OfficeOnline\.xsl/);
  assert.match(next.text(item), /Coastal Tides/);
  assert.match(next.text(next.main), /\[1\]/);
  assert.match(next.text(next.main), /<w:bibliography\s*\/>/);
  const exported = await L.rtf.write(reopened);
  assert.match(exported, /Coastal Tides/);
  assert.doesNotMatch(exported, /CITATION|BIBLIOGRAPHY/);
});

test('an incomplete source stays editable across a save without entering the bibliography', async () => {
  const d = newDoc({ ...sample('Pending'), placeholder: true, fields: {} });
  C.insertCitation('Pending');
  assert.equal(D.ptext(d.main.blocks[0]), '(Pending)');
  assert.equal(C.bibliographyEntries(d).length, 0);
  const data = await bytes(await L.docx.write(d));
  const saved = await K.open(data);
  assert.doesNotMatch(saved.text(bibPart(saved)), /<b:Placeholder[ >]/);
  const { doc: reopened } = await L.docx.read(data);
  assert.equal(C.source(reopened, 'Pending').placeholder, true);
  D.doc = reopened;
  D.reindex(reopened);
  D.tx('Complete source', () => {
    C.change(reopened).sources[0] = sample('Pending');
    C.refresh(reopened);
  });
  assert.equal(D.ptext(reopened.main.blocks[0]), '(Lee, 2024)');
  assert.equal(C.bibliographyEntries(reopened).length, 1);
});
