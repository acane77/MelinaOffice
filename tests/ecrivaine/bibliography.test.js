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
for (const file of ['fields', 'bibliography-gbt7714', 'bibliography-data', 'bibliography', 'bibliography-format', 'bibliography-ui']) {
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
  assert.equal(N.styles.length, 14);
  const builtIn = N.styles.filter(style => !L.gbt7714.supports(style.id));
  assert.equal(Object.keys(N.sources).length, 17);
  for (const [type, config] of Object.entries(N.sources)) {
    const d = newDoc({ ...sample(), type });
    assert.equal(config.defaults.length, builtIn.length);
    for (const [index, style] of builtIn.entries()) {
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

test('GB/T 7714—2025 numbers sources by first citation and puts locators outside the brackets', () => {
  const d = newDoc(sample('unused'), sample('first'), sample('second'), sample('third'));
  const g = L.gbt7714;
  d.bibliography.style = g.numeric;
  for (const tag of ['third', 'first', 'second']) C.insertCitation(tag);
  const refs = String.raw`CITATION third \m first \m second`;
  assert.equal(plain(C.formatCitation(d, refs)), '[1-3]');
  const locator = C.formatCitation(d, String.raw`CITATION third \p "8–10"`);
  assert.equal(plain(locator), '[1]8-10');
  assert.equal(C.blocksToRuns(locator)[1].rPr.vert, 'superscript');
  assert.deepEqual(C.bibliographyEntries(d).map(plain), [
    '[1] Lee A. Tides[M]. Boston: Harbor Press, 2024.',
    '[2] Lee A. Tides[M]. Boston: Harbor Press, 2024.',
    '[3] Lee A. Tides[M]. Boston: Harbor Press, 2024.',
  ]);
});

test('GB/T 7714—2025 groups author–date references and disambiguates the same author and year', () => {
  const d = newDoc(sample('west'), {
    ...sample('second'), lcid: '2052',
    fields: { 'role:Author': { names: [{ last: '王', first: '明' }] }, Title: '竹林研究', Year: '2024' },
  }, {
    ...sample('first'), lcid: '2052',
    fields: { 'role:Author': { names: [{ last: '王', first: '明' }] }, Title: '茶园研究', Year: '2024' },
  });
  d.bibliography.style = L.gbt7714.authorDate;
  assert.equal(plain(C.formatCitation(d, 'CITATION second')), '（王明，2024b）');
  assert.equal(plain(C.formatCitation(d, String.raw`CITATION first \n`)), '（2024a）');
  assert.deepEqual(C.bibliographyEntries(d).map(plain), [
    '王明，2024a. 茶园研究[M].', '王明，2024b. 竹林研究[M].', 'Lee A, 2024. Tides[M]. Boston: Harbor Press.',
  ]);
});

test('GB/T 7714—2025 retains source extensions and its selected mode in DOCX', async () => {
  const g = L.gbt7714;
  const dataset = { ...sample('records'), type: 'Dataset', fields: {
    'role:Author': { corporate: 'Regional Archive' }, Title: 'Census records', Version: 'V2',
    Platform: 'Town Library', PublicationDate: '2025-02-18', AccessDate: '2026-04-03',
    URL: 'https://doi.org/10.5555/records', DOI: '10.5555/records', CSTR: '11111.11.records',
  } };
  const d = newDoc(dataset);
  d.bibliography.style = g.numeric;
  C.insertCitation('records');
  const expected = '[1] Regional Archive. Census records[DS/OL]. V2. Town Library (2025-02-18) [2026-04-03]. https://doi.org/10.5555/records. CSTR:11111.11.records.';
  assert.equal(plain(C.bibliographyEntries(d)[0]), expected);
  const buffer = await bytes(await L.docx.write(d));
  const pkg = await K.open(buffer);
  assert.match(pkg.text(bibPart(pkg)), /<b:SourceType>Misc<\/b:SourceType>/);
  assert.match(pkg.text(bibPart(pkg)), /mc:Ignorable="mobib"/);
  const { doc: reopened } = await L.docx.read(buffer);
  assert.equal(reopened.bibliography.style, g.numeric);
  assert.equal(C.source(reopened, 'records').type, 'Dataset');
  assert.equal(C.source(reopened, 'records').fields.DOI, '10.5555/records');
  assert.equal(plain(C.bibliographyEntries(reopened)[0]), expected);
});

test('GB/T 7714—2025 source forms and entries cover the added types', () => {
  const g = L.gbt7714;
  const codes = { Thesis: 'D', Standard: 'S', Archive: 'A', Map: 'CM', Dataset: 'DS', Preprint: 'PP', Proceedings: 'C', Serial: 'J' };
  for (const [type, code] of Object.entries(codes)) {
    const source = { ...sample(), type };
    const d = newDoc(source);
    d.bibliography.style = g.numeric;
    assert.match(plain(C.bibliographyEntries(d)[0]), new RegExp('Tides\\[(' + code + ')(/OL)?\\]'), type);
    assert.ok(g.form(type, null, true).some(([key]) => key === 'DOI'), type);
  }
  const d = newDoc({ ...sample(), type: 'Standard', fields: { Title: 'Example standard', StandardNumber: 'GB/T 9999—2025' } });
  d.bibliography.style = g.numeric;
  assert.equal(plain(C.bibliographyEntries(d)[0]), '[1] GB/T 9999—2025 Example standard[S].');
  d.bibliography.sources.push({ ...sample('journal'), type: 'JournalArticle', lcid: '2052', fields: {
    'role:Author': { names: [{ last: '林', first: '岚' }] }, Title: '潮间带调查', JournalName: '海岸学报',
    Year: '2025', Volume: '4', Issue: '2', Pages: '8–10',
  } });
  assert.equal(plain(C.bibliographyEntries(d)[1]), '[2] 林岚. 潮间带调查[J]. 海岸学报，2025，4（2）：8-10.');
});
