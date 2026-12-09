const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const publicDir = process.env.MELINA_TEST_PUBLIC || path.resolve(__dirname, '../../public');

globalThis.window = globalThis;
for (const file of ['common/core.js', 'common/xml.js', 'common/opc.js', 'common/opc-order.js',
  'ecrivaine/js/dmodel.js', 'ecrivaine/js/preserve.js', 'ecrivaine/js/docx-write.js']) require(path.join(publicDir, file));

const { D, docx: W, opc: K, preserve: P } = L;
const allow = 'allowHyphenationAtTrackBottom', moveLine = 'useWord2013TrackBottomHyphenation';
const compatXML = (entries) => `<w:settings xmlns:w="${K.NS.w}">${entries}</w:settings>`;
const settings = xml => K.parse(xml).children.find(e => e.localName === 'compat');

test('track-bottom hyphenation distinguishes absent, explicit off, and Word extension settings', () => {
  assert.equal(D.layoutOn({}, allow), false);
  assert.equal(D.layoutOn({}, moveLine), true);
  assert.equal(D.layoutOn({ layout: { [moveLine]: false } }, moveLine), false);
  assert.equal(D.layoutValue({ compatXML: W.compatEntry(moveLine, false) }, moveLine), false);
  assert.equal(D.layoutValue({ compatXML: `<w:compatSetting w:name="${moveLine}" w:uri="urn:other" w:val="0"/>` }, moveLine), undefined);
  const xml = settings(compatXML(W.compatXML({ compat: 15, layout: { [moveLine]: false, spaceForUL: true } })));
  assert.deepEqual(xml.children.map(W.compatKey), ['spaceForUL', 'compatibilityMode', moveLine]);
  assert.equal(xml.children[2].getAttribute('w:val'), '0');
});

test('editing a layout flag only replaces its setting and inserts legacy flags in schema order', () => {
  const source = 'word/settings.xml';
  const uri = 'http://schemas.microsoft.com/office/word';
  const key = el => el.localName !== 'compatSetting' ? el.localName
    : el.getAttributeNS(K.NS.w, 'uri') === uri ? el.getAttributeNS(K.NS.w, 'name') : null;
  const original = `<wx:settings xmlns:wx="${K.NS.w}"><wx:compat data-owner="original">
    <wx:noLeading wx:val='on'/>
    <wx:ulTrailSpace wx:val="0"/>
    <wx:compatSetting wx:name="compatibilityMode" wx:uri="${uri}" wx:val="15"/>
    <wx:compatSetting wx:name="${moveLine}" wx:uri="urn:another-vendor" wx:val="1"/>
  </wx:compat></wx:settings>`;
  const before = { compat: 15, layout: { ulTrailSpace: false } };
  const after = { ...before, layout: { ulTrailSpace: true, spaceForUL: true, [moveLine]: false } };
  const writer = { pkg: { id: 'example', xml: () => K.parse(original) }, emit: record => record.xml };
  const regenerated = compatXML(`<w:compat><w:spaceForUL/><w:ulTrailSpace/>
    <w:compatSetting w:name="compatibilityMode" w:uri="${uri}" w:val="15"/>
    <w:compatSetting w:name="${moveLine}" w:uri="${uri}" w:val="0"/></w:compat>`);
  const result = P.merge({ settings: after, keep: { values: { settings: before } } },
    source, source, regenerated, writer);
  assert.match(result, /data-owner="original"/);
  assert.match(result, /<wx:noLeading wx:val='on'\/>/);
  assert.match(result, /wx:uri="urn:another-vendor" wx:val="1"/);
  assert.match(result, /<wx:compatSetting wx:name="compatibilityMode"/);
  assert.deepEqual(settings(result).children.map(key), ['noLeading', 'spaceForUL', 'ulTrailSpace', 'compatibilityMode', null, moveLine]);
});

test('layout options participate in document undo and redo without overriding an omitted default', () => {
  const doc = D.newDoc();
  D.doc = doc;
  D.resetHistory();
  D.tx('Layout Options', () => {
    D.touchKey(doc, 'settings');
    doc.settings.layout = { [moveLine]: false };
  });
  assert.equal(D.layoutOn(doc.settings, moveLine), false);
  assert.ok(D.undo());
  assert.equal(D.layoutValue(doc.settings, moveLine), undefined);
  assert.ok(D.redo());
  assert.equal(D.layoutValue(doc.settings, moveLine), false);
});
