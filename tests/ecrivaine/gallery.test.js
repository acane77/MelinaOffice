const test = require('node:test');
const assert = require('node:assert/strict');
globalThis.window = globalThis;
require('../../public/common/core.js');
require('../../public/ecrivaine/js/dmodel.js');
const { D } = L;

test('a new document galleries its quick paragraph and character styles, in the fallback order', () => {
  const ids = D.galleryStyles(D.newDoc());
  assert.deepEqual(ids, ['Normal', 'Heading1', 'Heading2', 'Heading3', 'Title', 'Subtitle', 'Emphasis', 'Strong', 'Caption']);
});

test('a style with uiPriority sorts by that, ahead of the fallback', () => {
  const doc = D.newDoc();
  doc.styles.Caption.prio = 1;
  doc.styles.Normal.prio = 5;
  const ids = D.galleryStyles(doc);
  assert.ok(ids.indexOf('Caption') < ids.indexOf('Normal'));
  assert.ok(ids.indexOf('Normal') < ids.indexOf('Heading1'));
});

test('clearing q, hiding, or sameAs takes a style out; other types stay out', () => {
  const doc = D.newDoc();
  doc.styles.Emphasis.q = false;
  doc.styles.Strong.hidden = true;
  doc.styles.Subtitle.sameAs = 'Title';
  doc.styles.NoList.q = true;
  doc.styles.Aardvark = { id: 'Aardvark', name: 'Aardvark', type: 'paragraph', q: true };
  doc.styles.Zebra = { id: 'Zebra', name: 'Zebra', type: 'paragraph', q: true };
  const ids = D.galleryStyles(doc);
  assert.ok(!ids.includes('Emphasis'));
  assert.ok(!ids.includes('Strong'));
  assert.ok(!ids.includes('Subtitle'));
  assert.ok(!ids.includes('NoList'));
  assert.ok(ids.indexOf('Caption') < ids.indexOf('Aardvark'));
  assert.ok(ids.indexOf('Aardvark') < ids.indexOf('Zebra'));
});
