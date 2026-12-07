const test = require('node:test');
const assert = require('node:assert/strict');
globalThis.window = globalThis;
require('../../public/common/core.js');
require('../../public/ecrivaine/js/jpfind.js');
const J = L.jpFind;

function only(k) {
  const o = {};
  for (const key of Object.keys(J.DEFAULTS)) o[key] = false;
  if (k) o[k] = true;
  return o;
}
const same = (a, b, o) => assert.equal(J.fold(a, o).s, J.fold(b, o).s, JSON.stringify([a, b]));
const diff = (a, b, o) => assert.notEqual(J.fold(a, o).s, J.fold(b, o).s, JSON.stringify([a, b]));

test('each Japanese Find option equates one distinction and leaves the others', () => {
  same('A', 'a', only('case'));
  same('Ａ', 'ａ', only('case'));
  diff('Ａ', 'A', only('case'));
  diff('Ａ', 'a', only('case'));

  same('Ａ', 'A', only('byte'));
  same('ａ', 'a', only('byte'));
  diff('A', 'a', only('byte'));
  same('ｱ', 'ア', only('byte'));
  same('\uFF76\uFF9E', 'ガ', only('byte'));
  same('１２３', '123', only('byte'));

  same('あ', 'ア', only('hiragana'));
  same('ゔ', 'ヴ', only('hiragana'));
  diff('ー', 'あ', only('hiragana'));
  diff('あ', 'ア', only());

  same('ゐ', 'い', only('oldKana'));
  same('ゑ', 'え', only('oldKana'));
  same('ヰ', 'イ', only('oldKana'));
  diff('を', 'お', only('oldKana'));

  same('きゃ', 'きや', only('small'));
  same('がっこう', 'がつこう', only('small'));
  diff('きゃ', 'きや', only());

  same('バ', 'ヴァ', only('bv'));
  same('ハ', 'ファ', only('bv'));
  same('ば', 'ゔぁ', only('bv'));
  diff('ビ', 'ヴィ', only('bv'));

  same('じ', 'ぢ', only('dz'));
  same('ず', 'づ', only('dz'));
  same('ジ', 'ヂ', only('dz'));
  diff('じ', 'ず', only('dz'));

  same('チ', 'ティ', only('tc'));
  same('チ', 'ツィ', only('tc'));
  same('ジ', 'ディ', only('tc'));
  same('ち', 'てぃ', only('tc'));
  diff('チ', 'ジ', only('tc'));

  same('セ', 'シェ', only('zj'));
  same('ゼ', 'ジェ', only('zj'));
  diff('セ', 'ゼ', only('zj'));

  same('ヒュ', 'イュ', only('hf'));
  same('ビュ', 'ヴュ', only('hf'));
  diff('ひゆ', 'いゆ', only('hf'));

  same('ピアノ', 'ピヤノ', only('ay'));
  same('クリア', 'クリヤ', only('ay'));
  diff('ヤマト', 'アマト', only('ay'));

  same('テキスト', 'テクスト', only('kiku'));
  diff('きく', 'くく', only('kiku'));

  same('-', '－', only('dash'));
  same('-', 'ー', only('dash'));
  same('ｰ', 'ー', only('dash'));
  diff('と-', 'とう', only('dash'));

  same('コンピュータ', 'コンピューター', only('vowel'));
  same('とうきょう', 'とーきょー', only('vowel'));
  same('とうきょう', 'とおきょお', only('vowel'));
  diff('えい', 'え', only('vowel'));
  diff('英語', 'えご', only('vowel'));

  same('人々', '人人', only('iteration'));
  same('こゝ', 'ここ', only('iteration'));
  same('かゞ', 'かが', only('iteration'));
  diff('人々', '人口', only('iteration'));

  same('国', '國', only('kanji'));
  same('学', '學', only('kanji'));
  same('高', '髙', only('kanji'));
  same('吉', '𠮷', only('kanji'));
  same('辺', '邊', only('kanji'));
  same('辺', '邉', only('kanji'));
  diff('国', '日', only('kanji'));

  same('あ、い', 'あ。い', only('punct'));
  same('あ、い', 'あ,い', only('punct'));
  diff('あい', 'あ、い', only('punct'));

  same('あ い', 'あ　い', only('space'));
  same('あ い', 'あ\tい', only('space'));
  diff('あい', 'あ い', only('space'));
});

test('the default options match the words Word shows, and a closed set does not fold', () => {
  same('ピアノ', 'ピヤノ');
  same('テキスト', 'テクスト');
  same('コンピュータ', 'コンピューター');
  same('とうきょう', 'とおきょお');
  diff('えい', 'え');
  diff('ピアノ', 'ピヤノ', only());
  assert.equal(J.fold('ピアノ', only()).s, 'ピアノ');
});

test('a shorter folded word still covers the original characters', () => {
  assert.deepEqual(J.spans('xヴァy', 'バ', only('bv')), [[1, 3]]);
  assert.deepEqual(J.spans('人々', '人人', only('iteration')), [[0, 2]]);
  assert.deepEqual(J.spans('あー', 'あ', only('vowel')), [[0, 2]]);
  assert.deepEqual(J.spans('あい', 'あ、い', only('punct')), []);
});

test('the switch stays off until it is set, and then file search uses the fold', () => {
  L.app = { opts: {} };
  assert.equal(J.soundsOn(), false);
  assert.deepEqual(J.hits('ピヤノ', 'ピアノ'), []);
  assert.deepEqual(J.hits('Hello', 'hello'), [[0, 5]]);
  L.app.opts.jpSounds = true;
  assert.equal(J.soundsOn(), true);
  assert.deepEqual(J.hits('ピヤノ', 'ピアノ'), [[0, 3]]);
  L.app.opts.jpSounds = false;
  assert.equal(J.soundsOn(), false);
  assert.deepEqual(J.hits('Hello', 'HELLO', { matchCase: true }), []);
  L.N = (s) => s;
  require('../../public/ecrivaine/js/dmodel.js');
  require('../../public/ecrivaine/js/find.js');
  const D = L.D;
  D.doc = D.newDoc();
  D.doc.main.blocks[0].runs = [D.text('ピヤノとテキスト')];
  L.app.opts.jpSounds = true;
  assert.equal(L.find.all({ text: 'ピアノ', jpSounds: true }).matches[0].m[0], 'ピヤノ');
  assert.equal(L.find.all({ text: 'テクスト', jpSounds: true }).matches[0].m[0], 'テキスト');
  assert.equal(L.find.all({ text: 'ピアノ', jpSounds: false }).matches.length, 0);
  L.app.opts.jpSounds = false;
  assert.equal(L.find.all({ text: 'ピアノ', jp: true }).matches[0].m[0], 'ピヤノ');
});
