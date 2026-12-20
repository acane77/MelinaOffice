/* Current Document macros and All templates and documents. */
const test = require('node:test');
const assert = require('node:assert/strict');
const { boot } = require('./vb-boot.js');

const bookSrc = 'Public Sub Fill()\n  ActiveSheet.Range("A1").Value = "from book"\nEnd Sub\n';
const allSrc = 'Public Sub Fill()\n  ActiveSheet.Range("A1").Value = "from all"\nEnd Sub\n';

test('workbook macros and the browser-wide list stay separate', { timeout: 120000 }, async () => {
  await boot();
  if (!L.t) L.t = (s, ...args) => s.replace(/\{(\d+)\}/g, (_, i) => (args[i] != null ? String(args[i]) : ''));
  require('../../public/common/xml.js');
  require('../../public/common/opc.js');
  require('../../public/common/macros.js');
  L.ui = { msg: async () => 0 };
  require('../../public/matheuse/js/macros.js');
  const wb = new L.model.Workbook();
  wb.addSheet('Sheet1');
  L.app = { books: [{ wb: wb, name: 'Book1' }], cur: 0 };
  wb.extra.vba = new Uint8Array([1]);
  assert.equal(L.macros.commit('Fill', bookSrc), true);
  L.nativeMacros.setTrusted(wb,true);
  await L.macros.run('Fill');
  assert.equal(L.dom.Application.ActiveSheet.Range('A1').Value, 'from book');
  assert.deepEqual(L.macroHost.names('document'), ['Fill']);
  assert.deepEqual(L.macroHost.names('all'), []);

  const bag = new Map();
  global.localStorage = {
    getItem(k) { return bag.has(k) ? bag.get(k) : null; },
    setItem(k, v) { bag.set(k, String(v)); },
    removeItem(k) { bag.delete(k); },
  };
  assert.equal(L.macros.commit('Fill', allSrc, { store: 'all' }), true);
  await L.macros.run('Fill', 'all');
  assert.equal(L.dom.Application.ActiveSheet.Range('A1').Value, 'from all');
  await L.macros.run('Fill');
  assert.equal(L.dom.Application.ActiveSheet.Range('A1').Value, 'from book');
  assert.deepEqual(L.macroHost.names('all'), ['Fill']);
  assert.equal(L.macroHost.describe('Fill', 'all').indexOf('Macro created') >= 0, true);

  const xml = L.macros.serialize([{ name: 'A&B', source: 'x < y & z\n', created: '2026-10-22', author: 'Matheuse' }]);
  const back = L.macros.parse(xml);
  assert.equal(back[0].name, 'A&B');
  assert.equal(back[0].source, 'x < y & z\n');
  try { localStorage.removeItem('melinaoffice.matheuse.allMacros'); } catch (e) { /* the list is already gone */ }
  assert.equal(await evalVB6('scratch = 7'), undefined);
  const host = L.vb.current();
  const bad = 'Sub Main(\nEnd Sub';
  const good = 'Sub Main()\nEnd Sub\n';
  for (const compiled of [host.compileIde(bad), host.compileScript(bad), host.compileDraft([{ name: 'Hello', source: bad }])]) {
    assert.equal(compiled.valid, false);
    assert.ok(compiled.diagnostics.length);
    assert.ok(compiled.diagnostics[0].line >= 1);
    assert.ok(compiled.diagnostics[0].message);
    assert.equal(host.script || null, null);
  }
  assert.equal(host.compileIde(good).valid, true);
  assert.equal(host.compileScript(good).valid, true);
  assert.equal(host.script || null, null);
  assert.equal(await evalVB6('?scratch'), 7);
});
