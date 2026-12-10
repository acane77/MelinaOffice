import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import vm from 'node:vm';

const source = process.env.BROWSER_SAVE_TEST_REV
  ? execFileSync('git', ['show', process.env.BROWSER_SAVE_TEST_REV + ':public/common/suite.js'], { encoding: 'utf8' })
  : readFileSync(new URL('../public/common/suite.js', import.meta.url), 'utf8');

function page(host) {
  const records = new Map();
  const timers = new Map();
  const downloads = [];
  const commands = new Map();
  let rejected = false;
  let nextTimer = 0;
  const db = {
    transaction() {
      const trans = { objectStore: () => store };
      // Event handlers run asynchronously and requests added by an onsuccess
      // handler finish before the transaction's completion event.
      let pending = 0;
      const request = (read) => {
        const req = {};
        pending++;
        queueMicrotask(() => {
          if (rejected) { trans.onabort(); return; }
          req.result = read();
          req.onsuccess?.();
          if (!--pending) trans.oncomplete();
        });
        return req;
      };
      const store = {
        get: (key) => request(() => structuredClone(records.get(key))),
        getAll: () => request(() => structuredClone([...records.values()])),
        put: (entry) => request(() => records.set(entry.key, structuredClone(entry))),
        delete: (key) => request(() => records.delete(key)),
      };
      return trans;
    },
  };
  const L = {
    ui: { cmd: (id, entry) => commands.set(id, entry) },
    opc: { noticeLosses: (doc, entries) => entries.filter((entry) => entry.notify) },
    saveFile: async (name, file, options) => { downloads.push({ name, text: await file.text(), options }); return 'saved'; },
  };
  const context = {
    __VO_HOST__: host && { kind: host, platform: 'macos' },
    __TAURI_INTERNALS__: host === 'desktop' ? {} : undefined,
    L, Blob, File, URL, URLSearchParams, Event, CustomEvent, performance, console,
    navigator: {}, document: {
      currentScript: { src: 'http://localhost/common/suite.js' },
      documentElement: { dataset: {} }, querySelector: () => null,
      addEventListener() {}, execCommand() {},
    },
    location: { search: '' },
    getComputedStyle: () => ({ getPropertyValue: () => '' }),
    addEventListener() {}, dispatchEvent() {},
    indexedDB: { open() { const req = { result: db }; queueMicrotask(() => req.onsuccess()); return req; } },
    setTimeout(fn, delay) { const id = ++nextTimer; timers.set(id, { fn, delay }); return id; },
    clearTimeout(id) { timers.delete(id); },
  };
  context.window = context;
  vm.runInNewContext(source, context);
  const VO = context.VO;
  const hooks = {
    isDirty: (doc) => doc.dirty,
    snapshot: (doc) => new Blob([doc.text]),
    docInfo: (doc) => ({ name: doc.name, lossState: { entries: doc.losses || [], acknowledged: [] } }),
    autoCommit: () => true,
    didAutoSave(doc) { doc.dirty = false; },
    open(file) { hooks.lastOpen = { name: file.name, text: file.text() }; VO.opened(file, hooks.lastOpen); },
  };
  const tick = async () => {
    for (const [id, timer] of timers) {
      if (timer.delay >= 15000) { timers.delete(id); timer.fn(); break; }
    }
    await new Promise(setImmediate);
  };
  return { VO, hooks, downloads, commands, tick, block: () => { rejected = true; } };
}

test('web saves persist, auto-update, reopen, rename and download on request', async () => {
  const { VO, hooks, downloads, commands, tick } = page();
  await VO.attach('ecrivaine', hooks);
  const doc = { name: 'Draft.docx', text: 'one', dirty: true };
  const save = (name, download = false) => VO.writeSaveOutput(name, new Blob([doc.text]), {
    browser: true, download, doc, adopt: true, version: VO.editVersion(doc),
  });
  const callback = () => {};
  VO.addDownloadCommand(callback);
  const cmd = commands.get('saveDownload');
  assert.equal(cmd.label, 'Save and &Download...');
  assert.equal(cmd.key, 'Ctrl+Shift+S');
  assert.equal(cmd.icon, undefined);
  assert.equal(cmd.run, callback);

  VO.changed(doc);
  await tick();
  const [draft] = await VO.recent.list();
  assert.equal(draft.file, null);
  assert.equal(await draft.draft.file.text(), 'one');

  assert.equal(await save(doc.name), 'saved');
  const [saved] = await VO.recent.list();
  assert.equal(saved.draft, null);
  assert.equal(downloads.length, 0);
  assert.equal((await VO.recent.list()).length, 1);
  doc.text = 'two';
  VO.changed(doc);
  await tick();
  assert.equal(await (await VO.recent.get(saved.key)).file.text(), 'two');
  assert.equal(doc.dirty, false);
  await VO.openRecent(saved.key);
  assert.equal(await hooks.lastOpen.text, 'two');

  doc.text = 'three';
  doc.dirty = true;
  doc.losses = [{ notify: true }];
  VO.changed(doc);
  await tick();
  const withDraft = await VO.recent.get(saved.key);
  assert.equal(await withDraft.file.text(), 'two');
  assert.equal(await withDraft.draft.file.text(), 'three');
  assert.equal(doc.dirty, true);

  assert.equal(await save('Final.docx', true), 'saved');
  assert.deepEqual(downloads, [{ name: 'Final.docx', text: 'three', options: undefined }]);
  const all = await VO.recent.list();
  assert.deepEqual(Array.from(all, (entry) => entry.name).sort(), ['Draft.docx', 'Final.docx']);
  assert.equal((await VO.recent.get(saved.key)).draft, null);
});

test('edits made during a browser save still get saved by autosave', async () => {
  const { VO, hooks, tick } = page();
  await VO.attach('matheuse', hooks);
  const doc = { name: 'Budget.xlsx', text: 'first edit', dirty: true };
  VO.changed(doc);
  const version = VO.editVersion(doc);
  const blob = new Blob([doc.text]);
  assert.ok(VO.beginBrowserSave(doc));

  doc.text = 'second edit';
  VO.changed(doc);
  await tick();
  assert.equal((await VO.recent.list()).length, 0);
  await VO.writeSaveOutput(doc.name, blob, { browser: true, doc, adopt: true, version });
  VO.endBrowserSave(doc);
  const [entry] = await VO.recent.list();
  assert.equal(await entry.file.text(), 'first edit');
  await tick();
  assert.equal(await (await VO.recent.get(entry.key)).file.text(), 'second edit');
  assert.equal(doc.dirty, false);
});

test('the download command remains available when browser storage fails', async () => {
  const { VO, hooks, downloads, block } = page();
  await VO.attach('oratrice', hooks);
  block();
  const doc = { dirty: true }, blob = new Blob(['slides']);
  const options = { browser: true, doc, adopt: true, version: 0 };
  await assert.rejects(VO.writeSaveOutput('Slides.pptx', blob, options));
  assert.equal(downloads.length, 0);
  await assert.rejects(VO.writeSaveOutput('Slides.pptx', blob, { ...options, download: true }));
  assert.equal(downloads.length, 1);
  assert.equal(doc.dirty, true);
});

test('desktop and VS Code keep their own save destinations and shortcuts', async () => {
  for (const host of ['desktop', 'vscode']) {
    const { VO, downloads, commands } = page(host);
    assert.equal(VO.host.kind, host);
    VO.addDownloadCommand(() => {});
    assert.equal(commands.size, 0);
    await VO.writeSaveOutput('Budget.xlsx', new Blob(['sheet']), { folder: 'chosen' });
    assert.equal(downloads[0].options.folder, 'chosen');
  }
});
