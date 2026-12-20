// Format pane model transactions without a browser. The controls are represented
// by their value/change interfaces; browser focus and appearance need UI checks.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { execFileSync } from 'node:child_process';

const source = name => process.env.FORMAT_TEST_REV
  ? execFileSync('git', ['show', process.env.FORMAT_TEST_REV + ':public/' + name], { encoding: 'utf8' })
  : fs.readFileSync(new URL('../public/' + name, import.meta.url), 'utf8');

function harness(app, initial) {
  let shapes = initial, dialog, transactions = 0;
  function h(tag, attrs, ...kids) {
    const events = {};
    return { tag, attrs: attrs || {}, value: attrs?.value, kids: kids.flat(Infinity).filter(Boolean), style: { setProperty(k, v) { this[k] = v; } }, textContent: attrs?.text || '',
      append(...children) { this.kids.push(...children.filter(Boolean)); }, setAttribute(k, v) { this.attrs[k] = v; },
      querySelectorAll() { return []; }, contains() { return false; }, addEventListener(type, cb) { events[type] = cb; }, dispatch(type) { events[type]?.(); } };
  }
  function control(value, cb) {
    const c = { value, get: () => c.value, set: v => { c.value = v; }, choose: v => { c.value = v; cb?.(v); }, setDisabled: v => { c.disabled = v; } }; return c;
  }
  const ui = {
    ampHTML: label => label,
    select(items, v, cb) { return Object.assign(control(v, cb), { items }); },
    spin(o) { return control(o.value, o.onChange); },
    check(label, v, cb) { return Object.assign(control(v, cb), { label }); },
    field(label, ctl) { return h('field', { text: label }, ctl); },
    group(label, ...kids) { return h('group', { text: label }, ...kids); },
    button(label, fn, attrs = {}) { return { label, attrs, click: fn, setAttribute(k, v) { attrs[k] = v; } }; },
    colorButton(v, o) { return control(v, o.onChange); },
    tabs(tabs, active) { return { tabs, active }; },
    dialog(o) { dialog = o; },
  };
  const body = h('body'), tp = { title: { firstChild: {} }, el: { hidden: false }, current: '', registry: {},
    register(p) { this.registry[p.id] = p; }, show(id) { this.current = id; this.registry[id].render(body); } };
  const D = { firstPara: b => b[0], para: (runs, pPr) => ({ t: 'p', runs, pPr, rPr: {} }), walk: (tb, cb) => tb.blocks.forEach(cb), touch() {} };
  const L = { h, ui, icons: { get: icon => '<svg data-ico=' + icon + '></svg>' }, round: (n, d) => +n.toFixed(d), panes: { task: tp }, D, N: s => s, t: s => s, clone: o => o == null ? o : JSON.parse(JSON.stringify(o)), clear: el => { el.kids = []; },
    bus: { on() {} }, pres: { W: 720, H: 540 },
    geom: { isLine: x => x === 'line' }, dlg: { len: (v, o) => control(v, o.onChange), fillPicker: (v, mode, cb) => control(v, cb), DASHES: [['solid','Solid']] },
    model: { canRotate: () => true, scaleGroup() {} },
    drawing: { selectedItem: () => shapes[0], takesText: it => it.t === 'shape' && !it.wordart, fillCSS: () => '', modifySelected(label, fn) { transactions++; fn(shapes[0]); },
      WRAPS: [['inline','In Line with Text'], ['square','Square']], setWrap(it, wrap) { if (wrap === 'inline') delete it.float; else it.float = { wrap }; } },
    ed: { selected: () => shapes, commit(label, fn) { transactions++; fn(); }, find: () => null },
  };
  const cx = vm.createContext({ window: { L }, document: { activeElement: {} }, setTimeout: () => {} });
  vm.runInContext(source('common/format-pane.js'), cx);
  vm.runInContext(source(app + '/js/format-pane.js'), cx);
  const find = (tree, pred) => { if (pred(tree)) return tree; for (const c of tree.kids || []) { const found = find(c, pred); if (found) return found; } };
  const field = (tree, label) => find(tree, el => el.tag === 'field' && el.textContent === label)?.kids[0];
  const button = (label) => find(body, el => el.label === label);
  return { L, body, tp, field, button, get dialog() { return dialog; }, count: () => transactions, select(s) { shapes = s; tp.registry.formatShape.refresh(body); } };
}

test('Word: inline object opens the Layout Size tab; Cancel does not edit; applying a floating position changes only layout', () => {
  const shape = { t: 'shape', geom: 'rect', w: 120, h: 60, fill: { t: 'solid', c: '#112233' } };
  const t = harness('ecrivaine', [shape]);
  t.L.shapeFormat.size();
  assert.equal(t.dialog.title, 'Layout');
  assert.equal(t.dialog.body.active, 2);
  const [position, wrapping, size] = t.dialog.body.tabs.map(x => x.body);
  assert.equal(position.inert, true);
  t.field(size, 'Width').choose(144);
  assert.equal(shape.w, 120);
  assert.equal(t.count(), 0);
  t.field(wrapping, 'Text Wrapping').choose('square');
  assert.equal(position.inert, false);
  t.field(position, 'Absolute position').choose(36);
  t.dialog.buttons[0].onClick();
  assert.equal(shape.w, 144);
  assert.equal(shape.float.wrap, 'square');
  assert.equal(shape.float.posH.off, 36);
  assert.equal(shape.fill.c, '#112233');
  assert.equal(t.count(), 1);
});

test('PowerPoint: Size and Position is a pane; locked height resize updates width; positions are slide coordinates', () => {
  const shape = { type: 'shape', id: 's', x: 72, y: 144, w: 144, h: 72, lockAspect: true, fill: { t: 'solid', c: '#123456' } };
  const t = harness('oratrice', [shape]);
  t.L.shapeFormat.size();
  assert.equal(t.tp.current, 'formatShape');
  assert.equal(t.dialog, undefined);
  assert.equal(t.tp.title.firstChild.textContent, 'Format Shape');
  t.field(t.body, 'Height').choose(2);
  assert.deepEqual([shape.w, shape.h], [288, 144]);
  t.field(t.body, 'Horizontal position').choose(3);
  assert.equal(shape.x, 216);
  assert.equal(shape.y, 144);
  assert.equal(shape.fill.c, '#123456');
  assert.equal(t.count(), 2);
});

test('PowerPoint: shape fill and text fill are different; changing selection invalidates old controls', () => {
  const a = { type: 'shape', w: 144, h: 72, fill: { t: 'solid', c: '#123456' }, tx: { ps: [{ rs: [{ t:'Text', color: '#000000' }] }] } };
  const b = { type: 'image', w: 144, h: 72 };
  const t = harness('oratrice', [a]);
  t.L.shapeFormat.open();
  const tab = t.button('Text Options');
  assert.match(tab.attrs.html, /^<svg.*<span class="tb-lbl">Text Options<\/span>$/);
  assert.equal(t.body.kids[0].attrs.class, 'fmt-nav fmt-nav-group');
  assert.equal(t.body.kids[1].attrs.class, 'fmt-nav fmt-nav-pages');
  assert.equal(tab.attrs['data-tip'], 'Text Options');
  assert.equal(tab.attrs['aria-label'], 'Text Options');
  assert.equal(tab.attrs['aria-selected'], 'false');
  tab.click();
  assert.equal(t.button('Text Options').attrs['aria-selected'], 'true');
  assert.match(t.button('Fill & Line').attrs.html, /fontColor.*<span class="tb-lbl">Fill & Line<\/span>/);
  const stale = t.field(t.body, 'Fill type');
  stale.choose('grad');
  assert.equal(a.fill.c, '#123456');
  assert.equal(a.tx.ps[0].rs[0].fill.t, 'grad');
  t.select([b]);
  assert.equal(t.tp.title.firstChild.textContent, 'Format Picture');
  stale.choose('solid');
  assert.equal(a.tx.ps[0].rs[0].fill.t, 'grad');
  assert.equal(b.fill, undefined);
  t.select([]);
  assert.equal(t.L.shapeFormat.supported(), false);
});

test('Transparency slider and number stay in sync and each drag makes one history edit', () => {
  for (const app of ['ecrivaine', 'oratrice']) {
    const fill = { t: 'solid', c: '#123456', a: 1 };
    const shape = app === 'ecrivaine' ? { t: 'shape', geom: 'rect', w: 144, h: 72, fill }
      : { type: 'shape', w: 144, h: 72, fill };
    const t = harness(app, [shape]);
    t.L.shapeFormat.open();
    const [range, number] = t.field(t.body, 'Transparency').kids;
    assert.equal(range.attrs.type, 'range');
    assert.equal(range.attrs.class, 'sb-zoom-range');
    assert.equal(range.style['--gg-zoom-ratio'], '0');
    range.value = '30'; range.dispatch('input');
    assert.equal(number.get(), 30);
    range.value = '75'; range.dispatch('input');
    assert.equal(number.get(), 75);
    assert.equal(range.style['--gg-zoom-ratio'], '0.75');
    assert.equal(t.count(), 0);
    range.dispatch('change');
    assert.equal(shape.fill.a, .25);
    assert.equal(t.count(), 1);
    number.choose(50);
    assert.equal(range.value, '50');
    assert.equal(range.style['--gg-zoom-ratio'], '0.5');
    assert.equal(shape.fill.a, .5);
    assert.equal(t.count(), 2);
  }
});
