import assert from 'node:assert/strict';
import { test } from 'node:test';
import '../public/common/core.js';
import '../public/common/ui.js';

class Element {
  constructor() {
    this.children = [];
    this.attributes = {};
    this.events = {};
    this.style = {};
  }
  get childElementCount() { return this.children.length; }
  get textContent() { return this.text ?? this.children.map(child => child.textContent).join(''); }
  set textContent(text) { this.text = text; }
  appendChild(child) { this.children.push(child); }
  append(...children) { this.children.push(...children); }
  setAttribute(key, value) { this.attributes[key] = value; }
  addEventListener(key, callback) { this.events[key] = callback; }
}

const body = new Element();
const elements = [];
globalThis.Node = Element;
globalThis.document = { body, activeElement: body, createElement: () => {
  const el = new Element();
  elements.push(el);
  return el;
} };
const { ui } = L;
L.icons = { get: () => '<svg></svg>' };
ui.schemeColors = () => [{ ref: 'accent1', hex: '#4472C4' }];
const controls = (el, name) => el.children.filter(child => child.className === name);
function open(options, pick = () => {}) {
  const menu = ui.colorPalette(options, pick);
  let closed = false;
  const panel = menu.items[0].custom(() => { closed = true; });
  return { panel, closed: () => closed, commands: controls(panel, 'cp-wide') };
}

test('the general palette shows theme variants, and has working No Color and More Colors commands', (t) => {
  const picked = [];
  const shading = open({ noneLabel: 'No Color', current: 'rgb(123, 45, 67)' }, value => picked.push(value));
  assert.deepEqual(controls(shading.panel, 'cp-heading').map(el => el.textContent), ['Theme Colors', 'Standard Colors']);
  const rows = controls(shading.panel, 'cp-row');
  assert.equal(rows.length, 7);
  assert.equal(rows.at(-1).children.length, 10);
  assert.deepEqual(shading.commands.map(el => el.textContent), ['No Color', 'More Colors...']);
  shading.commands[0].events.click();
  assert.ok(shading.closed());
  assert.deepEqual(picked, [{ none: true }]);

  t.mock.method(ui, 'moreColors', (initial, done) => {
    assert.equal(initial, '#7B2D43');
    done('#123456');
  });
  shading.commands[1].events.click();
  assert.deepEqual(picked, [{ none: true }, '#123456']);
});

test('Automatic is configurable and theme swatches can retain their format-specific values', () => {
  const picked = [];
  const font = open({ mode: 'font' }, value => picked.push(value));
  assert.equal(font.commands[0].textContent, 'Automatic');
  font.commands[0].events.click();
  assert.deepEqual(picked, [{ auto: true }]);
  assert.deepEqual(open({ mode: 'font', automatic: false }).commands.map(el => el.textContent), ['More Colors...']);
  const border = open({
    automatic: true, noneLabel: 'No Color',
    themeSwatch: ({ ref, hex }, tone) => ({ hex, value: { ref, tone } }),
  }, value => picked.push(value));
  assert.deepEqual(border.commands.map(el => el.textContent), ['Automatic', 'No Color', 'More Colors...']);
  controls(border.panel, 'cp-row')[1].children[0].events.click();
  assert.deepEqual(picked[1], { ref: 'accent1', tone: 80 });
});

test('the custom dialog accepts a hexadecimal edit when confirmed before the input blurs', async (t) => {
  t.mock.method(ui, 'spin', () => ({ set() {} }));
  t.mock.method(ui, 'field', () => new Element());
  t.mock.method(ui, 'tabs', () => new Element());
  let dialog;
  t.mock.method(ui, 'dialog', (options) => {
    dialog = options;
    return { done: Promise.resolve() };
  });
  const picked = new Promise(resolve => ui.moreColors('#123456', resolve));
  const hex = elements.findLast(el => el.attributes.id === 'cc-hex');
  hex.value = 'a0b1c2';
  dialog.buttons[0].onClick();
  assert.equal(await picked, '#A0B1C2');
});
