// The look settings (public/common/looks.css) stay complete and the chrome uses them:
//   node --test tests/looks.test.mjs
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const root = new URL('../public/', import.meta.url);
const read = (p) => fs.readFileSync(new URL(p, root), 'utf8');
const looks = read('common/looks.css');
const styleOf = (html) => [...html.matchAll(/<style>([\s\S]*?)<\/style>/g)].map((m) => m[1]).join('\n');
const SHEETS = {
  'common/ui.css': read('common/ui.css'),
  'common/scout/scout.css': read('common/scout/scout.css'),
  'matheuse/index.html': styleOf(read('matheuse/index.html')),
  'ecrivaine/index.html': styleOf(read('ecrivaine/index.html')),
  'oratrice/index.html': styleOf(read('oratrice/index.html')),
  'index.html': styleOf(read('index.html')),
};
/* set per element for document content, assistant geometry and VB form geometry/portable control palettes, not by a look */
const DOCUMENT_VARS = new Set(['--tabc', '--olvl', '--bu-c', '--bu-f', '--bu-s', '--bu-w', '--bu-img', '--icon-swatch', '--scout-w', '--scout-tip', '--mt', '--mb', '--ws-pad', '--vb-grid-step', '--vb-client-width', '--vb-dark', '--vb-light', '--vb-shadow']);

const names = (css) => new Set([...css.matchAll(/(--[a-z0-9-]+)\s*:/g)].map((m) => m[1]));
/** look id → the settings its blocks set (a block's selector may list several looks) */
const settingsOf = () => {
  const out = new Map();
  for (const m of looks.matchAll(/^([^\n{}]*data-look[^\n{}]*)\{([^}]*)\}/gm)) {
    if (!/^\s*(:root|\[data-look)/.test(m[1]) || /\)\s+[.#a-z]/.test(m[1])) continue;   // value blocks, not shape rules
    for (const id of m[1].matchAll(/data-look="([a-z0-9]+)"/g)) out.set(id[1], new Set([...(out.get(id[1]) || []), ...names(m[2])]));
  }
  return out;
};

test('every look sets every setting', () => {
  const all = settingsOf();
  const classic = all.get('classic');
  assert.ok(classic && classic.size > 50, 'Classic block found');
  const ids = [...read('common/suite.js').matchAll(/\{ id: '([a-z0-9]+)', name:/g)].map((m) => m[1]);
  assert.ok(ids.length >= 3, 'looks listed in suite.js');
  for (const id of ids) {
    assert.ok(all.has(id), `look "${id}" has settings in looks.css`);
    const missing = [...classic].filter((n) => !all.get(id).has(n));
    assert.deepEqual(missing, [], `look "${id}" falls back to Classic for ${missing.join(', ')}`);
  }
});

test('every setting the chrome uses is defined', () => {
  const defined = names(looks);
  for (const [file, css] of Object.entries(SHEETS)) {
    const used = new Set([...css.matchAll(/var\((--[a-z0-9-]+)/g)].map((m) => m[1]));
    const local = file === 'index.html' ? names(css) : new Set();
    /* --t-…: text an app sets in the UI's language for its CSS to draw (common/i18n.js), not a look setting */
    const missing = [...used].filter((n) => !defined.has(n) && !local.has(n) && !DOCUMENT_VARS.has(n) && !n.startsWith('--t-'));
    assert.deepEqual(missing, [], `${file} uses undefined settings`);
  }
});

test('the shared chrome has no colours of its own', () => {
  /* colour swatches and proofing marks show content colours, not the look */
  const allowed = /^\.(cp-sw|cc-|cpk-sw|sg-bad|sg-gram)/;
  for (const file of ['common/ui.css', 'common/scout/scout.css']) {
    const bad = SHEETS[file].split('\n')
      .filter((l) => /#[0-9a-fA-F]{3,8}\b|rgba?\(/.test(l) && !allowed.test(l.trim()));
    assert.deepEqual(bad, [], file);
  }
});

test('opening and about content uses each app colour and does not restyle the frame', () => {
  assert.match(looks, /--brand-ecrivaine:\s*#2D5999/);
  assert.match(looks, /--brand-matheuse:\s*#137E43/);
  assert.match(looks, /--brand-oratrice:\s*#B8492B/);
  assert.equal([...looks.matchAll(/--brand-ecrivaine:/g)].length, 8);
  const ui = read('common/ui.css');
  assert.match(ui, /\.dlg\.brand \.dlg-body,\n\.dlg\.brand \.dlg-foot \{ background-color: var\(--brand-bg\); \}/);
  assert.doesNotMatch(ui, /\.dlg\.brand \.dlg-(?:title|body|foot)[^}]*\b(?:margin|border|padding|box-shadow)\s*:/);
});

test('Golden Gate is the stored default, and the Windows 7 default button keeps the blue highlight', () => {
  const suite = read('common/suite.js');
  assert.match(suite, /const LOOKS = \[\{ id: 'goldengate', name: N\('Golden Gate'\),[\s\S]*?\n    \{ id: 'goldengatedark', name: N\('Golden Gate \(Dark\)'\),[\s\S]*?\n    \{ id: 'vscodegg', name: N\('Golden Gate \(Follow VS Code Color Theme\)'\),[\s\S]*?\n    \{ id: 'ribbon2010', name: N\('Ribbon 2010'\),[\s\S]*?\n    \{ id: 'win7', name: N\('Classic 7'\), sep: true, hidden: true,[\s\S]*?\n    \{ id: 'xp', name: N\('Classic XP'\), hidden: true,[\s\S]*?\n    \{ id: 'classic', name: N\('Classic'\), hidden: true,/);
  assert.match(suite, /!l\.hidden && \(l\.id !== 'vscodegg'/);
  assert.match(suite, /id === 'paper' \|\| id === 'paper2016'/);
  assert.doesNotMatch(suite, /\{ id: 'paper'/);
  assert.match(suite, /const defaultLook = \(\) => \(vscodeHost\(\) \? 'vscodegg' : 'goldengate'\)/);
  assert.match(suite, /localStorage\.getItem\('melinaoffice\.look'\) \|\| defaultLook\(\)/);
  assert.match(suite, /if \(id === 'vscodegg' && !vscodeHost\(\)\) return 'goldengate'/);
  assert.match(suite, /return defaultLook\(\)/);
  assert.match(suite, /id: 'goldengate', name: N\('Golden Gate'\)/);
  for (const page of ['ecrivaine/index.html', 'matheuse/index.html', 'oratrice/index.html']) {
    assert.match(read(page), /localStorage\.getItem\('melinaoffice\.look'\)\|\|\(v\?'vscodegg':'goldengate'\)/);
    assert.match(read(page), /l==='paper'\|\|l==='paper2016'/);
    assert.match(read(page), /\{l=v\?'vscodegg':'goldengate'/);
    assert.match(read(page), /if\(l==='vscodegg'&&!v\)l='goldengate'/);
  }
  assert.match(read('../tools/matheuse/build/template.html'), /localStorage\.getItem\('melinaoffice\.look'\)\|\|\(v\?'vscodegg':'goldengate'\)/);
  assert.match(read('../tools/matheuse/build/template.html'), /l==='paper'\|\|l==='paper2016'/);
  assert.match(read('common/ui.js'), /if \(l\.sep\) items\.push\('-'\)/);
  assert.match(read('../desktop/src/host.rs'), /localStorage\.setItem\('melinaoffice\.look', 'goldengate'\)/);
  /* the reference defined the default-button colours and a pulse, then applied neither:
     the keyframes rule was not valid, and nothing selected the default button */
  assert.match(looks, /--w7-btn-default-line:\s*#5586a3/);
  assert.match(looks, /--w7-btn-default:\s*linear-gradient\([^)]*#c3dcea/);
  assert.match(looks, /:is\(\[data-look="win7"\], \[data-look="ribbon2010"\]\) \.btn\.primary:not\(:disabled\)[^{]*\{[^}]*--w7-btn-face:\s*var\(--w7-btn-default\)/);
  assert.match(looks, /@keyframes win7-pulse[\s\S]*?rgba\(52, 222, 255/);
  /* balloon face and shadow on tooltips and the assistant; the tail is his alone */
  assert.match(looks, /\[data-look="win7"\] :is\(\.tooltip, \.scout-balloon\)[\s\S]*?background:\s*var\(--w7-bl-bg\)[\s\S]*?box-shadow:\s*var\(--w7-bl-sd\)/);
  assert.match(looks, /--w7-bl-bg:\s*linear-gradient\(to bottom, #fff, #ebebeb\)/);
  assert.match(looks, /--w7-bl-sd:\s*5px 5px 3px -3px #0006/);
  assert.doesNotMatch(looks, /\[data-look="win7"\][^{]*\.tooltip[^{]*::before/);
  assert.match(looks, /\[data-look="win7"\] \.scout-balloon::before[\s\S]*?background-image:\s*var\(--w7-blt-up\)/);
});

test('Windows 98 is a hidden dockable look with its own active and inactive captions', () => {
  assert.match(read('common/suite.js'), /\{ id: 'win98', name: 'Windows 98', hidden: true \}/);
  assert.match(read('common/ui.js'), /const DOCKS = \{[^}]*win98: 1/);
  assert.match(looks, /\[data-look="win98"\] \.dlg\.inactive \.dlg-title \{ background: var\(--w98-title-off\); \}/);
});

test('Windows XP keeps the reference images and the transparent veil', () => {
  assert.match(read('common/suite.js'), /id: 'xp', name: N\('Classic XP'\)/);
  assert.match(looks, /--xp-close:\s*url\("data:image\/svg\+xml/);
  assert.match(looks, /--xp-dd:\s*url\("data:image\/svg\+xml/);
  assert.match(looks, /--xp-sb-up:\s*url\("data:image\/svg\+xml/);
  assert.match(looks, /--xp-slider:\s*url\("data:image\/svg\+xml/);
  assert.match(looks, /\[data-look="xp"\] \.dlg-overlay:not\(\.modeless\) \{ background: transparent; \}/);
  assert.match(looks, /\[data-look="xp"\] \{[^}]*--ui-font:\s*"Microsoft Yahei UI", "Segoe UI", system-ui, var\(--ui-cjk, sans-serif\)/);
});

test('disabled and read-only text fields use the dialog control colour', () => {
  const ui = read('common/ui.css');
  assert.match(ui, /\.dlg input\[type=text\]:read-only:not\(\.combo-in\), \.dlg textarea:read-only,[\s\S]*?background:\s*var\(--dlg\); color:\s*var\(--dlg-ink\)/);
  assert.match(ui, /\.dlg input\[type=text\]:disabled:not\(\.combo-in\), \.dlg textarea:disabled,[\s\S]*?color:\s*var\(--dis-ink\)[\s\S]*?user-select:\s*none; pointer-events:\s*none/);
  /* an editable field keeps the look's own face; a disabled field is :read-only, so it is left off that face */
  assert.match(looks, /\[data-look="win7"\] \.dlg input\[type=text\]:not\(:read-only\)[\s\S]*?background:\s*#fff/);
  assert.match(looks, /\[data-look="xp"\] \.dlg input\[type=text\]:not\(:read-only\)[\s\S]*?background:\s*#fff/);
});

test('the app pages pick the look before the first paint and load looks.css first', () => {
  for (const page of ['ecrivaine/index.html', 'matheuse/index.html', 'oratrice/index.html']) {
    const html = read(page);
    const script = html.indexOf("localStorage.getItem('melinaoffice.look')");
    const sheet = html.indexOf('common/looks.css');
    assert.ok(script > 0 && script < sheet, `${page}: the look is picked before looks.css loads`);
    assert.ok(sheet > 0 && (html.indexOf('common/ui.css') < 0 || sheet < html.indexOf('common/ui.css')), `${page}: looks.css before ui.css`);
    assert.match(html, /l==='ribbon2010'\|\|l==='goldengate'\|\|l==='goldengatedark'\|\|l==='vscodegg'/);
    assert.match(html, /v=window\.__VO_HOST__&&window\.__VO_HOST__\.kind==='vscode'/);
    assert.match(html, /l==='vscodegg'&&!v/);
    assert.match(html, /\|\|\(v\?'vscodegg':'goldengate'\)/);
  }
});

test('the task pane title is the Explorer command bar outside Golden Gate', () => {
  const looksOf = ':is\\(\\[data-look="classic"\\], \\[data-look="xp"\\], \\[data-look="win7"\\], \\[data-look="win98"\\], \\[data-look="ribbon2010"\\]\\)';
  assert.match(looks, new RegExp(looksOf + ' \\.tp-head \\{[^}]*background: linear-gradient\\(to bottom, #f2f7fd 21%, #e9f2fc 48%, #e3eefb 48%, #e3eefb\\)[^}]*border-bottom: 1px solid #c1d1e6'));
  assert.match(looks, new RegExp(looksOf + ' \\.tp-head :is\\(\\.tp-nav:not\\(:disabled\\):hover, \\.tp-title:hover\\) \\{[^}]*border-color: #7da2ce[^}]*#f2f7fe, #d6e7fc 50%, #c5ddfc 50%, #d8e8fd'));
  assert.match(looks, new RegExp(looksOf + ' \\.tp-head :is\\(\\.tp-nav:not\\(:disabled\\):active, \\.tp-title:active\\) \\{[^}]*border-color: #6f97c4[^}]*#e3eefb, #c5daf8 50%, #b7d0f6 50%, #d0e3fa'));
  assert.match(looks, new RegExp(looksOf + ' \\.tp-head \\.tp-title \\{[^}]*display: flex[^}]*flex: 1 1 auto[^}]*justify-content: space-between[^}]*font-weight: bold'));
  assert.match(looks, new RegExp(looksOf + ' \\.tp-head :is\\(\\.tp-nav, \\.tp-title\\):is\\(:focus, :focus-visible\\) \\{[^}]*outline: none'));
  assert.doesNotMatch(looks, /\[data-look="win7"\] \.tp-head \{ background: var\(--w7-btn\)/);
  assert.doesNotMatch(looks, /\[data-look="ribbon2010"\] \.tp-head \{ background: var\(--w7-btn\)/);
});

test('Ribbon Golden Gate copies its window motion and leaves Ribbon 2010 alone', () => {
  assert.match(read('common/suite.js'), /id: 'goldengate', name: N\('Golden Gate'\)/);
  assert.match(looks, /@keyframes goldengate-open[\s\S]*?scale\(0\.94\)/);
  assert.match(looks, /@keyframes goldengate-close[\s\S]*?scale\(0\.94\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.dlg\.is-opening \{ animation: goldengate-open 250ms cubic-bezier\(0\.16, 1, 0\.3, 1\) both; \}/);
  assert.match(read('common/ui.js'), /look !== 'goldengate'/);
  assert.match(read('common/ui.js'), /animationName === 'goldengate-' \+ name/);
  assert.match(looks, /background: #ff5c60/);
  assert.match(looks, /\[data-look="goldengate"\] \.dlg-title::after \{ content: none; \}/);
  assert.match(looks, /--gg-hover: rgba\(0,0,0,\.08\)/);
  assert.match(looks, /--gg-on: rgba\(0,0,0,\.11\)/);
  assert.match(looks, /--gg-down: rgba\(0,0,0,\.16\)/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.taskpane \{[^}]*background: var\(--gg-panel\)[^}]*backdrop-filter: blur\(5px\)[^}]*border-radius: 17px[^}]*box-shadow: var\(--gg-glass-edge\)/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.taskpane \.tp-head \{[^}]*height: 35px[^}]*border-radius: 17px[^}]*background: var\(--gg-glass\)[^}]*box-shadow: var\(--gg-glass-edge\)/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.taskpane \.tp-head :is\(\.tp-nav, \.tp-title\) \{[^}]*height: 22px[^}]*border-radius: 12px/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) :is\(\.leftpane, \.docmap\) \{[^}]*background: var\(--gg-panel\)[^}]*backdrop-filter: blur\(5px\)[^}]*border-radius: 17px[^}]*box-shadow: var\(--gg-glass-edge\)/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.leftpane \.lp-tabs \{[^}]*min-height: 35px[^}]*border-radius: 17px[^}]*background: var\(--gg-tab-glass\)[^}]*backdrop-filter: saturate\(180%\) blur\(30px\)[^}]*box-shadow: var\(--gg-tab-edge\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.rb-qat \{[^}]*background: var\(--gg-tab-glass\)[^}]*backdrop-filter: saturate\(180%\) blur\(30px\)[^}]*box-shadow: var\(--gg-tab-edge\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.rb-qat\.rb-search \{[^}]*background: var\(--gg-tab-glass\)[^}]*backdrop-filter: saturate\(180%\) blur\(30px\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.rb-tabs \{[^}]*background: var\(--gg-tab-glass\)[^}]*backdrop-filter: saturate\(180%\) blur\(30px\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.tabs:not\(\.tabs-side\) > \.tabs-head \{[^}]*background: var\(--gg-tab-glass\)[^}]*backdrop-filter: saturate\(180%\) blur\(30px\)/);
  assert.match(looks, /--gg-tab-glass: rgba\(242, 242, 242, 0\.55\)/);
  assert.match(looks, /--gg-tab-glass: rgba\(153, 153, 153, 0\.17\)/);
  assert.match(looks, /--gg-tab-solid: #1c1c1e/);
  assert.match(looks, /\[data-look="goldengate"\] :is\(\.rb-tabs, \.rb-qat, \.tabs:not\(\.tabs-side\) > \.tabs-head\) \{[^}]*background: var\(--gg-tab-solid\)/);
  assert.match(looks, /\[data-look="goldengate"\] \{[^}]*--gg-menu-bg: rgba\(246, 246, 246, 0\.7\)/);
  assert.match(looks, /\[data-look="goldengatedark"\] \{[^}]*--gg-menu-bg: rgba\(32, 32, 32, 0\.7\)/);
  assert.match(looks, /\[data-look="vscodegg"\] \{[^}]*--gg-menu-bg: rgba\(246, 246, 246, 0\.7\)/);
  assert.match(looks, /body:is\(\.vscode-dark, \.vscode-high-contrast\) \[data-look="vscodegg"\] \{[^}]*--gg-menu-bg: rgba\(32, 32, 32, 0\.7\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.menu,[^}]*padding: 6px[^}]*font: 400 /);
  assert.match(looks, /\[data-look="goldengate"\] \.gg-menu-glass \{[^}]*backdrop-filter: var\(--gg-menu-filter\)/);
  assert.doesNotMatch(read('common/ui.js'), /PuppertinoGlass/);
  assert.match(looks, /\[data-look="goldengate"\] \.gg-menu-glass \{[^}]*background: var\(--gg-menu-bg\)/);
  assert.match(looks, /\[data-look="goldengate"\] \.menu > \.m-item\.act:not\(\.dis\)[^}]*background: var\(--gg-menu\)/);
  assert.match(looks, /:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.leftpane \.lp-tab\.on,\s*:is\(\[data-look="goldengate"\], \[data-look="goldengatedark"\], \[data-look="vscodegg"\]\) \.leftpane \.lp-tab\.on:hover \{[^}]*background: var\(--gg-on\)/);
  assert.match(looks, /\[data-look="goldengate"\] \{[^}]*--menu-hot: var\(--gg-hover\)/);
  assert.match(looks, /\[data-look="goldengatedark"\] \{[^}]*--menu-hot: var\(--gg-hover\)/);
  assert.match(looks, /\[data-look="vscodegg"\] \{[^}]*--menu-hot: var\(--gg-hover\)/);
  assert.match(looks, /\[data-look="ribbon2010"\] :is\(\.menu, \.menu\.grid-menu, \.menu\.cs-pop\) \{[^}]*color: #000/);
  assert.match(looks, /\[data-look="ribbon2010"\] \.rb-tab\.file \{/);
  assert.match(looks, /\[data-look="ribbon2010"\] \.statusbar \{[^}]*background: linear-gradient\(#e6e9ec, #d6d9dd 50%, #bdc2c7\);/);
  assert.match(looks, /\[data-look="ribbon2010"\] \.statusbar > \.sb-cell:not\(\.grow\) \{ border-right-color: #a3a8ad; box-shadow: 1px 0 0 #f2f4f6; \}/);
  assert.match(looks, /\[data-look="ribbon2010"\] \.dlg\.is-opening \{ animation: win7-open /);
  assert.doesNotMatch(looks, /\[data-look="goldengate"\][^{]*\.ico[^{]*filter:\s*grayscale/);
  assert.match(read('common/suite.js'), /id: 'goldengatedark', name: N\('Golden Gate \(Dark\)'\)/);
  assert.match(looks, /\[data-look="goldengatedark"\] \{[^}]*color-scheme:\s*dark/);
  assert.match(looks, /@keyframes goldengatedark-open[\s\S]*?scale\(0\.94\)/);
  assert.match(looks, /\[data-look="goldengatedark"\] \.dlg\.is-opening \{ animation: goldengatedark-open 250ms cubic-bezier\(0\.16, 1, 0\.3, 1\) both; \}/);
  assert.match(looks, /\[data-look="goldengatedark"\][\s\S]*?--gg-hover:\s*rgba\(255,255,255,\.08\)/);
  assert.match(looks, /\[data-look="goldengatedark"\][\s\S]*?--page-canvas:\s*#141416/);
  assert.match(looks, /\[data-look="goldengatedark"\][\s\S]*?--hdr-a:\s*#ffffff/);
  assert.match(read('common/suite.js'), /id: 'vscodegg', name: N\('Golden Gate \(Follow VS Code Color Theme\)'\)/);
  assert.match(looks, /\[data-look="vscodegg"\][\s\S]*?--vsc-editor:\s*var\(--vscode-editor-background/);
  assert.match(looks, /--vsc-bar:\s*var\(--vscode-titleBar-activeBackground/);
  assert.match(looks, /@keyframes vscodegg-open[\s\S]*?scale\(0\.94\)/);
  assert.match(read('common/ui.js'), /animationName === 'vscodegg-' \+ name/);
  assert.doesNotMatch(looks, /:is\(\[data-look="goldengate"\], \[data-look="vscodegg"\]\)/);
});

test('Aero and Golden Gate share list, sidebar and status states without recolouring commands', () => {
  assert.match(looks, /--list-hot: linear-gradient\(to bottom, #fafbfd, #ebf3fd\); --list-hot-line: #b8d6fb/);
  assert.match(looks, /--list-on: linear-gradient\(to bottom, #dcebfc, #c1dbfc\); --list-on-line: rgba\(125,162,206,\.5\)/);
  assert.match(looks, /--list-hot: var\(--gg-hover\); --list-hot-line: transparent/);
  assert.match(looks, /--list-on: var\(--gg-on\); --list-on-line: transparent/);
  assert.match(looks, /--list-down: var\(--gg-down\); --list-down-line: transparent/);
  const rule = looks.slice(looks.indexOf('/* List and picker states'), looks.indexOf('/* Inputs and buttons stay Regular.'));
  assert.match(rule, /\[data-look="ribbon2010"\], \[data-look="win7"\] \{\s*--list-radius: 3px/);
  const list = rule.match(/:is\(\[data-look="ribbon2010"\], \[data-look="win7"\][^\n]*\) :is\(\n([\s\S]*?)\n\) \{/)[1];
  assert.match(list, /\.dlg\.dlg-sidebar \.tab:where\(\[data-look="win7"\] \*\)/);
  assert.match(rule, /\[data-look="win7"\] \.dlg\.dlg-sidebar \.tabs-head \.tab::after \{ content: none; \}/);
  assert.match(rule, /\[data-look="win7"\] \.dlg\.dlg-sidebar \.tabs-side-glass \.tabs-head \.tab \{\s*border: 1px solid transparent;/);
  assert.match(looks, /:is\(\[data-look="ribbon2010"\], \[data-look="win7"\]\) \.dlg\.dlg-sidebar \.tabs-side-glass \{[^}]*background: transparent;[^}]*backdrop-filter: none;/);
  assert.match(looks, /:is\(\[data-look="ribbon2010"\], \[data-look="win7"\]\) \.dlg\.dlg-sidebar \{ background: var\(--w7-stripes\); \}/);
  for (const name of ['.dm-item', '.hl-kind', '.sb-zoom-btn', '.sb-zoom-pct', '.statusbar .sb-pane', '.sb-zoom .zs-step',
    '.statusbar .sb-group .tb-btn', '.sa-cat', '.bd-setting button', '.ms-rule-row', '.listbox .li']) {
    assert.ok(list.includes(name), name + ' shares the list states');
  }
  assert.doesNotMatch(list, /\.ribbon|\.m-item|\.cp-sw/);
  assert.match(rule, /:hover \{\s*background: var\(--list-hot\)/);
  assert.match(rule, /aria-pressed="true"[^\n]*\{\s*background: var\(--list-on\)/);
  assert.match(rule, /:active \{\s*background: var\(--list-down\)/);
  for (const state of ['hot', 'on', 'down']) {
    assert.ok(rule.includes('border: 1px solid var(--list-' + state + '-line);'));
  }
  assert.doesNotMatch(rule, /box-shadow:\s*inset/);
  assert.match(rule, /:is\(\[data-look="ribbon2010"\], \[data-look="win7"\]\) \.statusbar > \.sb-cell\.act \{\s*border-block: 1px solid transparent; border-left: 1px solid transparent;\s*padding-left: 7px; line-height: 14px;/);
  assert.match(rule, /\.statusbar > \.sb-cell\.act\.flag \{ padding-left: 4px; \}/);
  assert.match(looks, /\[data-look="ribbon2010"\] \.dlg-sidebar \.tab\.on,[\s\S]*?border: 1px solid #F1C43F; background: #fdeeb3/);
});

test('Ribbon 2010 gold faces opt into the same white inner glow, including menu selections', () => {
  const ribbon = looks.slice(looks.indexOf('/* Ribbon 2010 ribbon chrome.'), looks.indexOf('/* Ribbon Golden Gate.'));
  assert.match(ribbon, /--rb-gold-inner-glow: inset 0 0 0 1px rgba\(255,255,255,[^)]*\), inset 0 0 4px 1px rgba\(255,255,255,[^)]*\)/);
  const gold = [...ribbon.matchAll(/([^{}]+)\{([^{}]*background: (?:#fdeeb3|linear-gradient\(#(?:fdf9e8|f3c25f))[^{}]*)\}/gi)];
  assert.ok(gold.length >= 13, 'hover, checked and pressed faces, side tabs, menu and picker rows');
  for (const [, selector, face] of gold) assert.match(face, /--rb-gold-glow-opacity: \.35/, selector.trim());
  const overlay = ribbon.slice(ribbon.indexOf('/* Gold plates all share'));
  assert.match(overlay, /--rb-gold-glow-opacity: 0/);
  assert.match(overlay, /\.menu > \.m-item \{ --rb-gold-glow-inset: 1px; \}/);
  assert.match(overlay, /\)::after \{[^}]*inset: var\(--rb-gold-glow-inset\)[^}]*box-shadow: var\(--rb-gold-inner-glow\)[^}]*opacity: var\(--rb-gold-glow-opacity\)[^}]*pointer-events: none/);
  assert.doesNotMatch(looks.slice(looks.indexOf('/* Ribbon Golden Gate.')), /--rb-gold-glow-opacity/);
});
