/* Excel puts cell formatting in a <style> sheet. Number formats contain escaped semicolons,
   so a split on every ';' drops the format and can swallow the font and fill that follow it. */
const fs = require('fs');
const path = require('path');
const assert = require('assert');
require('../../public/common/numfmt.js');
const NF = globalThis.L.numfmt;

const src = fs.readFileSync(path.join(__dirname, '../../public/matheuse/js/clipboard.js'), 'utf8');
const start = src.indexOf('function cssDecls');
const end = src.indexOf('function pasteHTML');
const M = { rgb: (hex) => ({ rgb: 'FF' + String(hex).replace('#', '').toUpperCase() }) };
const api = new Function('M', src.slice(start, end) + '\nreturn { cssRules, cellDecl, styleDelta, msoFormat };')(M);

const CSS = `<!--
.style0
	{mso-number-format:General;
	color:black;
	font-size:11.0pt;
	font-weight:400;
	font-family:Calibri, sans-serif;
	border:none;
	white-space:nowrap;}
td
	{mso-style-parent:style0;
	color:black;
	font-size:11.0pt;
	font-family:"Calibri", sans-serif;
	mso-number-format:General;
	border:none;
	white-space:nowrap;}
.xl65
	{mso-style-parent:style0;
	color:red;
	font-size:16.0pt;
	font-weight:700;
	font-style:italic;
	text-decoration:underline line-through;
	font-family:"Times New Roman", serif;
	mso-number-format:"\\#\\,\\#\\#0\\.00_ \\;\\[Red\\]\\\\-\\#\\,\\#\\#0\\.00\\\\ ";
	text-align:center;
	vertical-align:middle;
	border:.5pt solid windowtext;
	background:yellow;
	mso-pattern:black none;
	white-space:normal;}
.xl66
	{mso-style-parent:style0;
	color:#00B050;
	font-family:"微软雅黑", sans-serif;
	mso-number-format:"yyyy\\-mm\\-dd";
	text-align:right;
	border-top:.5pt solid windowtext;
	border-right:none;
	border-bottom:1.0pt solid black;
	border-left:.5pt solid windowtext;
	background:#92D050;
	mso-pattern:black none;}
.xl67
	{mso-style-parent:style0;
	mso-number-format:"\\@";
	mso-char-indent-count:2;}
.xl68
	{mso-style-parent:style0;
	background:yellow;
	mso-pattern:black gray-25;
	border:.5pt solid windowtext;
	mso-border-alt:.5pt dash-dot windowtext;}
-->`;

function docOf(css) {
  return { querySelectorAll: (sel) => (sel === 'style' ? [{ textContent: css }] : []) };
}
function td(cls, extra) {
  extra = extra || {};
  return {
    tagName: 'TD',
    textContent: extra.text || '',
    childNodes: [{ nodeType: 3, data: extra.text || '' }],
    getAttribute: (n) => (n === 'style' ? extra.style || null : n === 'align' ? extra.align || null : null),
    matches: (sel) => {
      const s = sel.trim().toLowerCase();
      const classes = cls.split(/\s+/);
      if (s === 'td' || s === 'th') return s === 'td';
      if (s.startsWith('.') && classes.includes(s.slice(1))) return true;
      const m = /^td\.([\w-]+)$/.exec(s);
      return !!(m && classes.includes(m[1]));
    },
    querySelector: () => null,
  };
}
function styled(cls) {
  const rules = api.cssRules(docOf(CSS));
  const byClass = {};
  for (const r of rules) { const m = /^\.([\w-]+)$/.exec(r.sel); if (m) byClass[m[1].toLowerCase()] = r.decl; }
  const el = td(cls);
  return api.styleDelta(api.cellDecl(el, rules, byClass), el, '');
}

const a = styled('xl65');
assert.equal(a.d.font.name, 'Times New Roman');
assert.equal(a.d.font.sz, 16);
assert.equal(a.d.font.b, true);
assert.equal(a.d.font.i, true);
assert.equal(a.d.font.u, 'single');
assert.equal(a.d.font.strike, true);
assert.equal(a.d.font.color.rgb, 'FFFF0000');
assert.deepEqual(a.d.fill, { pattern: 'solid', fg: { rgb: 'FFFFFF00' } });
assert.equal(a.d.align.h, 'center');
assert.equal(a.d.align.v, 'center');
assert.equal(a.d.align.wrap, true);
assert.equal(a.d.border.t.style, 'thin');
assert.equal(a.d.border.t.color.rgb, 'FF000000');
assert.equal(a.d.nf, '#,##0.00_ ;[Red]\\-#,##0.00\\ ');
assert.equal(NF.text(a.d.nf, 1234.5).replace(/\s+$/, ''), '1,234.50');
assert.ok(NF.text(a.d.nf, -5).includes('5.00'), NF.text(a.d.nf, -5));

const b = styled('xl66');
assert.equal(b.d.font.name, '微软雅黑');
assert.equal(b.d.font.sz, 11, 'the size comes from the parent style');
assert.equal(b.d.font.color.rgb, 'FF00B050');
assert.equal(b.d.fill.fg.rgb, 'FF92D050');
assert.equal(b.d.align.h, 'right');
assert.equal(b.d.nf, 'yyyy-mm-dd');
assert.equal(NF.text(b.d.nf, 45000), '2023-03-15');
assert.equal(b.d.border.t.style, 'thin');
assert.equal(b.d.border.b.style, 'medium');
assert.equal(b.d.border.r, undefined);

const c = styled('xl67');
assert.equal(c.textFmt, true);
assert.equal(c.d.nf, '@');
assert.equal(c.d.align.indent, 2);
assert.equal(c.d.font.name, 'Calibri');

const d = styled('xl68');
assert.equal(d.d.fill.pattern, 'lightGray');
assert.equal(d.d.fill.fg.rgb, 'FF000000');
assert.equal(d.d.fill.bg.rgb, 'FFFFFF00');
assert.equal(d.d.border.t.style, 'dashDot');
assert.equal(d.d.border.l.style, 'dashDot');

const plain = styled('');
assert.equal(plain.d.font.name, 'Calibri');
assert.equal(plain.d.font.sz, 11);
assert.equal(plain.d.nf, undefined, 'General is the default, not a format to force on');
assert.equal(plain.nfSet, true);
assert.equal(plain.d.fill, undefined);
assert.equal(plain.d.border, undefined);
assert.equal(plain.d.align, undefined, 'nowrap does not wrap');

const named = api.msoFormat('"Short Date"');
assert.equal(named, 'm/d/yyyy');
const acct = api.msoFormat('"_-* \\#\\,\\#\\#0\\.00_-\\;\\\\-* \\#\\,\\#\\#0\\.00_-\\;_-* \\0022-\\0022??_-\\;_-\\@_-\"');
assert.equal(acct, '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-');
assert.ok(NF.text(acct, 1234.5).includes('1,234.50'));

console.log('excel html paste styles ok');
