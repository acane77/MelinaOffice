// The flat insertion gallery exposes the actual DrawingML presets, not icon-only substitutes.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const context = vm.createContext({ L: {} });
for (const name of ['presets', 'geometry']) {
  vm.runInContext(fs.readFileSync(new URL('../public/common/' + name + '.js', import.meta.url), 'utf8'), context);
}
const { geom, presetShapes } = context.L;

test('every non-connector DrawingML preset is in exactly one Shapes gallery category', () => {
  const names = Object.values(geom.MENU).flat();
  const expected = Object.keys(presetShapes).filter(k => !/^(?:line(?:Inv)?|(?:straight|bent|curved)Connector\d)$/.test(k));
  assert.equal(names.length, new Set(names).size);
  assert.deepEqual([...names].sort(), expected.sort());
  assert.deepEqual([...geom.MENU.Rectangles].sort(), ['rect', 'roundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect', 'snip1Rect', 'snip2SameRect', 'snip2DiagRect', 'snipRoundRect'].sort());
  assert.equal(geom.MENU['Equation Shapes'].length, 6);
});

test('gallery entries have real named geometry and visible theme-colored SVG paths', () => {
  for (const name of Object.values(geom.MENU).flat()) {
    assert.equal(geom.get(name).name, name);
    assert.ok(geom.get(name).label);
    const svg = geom.preview(name, 24, true);
    assert.match(svg, /<path d="[^"]+"/, name);
    assert.match(svg, /stroke="currentColor"/, name);
    assert.doesNotMatch(svg, /NaN|Infinity|undefined/, name);
  }
  for (const name of ['line', 'straightConnector1', 'bentConnector3', 'curvedConnector3']) {
    assert.match(geom.preview(name, 24, true), /stroke="currentColor"/);
  }
});
