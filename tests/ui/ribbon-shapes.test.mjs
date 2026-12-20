// Home's Shapes gallery, its original dropdown fallback, and the popup share the same drawing tools.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { open, pause } from '../lib/input.mjs';

test('Oratrice Home: select a shape, page the gallery, open the popup, and resize the ribbon', async () => {
  const u = await open('oratrice', { look: 'goldengate', width: 2200 });
  try {
    const visible = (selector) => u.evaluate(`!!document.querySelector(${JSON.stringify(selector)})?.getClientRects().length`);
    const ids = () => u.evaluate("[...document.querySelectorAll('.rb-shape-tiles [data-shape]')].map(b => b.dataset.shape)");
    await u.evaluate("L.store.del('recentShapes'); L.bus.emit('recent-shapes'); L.ribbonUI.select('home')");
    await pause(200);
    assert.equal(await visible('.rb-shape-gallery'), true);
    assert.equal(await visible('.rb-adaptive-small'), false);
    const initial = await ids();
    assert.equal(initial.length, 18);
    assert.ok(initial.includes('rect'));
    await u.click(await u.el('.rb-shape-down'));
    assert.notDeepEqual(await ids(), initial);
    await u.click(await u.el('.rb-shape-up'));
    assert.deepEqual(await ids(), initial);
    await u.click(await u.el('.rb-shape-tiles [data-shape="rect"]'));
    assert.deepEqual(await u.evaluate('({ kind: L.ed.tool.kind, geom: L.ed.tool.geom })'), { kind: 'shape', geom: 'rect' });
    await u.key('Escape');
    await u.click(await u.el('.rb-shape-more'));
    assert.equal(await visible('.shape-gallery-menu'), true);
    await u.key('Escape');
    const resize = async (width) => {
      await u.send('Emulation.setDeviceMetricsOverride', { width, height: 800, deviceScaleFactor: 1, mobile: false });
      await pause(350);
    };
    await resize(900);
    assert.equal(await visible('.rb-shape-gallery'), false);
    assert.equal(await visible('.rb-adaptive-small'), true);
    await resize(2200);
    assert.equal(await visible('.rb-shape-gallery'), true);
    assert.equal(await visible('.rb-adaptive-small'), false);
    u.clean();
  } finally { await u.close(); }
});
