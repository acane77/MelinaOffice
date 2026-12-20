/* Oratrice: Format Shape uses slide coordinates, not document anchors. */
(function () {
  'use strict';
  const L = window.L, ui = L.ui, F = L.formatPane, M = L.model, E = () => L.ed;
  const supported = s => s && ['shape','text','line','image','wordart','group'].includes(s.type) && !s.keep?.frame && !s.keep?.media && !s.activeX && !s.sa;
  const selected = () => { const s = E().selected(); return s.length && s.every(supported) ? s : []; };
  const firstRun = s => s.tx?.ps[0]?.rs[0] || s.tx?.ps[0]?.end || {};
  function describe(ss) {
    const s = ss[0], picture = ss.every(s => s.type === 'image'), wa = s.type === 'wordart';
    const r = firstRun(s), tx = s.tx;
    const text = ss.every(s => s.type === 'wordart' || s.tx) ? {
      canFill: true, canLine: true, canShadow: true, fill: wa ? s.wa.fill : r.fill || { t: 'solid', c: r.color || 'tx1' },
      line: wa ? s.wa.line : r.ln, shadow: wa ? s.wa.shadow : r.shd ? r.shdX || { c: '#000000', a: .5, dx: 3, dy: 3 } : null,
      box: tx && ss.every(s => s.tx) ? { anchor: tx.anchor, vert: tx.vert, wrap: tx.wrap !== false, autofit: tx.autofit || 'none',
        autofitOptions: [['none', L.N('Do not Autofit')], ['norm', L.N('Shrink text on overflow')], ['shape', L.N('Resize shape to fit text')]], ins: tx.ins || [7.2,3.6,7.2,3.6] } : null,
    } : null;
    const nat = picture && ss.length === 1 ? F.pictureSize(s.media, () => L.panes.task.refresh('picture')) : {};
    return { picture, size: ss.length === 1, w: s.w, h: s.h, ...nat, x: s.x, y: s.y, rot: s.rot, rotate: ss.every(M.canRotate), lockAspect: s.lockAspect, alt: s.alt,
      pictureInfo: picture ? { bright: s.img?.bright || 0, contrast: s.img?.contrast || 0, mode: s.img?.mode || '', modes: [['', L.N('Automatic')], ['gray', L.N('Grayscale')], ['bw', L.N('Black & White')], ['wash', L.N('Washout')]] } : null,
      canFill: ss.every(s => ['shape','text'].includes(s.type)), canLine: ss.every(s => ['image','line','shape','text'].includes(s.type)),
      canShadow: ss.every(s => ['image','line','shape','text'].includes(s.type)), fill: s.fill, line: s.line, shadow: s.shadow, text };
  }
  function paint(target, p, lineKey = 'line', shadowKey = 'shadow') {
    if ('fill' in p) target.fill = L.clone(p.fill);
    if ('fillAlpha' in p && target.fill?.t === 'solid') target.fill.a = p.fillAlpha;
    if ('line' in p) target[lineKey] = L.clone(p.line);
    if ('lineWidth' in p || 'dash' in p) {
      if (!target[lineKey] || target[lineKey].t === 'none') target[lineKey] = { c: 'tx1', w: .75, dash: 'solid' };
      if ('lineWidth' in p) target[lineKey].w = p.lineWidth;
      if ('dash' in p) target[lineKey].dash = p.dash;
    }
    if ('shadow' in p) target[shadowKey] = L.clone(p.shadow);
    if (p.shadowProps) target[shadowKey] = Object.assign({}, target[shadowKey], p.shadowProps);
  }
  function change(p, text) {
    const ss = selected(); if (!ss.length) return;
    E().commit(L.N('Format Shape'), () => {
      for (const s of ss) {
        if (text) {
          if (s.type === 'wordart') { paint(s.wa, p); continue; }
          if (!s.tx) continue;
          if (['fill','fillAlpha','line','lineWidth','dash','shadow','shadowProps'].some(k => k in p)) for (const para of s.tx.ps) {
            para.end ||= {};
            for (const r of [...para.rs.filter(r => r.fld !== 'math'), para.end]) {
              paint(r, p, 'ln', 'shdX');
              if ('shadow' in p) r.shd = !!p.shadow;
              if (p.shadowProps) r.shd = true;
            }
          }
          for (const k of ['anchor','autofit','wrap']) if (k in p) s.tx[k] = p[k];
          if ('vert' in p) s.tx.vert = p.vert === 'horz' ? undefined : p.vert;
          if (p.inset) { s.tx.ins ||= [7.2,3.6,7.2,3.6]; s.tx.ins[p.inset[1]] = p.inset[2]; }
        } else {
          paint(s, p);
          const ob = { x: s.x, y: s.y, w: s.w, h: s.h };
          for (const k of ['w','h','x','y','rot','lockAspect','alt']) if (k in p) s[k] = p[k];
          if (s.type === 'image' && ['bright','contrast','pictureMode'].some(k => k in p)) {
            s.img ||= {};
            for (const k of ['bright','contrast']) if (k in p) s.img[k] = p[k];
            if ('pictureMode' in p) { if (p.pictureMode) s.img.mode = p.pictureMode; else delete s.img.mode; }
          }
          if (s.type === 'group' && ['w','h','x','y'].some(k => k in p)) M.scaleGroup(s, ob, s);
          const found = E().find(s.id); if (found?.parent) E().fitGroup(found.parent);
        }
      }
    });
  }
  const positionRefs = new WeakMap();
  const position = (s, change) => ['x','y'].flatMap((k, i) => {
    const obj = selected()[0];
    if (!positionRefs.has(obj)) positionRefs.set(obj, {});
    const refs = positionRefs.get(obj);
    let center = refs[k] === 'center';
    const length = () => (k === 'x' ? L.pres.W : L.pres.H) / 2;
    const input = F.inches(s[k] - (center ? length() : 0), { onChange: v => change({ [k]: v + (center ? length() : 0) }) });
    const from = ui.select([['corner', L.N('Top Left Corner')], ['center', L.N('Center')]], center ? 'center' : 'corner', v => { refs[k] = v; center = v === 'center'; input.set((selected()[0]?.[k] ?? s[k]) - (center ? length() : 0)); });
    return [ui.field(i ? 'Vertical position' : 'Horizontal position', input), ui.field('From', from)];
  });
  const pane = F.register(L.panes.task, { selected, describe, change, len: F.inches, position, textBoxInSize: true, pictureDialog: () => L.dlg.formatShape('Picture'),
    dashes: () => L.dlg.DASHES, fillPicker: (f, mode, cb) => L.dlg.fillPicker(f, mode === 'color' ? 'plain' : mode, v => { if (mode !== 'color' || v?.c) cb(v); }) });
  L.shapeFormat = { supported: () => selected().length > 0, open: () => pane.open(), size: () => pane.open('size'), title: () => selected().length && selected().every(s => s.type === 'image') ? L.N('Format Picture...') : L.N('Format Shape...') };
  L.bus.on('slide-modified', () => L.panes.task.refresh('shape'));
})();
