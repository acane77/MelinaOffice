/* Ecrivaine: object formatting and the document-relative Layout dialog. */
(function () {
  'use strict';
  const L = window.L, { h } = L, ui = L.ui, F = L.formatPane, DR = () => L.drawing, G = () => L.dlg;
  const current = () => DR().selectedItem();
  const supported = it => it && ['img', 'shape', 'group'].includes(it.t) && !it.keep?.frame && !it.activeX && !it.diagram && !L.ed.readOnly;
  const selected = () => supported(current()) ? [current()] : [];
  const len = (v, o) => G().len(v, o);
  const lock = it => it.lockAspect ?? it.t === 'img';
  function size(it, patch) {
    if (it.t === 'group' && ('w' in patch || 'h' in patch)) {
      const kx = it.w ? (patch.w ?? it.w) / it.w : 1, ky = it.h ? (patch.h ?? it.h) / it.h : 1;
      const sc = g => { for (const k of g.kids || []) { k.x *= kx; k.y *= ky; k.w *= kx; k.h *= ky; sc(k); } };
      sc(it);
    }
    for (const k of ['w', 'h', 'rot', 'lockAspect']) if (k in patch) it[k] = patch[k];
  }
  function textProps(it) {
    if (it.wordart) return { fill: it.fill, line: it.line, canFill: true, canLine: true, canShadow: false };
    if (!DR().takesText(it)) return null;
    const p = it.tb && L.D.firstPara(it.tb.blocks);
    const rp = p && (p.runs.find(r => r.t === 'text')?.rPr || p.rPr) || {};
    const ins = Object.assign({ l: 7.2, t: 3.6, r: 7.2, b: 3.6 }, it.ins);
    return { canFill: true, solidOnly: true, canLine: true, simpleLine: true, line: rp.outline ? {} : { t: 'none' }, canShadow: true, simpleShadow: true, alpha: false,
      fill: { t: 'solid', c: '#' + (rp.color && rp.color !== 'auto' ? rp.color.replace('#','') : '000000') }, shadow: rp.shadow ? {} : null,
      box: { anchor: it.anchor, vert: it.vert, wrap: !it.noWrap, autofit: it.autofit ? 'shape' : 'none',
        autofitOptions: [['none', L.N('Do not Autofit')], ['shape', L.N('Resize shape to fit text')]], ins: [ins.l, ins.t, ins.r, ins.b] } };
  }
  function describe([it]) {
    const picture = it.t === 'img', shape = it.t === 'shape';
    const nat = picture && !it.natW ? F.pictureSize(it.media, () => L.panes.task.refresh('picture')) : {};
    return { picture, size: true, w: it.w, h: it.h, natW: it.natW, natH: it.natH, ...nat, rot: it.rot, lockAspect: lock(it), alt: it.alt,
      pictureInfo: picture ? { bright: it.bright || 0, contrast: it.contrast || 0, mode: it.gray ? 'gray' : it.bw ? 'bw' : it.washout ? 'washout' : '', modes: [['', L.N('Automatic')], ['gray', L.N('Grayscale')], ['bw', L.N('Black & White')], ['washout', L.N('Washout')]] } : null,
      canFill: shape && !it.wordart && !L.geom.isLine(it.geom), canLine: (shape && !it.wordart) || picture, canShadow: shape && !it.wordart,
      fill: it.fill, line: picture ? it.border ? { c: '#' + it.border.color, w: it.border.sz, dash: it.border.val === 'dashed' ? 'dash' : 'solid' } : { t: 'none' } : it.line,
      shadow: it.shadow, text: textProps(it), float: it.float };
  }
  function picker(f, mode, cb, text) {
    const solidOnly = text && !current()?.wordart;
    const line = mode === 'line';
    return ui.colorButton(L.clone(f || { t: 'none' }), {
      mode: mode === 'color' || solidOnly ? 'plain' : mode,
      automatic: false, none: !solidOnly && mode !== 'color', noneText: line ? 'No Line' : 'No Fill',
      paint: v => v?.t === 'none' ? null : line || mode === 'color' ? v?.c : DR().fillCSS(v),
      name: v => !v || v.t === 'none' ? L.t(line ? 'No Line' : 'No Fill') : v.t === 'grad' ? L.t('Gradient') : v.t === 'patt' ? L.t('Pattern') : v.t === 'img' ? L.t('Picture') : ui.colorName(v.c),
      convert: (c, old) => c == null ? { t: 'none' } : line ? Object.assign({}, old?.t !== 'none' ? old : {}, { t: undefined, c, w: old?.w ?? .75 }) : { t: 'solid', c, a: old?.a ?? 1 },
      effects: mode === 'fill' && !solidOnly ? async v => (await G().fillEffects(v)) || undefined : null,
      onChange: v => { if (!(solidOnly && v.t === 'none') && !(mode === 'color' && !v.c)) cb(v); },
    });
  }
  function change(p, text) {
    DR().modifySelected(L.N('Format Shape'), it => {
      if (!text) size(it, p);
      if (text && !it.wordart) {
        if ('anchor' in p) it.anchor = p.anchor;
        if ('vert' in p) it.vert = p.vert === 'horz' ? undefined : p.vert;
        if ('autofit' in p) it.autofit = p.autofit === 'shape';
        if ('wrap' in p) it.noWrap = !p.wrap;
        if (p.inset) { it.ins = Object.assign({ l: 7.2, t: 3.6, r: 7.2, b: 3.6 }, it.ins); it.ins[p.inset[0]] = p.inset[2]; }
        if (p.fill?.c || 'shadow' in p || 'outline' in p) {
          if (!it.tb) it.tb = { kind: 'tb', blocks: [L.D.para([], { jc: 'center' })] };
          L.D.walk(it.tb, (b, container, index, story) => {
            if (b.t !== 'p' || (story && story !== it.tb)) return;
            L.D.touch(b);
            for (const r of [b, ...b.runs.filter(r => r.t === 'text')]) {
              r.rPr ||= {};
              if (p.fill?.c) r.rPr.color = p.fill.c.replace('#', '');
              if ('shadow' in p) r.rPr.shadow = !!p.shadow;
              if ('outline' in p) r.rPr.outline = p.outline;
            }
          });
        }
        return;
      }
      if ('fill' in p) it.fill = L.clone(p.fill);
      if ('fillAlpha' in p && it.fill?.t === 'solid') it.fill.a = p.fillAlpha;
      if ('alt' in p) it.alt = p.alt || undefined;
      if (it.t === 'img') {
        if ('bright' in p) it.bright = p.bright || undefined;
        if ('contrast' in p) it.contrast = p.contrast || undefined;
        if ('pictureMode' in p) { it.gray = p.pictureMode === 'gray' || undefined; it.bw = p.pictureMode === 'bw' || undefined; it.washout = p.pictureMode === 'washout' || undefined; }
        if ('line' in p) it.border = p.line.t === 'none' ? undefined : Object.assign({ val: 'single', sz: .75 }, it.border, { color: p.line.c.replace('#','') });
        if ('lineWidth' in p || 'dash' in p) {
          it.border ||= { val: 'single', sz: .75, color: '000000' };
          if ('lineWidth' in p) it.border.sz = p.lineWidth;
          if ('dash' in p) it.border.val = p.dash === 'solid' ? 'single' : 'dashed';
        }
      } else {
        if ('line' in p) it.line = L.clone(p.line);
        if ('lineWidth' in p || 'dash' in p) {
          if (!it.line || it.line.t === 'none') it.line = { c: '#000000', w: .75, dash: 'solid' };
          if ('lineWidth' in p) it.line.w = p.lineWidth;
          if ('dash' in p) it.line.dash = p.dash;
        }
      }
      if ('shadow' in p) it.shadow = L.clone(p.shadow);
      if (p.shadowProps) it.shadow = Object.assign({}, it.shadow, p.shadowProps);
    });
  }
  const layout = () => {
    const original = current(); if (!supported(original)) return;
    const it = L.clone(original), patch = {}, f = it.float || { posH: { rel: 'column', off: 0 }, posV: { rel: 'paragraph', off: 0 }, dist: { l: 9, r: 9, t: 0, b: 0 }, allowOverlap: true, layoutInCell: true };
    let wrap = it.float ? it.float.wrap : 'inline', dirtyWrap = false, dirtyFloat = false;
    const field = ui.field;
    const pos = (key, horizontal) => {
      const p = f[key], rels = horizontal ? [['column', L.N('Column|layout')], ['character', L.N('Character')], ['page', L.N('Page')], ['margin', L.N('Margin')], ['leftMargin', L.N('Left margin')], ['rightMargin', L.N('Right margin')], ['insideMargin', L.N('Inside margin')], ['outsideMargin', L.N('Outside margin')]] : [['paragraph', L.N('Paragraph')], ['line', L.N('Line')], ['page', L.N('Page')], ['margin', L.N('Margin')], ['topMargin', L.N('Top margin')], ['bottomMargin', L.N('Bottom margin')], ['insideMargin', L.N('Inside margin')], ['outsideMargin', L.N('Outside margin')]];
      const mode = ui.select([['align', L.N('Alignment')], ['off', L.N('Absolute position')], ...(p.pct != null ? [['pct', L.N('Relative position')]] : [])], p.align ? 'align' : p.pct != null ? 'pct' : 'off', update);
      const align = ui.select(horizontal ? [['left', L.N('Left')], ['center', L.N('Centered')], ['right', L.N('Right')], ['inside', L.N('Inside')], ['outside', L.N('Outside')]] : [['top', L.N('Top')], ['center', L.N('Centered')], ['bottom', L.N('Bottom')], ['inside', L.N('Inside')], ['outside', L.N('Outside')]], p.align || (horizontal ? 'left' : 'top'), update);
      const rel = ui.select(rels, p.rel, update);
      const off = len(p.off || 0, { onChange: update }), pct = ui.spin({ value: p.pct || 0, unit: '%' });
      pct.setDisabled(true);
      function enable() { align.disabled = mode.value !== 'align'; off.setDisabled(mode.value !== 'off'); rel.disabled = mode.value === 'pct'; }
      function update() {
        dirtyFloat = true;
        if (mode.value === 'pct') { rel.value = p.rel; f[key] = L.clone(p); }
        else f[key] = Object.assign({ rel: rel.value }, mode.value === 'align' ? { align: align.value } : { off: off.get() });
        enable();
      }
      enable();
      return ui.group(horizontal ? 'Horizontal' : 'Vertical', field('Position type', mode), field('Alignment', align), field('Absolute position', off), p.pct != null ? field('Relative position', pct) : null, field('Relative to', rel));
    };
    const options = ui.group('Options',
      ui.check('Allow overlap', f.allowOverlap !== false, v => { f.allowOverlap = v; dirtyFloat = true; }),
      ui.check('Lock anchor', !!f.locked, v => { f.locked = v; dirtyFloat = true; }),
      ui.check('Layout in table cell', f.layoutInCell !== false, v => { f.layoutInCell = v; dirtyFloat = true; }));
    const position = h('div', { class: 'col' }, pos('posH', true), pos('posV', false), options);
    const side = ui.select([['bothSides', L.N('Both sides')], ['left', L.N('Left only')], ['right', L.N('Right only')], ['largest', L.N('Largest only')]], f.side || 'bothSides', v => { f.side = v; dirtyFloat = true; });
    const distances = ['t','b','l','r'].map((k, i) => field([L.N('Top'),L.N('Bottom'),L.N('Left'),L.N('Right')][i], len(f.dist?.[k] ?? (i > 1 ? 9 : 0), { min: 0, onChange: v => { f.dist ||= { t: 0, b: 0, l: 9, r: 9 }; f.dist[k] = v; dirtyFloat = true; } })));
    const distGroup = ui.group('Distance from text', ...distances);
    function enablePosition() { position.inert = wrap === 'inline'; position.style.opacity = wrap === 'inline' ? '.55' : ''; side.disabled = !['square','tight','through'].includes(wrap); distGroup.inert = !['square','tight','through','topBottom'].includes(wrap); }
    const wrapping = h('div', { class: 'col' }, ui.group('Wrapping style', field('Text Wrapping', ui.select(DR().WRAPS, wrap, v => { wrap = v; dirtyWrap = true; enablePosition(); }))), field('Wrap text', side), distGroup);
    enablePosition();
    // Inline drawings have no anchor. Open Size directly; Position remains
    // inactive until a floating wrapping style is selected.
    const desc = describe([it]);
    const sizeTab = F.size(desc, len, p => Object.assign(patch, p), { w: desc.natW || it.w, h: desc.natH || it.h });
    ui.dialog({ title: 'Layout', width: 440, body: ui.tabs([{ label: 'Position', body: position }, { label: 'Text Wrapping', body: wrapping }, { label: 'Size', body: sizeTab }], wrap === 'inline' ? 2 : 0),
      buttons: [{ label: 'OK', primary: true, onClick: () => {
        if (current() !== original || (!Object.keys(patch).length && !dirtyWrap && !dirtyFloat)) return;
        DR().modifySelected(L.N('Layout'), x => {
          size(x, patch);
          if (dirtyWrap) DR().setWrap(x, wrap);
          if (x.float && dirtyFloat) Object.assign(x.float, f, { wrap, behind: wrap === 'behind' });
        });
      } }, { label: 'Cancel' }] });
  };
  const pane = F.register(L.panes.task, { selected, describe, change, len, fillPicker: picker, moreLayout: layout, pictureDialog: () => G().formatObject('picture'),
    dashes: () => [['solid', L.N('Solid')], ['sysDot', L.N('Round Dot')], ['sysDash', L.N('Square Dot')], ['dot', L.N('Dot')], ['dash', L.N('Dash')], ['dashDot', L.N('Dash Dot')], ['lgDash', L.N('Long Dash')], ['lgDashDot', L.N('Long Dash Dot')], ['lgDashDotDot', L.N('Long Dash Dot Dot')]] });
  L.shapeFormat = { supported: () => selected().length > 0, open: () => pane.open(), size: layout, title: () => current()?.t === 'img' ? L.N('Format Picture...') : L.N('Format Shape...') };
})();
