/* Shared Format Shape task pane. Adapters expose only properties their document
 * model can edit. All changes go through the application's history transaction. */
(function () {
  'use strict';
  const L = window.L, ui = L.ui, { h } = L;
  const F = L.formatPane = {};
  const field = (label, control) => ui.field(label, control);
  const spin = (value, onChange, opts) => ui.spin(Object.assign({ value, onChange, step: 1, dec: 1 }, opts));
  // Keep the percentage and thumb synchronized. Commit on release (or a
  // keyboard step), not on every pointer move: one drag is one undo step.
  const transparency = (value, change) => {
    const range = h('input', { type: 'range', class: 'sb-zoom-range', min: 0, max: 100, step: 1, value: Math.round(value), 'aria-label': 'Transparency' });
    let committed = value;
    const set = v => {
      const n = Math.round(v);
      range.value = String(n);
      range.setAttribute('aria-valuetext', n + '%');
      range.style.setProperty('--gg-zoom-ratio', String(n / 100));
      number.set(n);
      return n;
    };
    const commit = v => {
      const n = set(v);
      if (n !== committed) { committed = n; change(n); }
    };
    const number = spin(value, commit, { min: 0, max: 100, unit: '%', dec: 0 });
    set(value);
    range.addEventListener('input', () => set(Number(range.value)));
    range.addEventListener('change', () => commit(Number(range.value)));
    const wrap = h('span', { class: 'fmt-percent' }, range, number);
    wrap.input = number.input;
    return wrap;
  };
  const select = (items, value, change) => ui.select(items, value, change);
  const sec = (title, ...body) => h('details', { class: 'fmt-section', open: true }, h('summary', { text: title }), ...body);
  const normalRot = v => ((v % 360) + 360) % 360;
  F.inches = (pt, o) => {
    const s = ui.spin(Object.assign({}, o, { value: pt / 72, min: (o.min ?? -4032) / 72, max: (o.max ?? 4032) / 72, step: .01, dec: 2, unit: '"', onChange: v => o.onChange(v * 72) }));
    const set = s.set; s.set = v => set(v / 72); return s;
  };
  // Picture size uses the same 96-dpi conversion as the existing picture
  // format dialogs. The media is already local; no external file is fetched.
  const natural = new Map();
  F.pictureSize = (media, refresh) => {
    if (!media || !L.media?.has(media)) return {};
    if (!natural.has(media)) {
      natural.set(media, {});
      L.loadImage(L.media.url(media)).then(im => {
        natural.set(media, { natW: im.naturalWidth * .75, natH: im.naturalHeight * .75 });
        refresh();
      }).catch(() => {});
    }
    return natural.get(media);
  };
  // Absolute size and scale share a single baseline and never round the model
  // to the displayed measurement. A locked ratio uses the current dimensions.
  F.size = function (s, len, change, baseline) {
    let w = s.w, ht = s.h, locked = !!s.lockAspect;
    const bw = baseline.w || w || 72, bh = baseline.h || ht || 72;
    const update = (key, value) => {
      const oldW = w, oldH = ht;
      if (key === 'w') { w = value; if (locked && oldW) ht = oldH * w / oldW; }
      else { ht = value; if (locked && oldH) w = oldW * ht / oldH; }
      width.set(w); height.set(ht); sw.set(w / bw * 100); sh.set(ht / bh * 100);
      const patch = { [key]: key === 'w' ? w : ht };
      if (locked) Object.assign(patch, { w, h: ht });
      change(patch);
    };
    const height = len(ht, { min: 0.1, onChange: v => update('h', v) });
    const width = len(w, { min: 0.1, onChange: v => update('w', v) });
    const rotation = spin(s.rot || 0, v => change({ rot: normalRot(v) }), { min: -3600, max: 3600, unit: '°' });
    rotation.setDisabled(s.rotate === false);
    const scale = (v, fn) => spin(v, fn, { min: .1, max: 5000, unit: '%', dec: 1 });
    const sh = scale(ht / bh * 100, v => update('h', bh * v / 100));
    const sw = scale(w / bw * 100, v => update('w', bw * v / 100));
    return h('div', { class: 'fmt-fields' }, field('Height', height), field('Width', width), field('Rotation', rotation),
      field('Scale Height', sh), field('Scale Width', sw), ui.check('Lock aspect ratio', locked, v => { locked = v; change({ lockAspect: v }); }));
  };
  F.register = function (tp, adapter) {
    let group = 'shape', page = 'fill', snapshot, targets, shown, pending = false;
    const bases = new WeakMap();
    const selected = () => adapter.selected();
    const same = (a, b) => !!a && !!b && a.length === b.length && a.every((x, i) => x === b[i]);
    const record = () => { const ts = selected(); return { ts, s: ts.length ? adapter.describe(ts) : null }; };
    function draw(body) {
      const { ts, s } = record();
      const priorSections = new Map([...body.querySelectorAll('.fmt-section')].map(el => [el.firstChild.textContent, el.open]));
      targets = ts; snapshot = JSON.stringify(s); shown = s;
      tp.title.firstChild.textContent = L.t(s?.picture ? 'Format Picture' : 'Format Shape');
      L.clear(body);
      if (!s) { body.append(h('div', { class: 'tp-note', text: 'Select a shape or picture to format.' })); return; }
      if (!s.text) group = 'shape';
      const change = (patch, text = false) => {
        if (!same(ts, selected())) return;
        adapter.change(patch, text);
        if ('fill' in patch || 'line' in patch || 'shadow' in patch || 'outline' in patch) setTimeout(() => { if (tp.current === 'formatShape' && !tp.el.hidden && same(ts, selected())) draw(body); }, 0);
      };
      const setPage = (g, p) => { group = g; page = p; draw(body); };
      // Group tabs have side-by-side labels; property tabs stack labels under the icons.
      const tab = (label, icon, active, fn) => ui.button(label, fn, {
        class: 'tb-btn' + (active ? ' on' : ''), html: L.icons.get(icon, 18) + '<span class="tb-lbl">' + ui.ampHTML(label) + '</span>',
        'aria-label': label, 'data-tip': label, role: 'tab', 'aria-selected': String(active),
      });
      const top = h('div', { class: 'fmt-nav fmt-nav-group', role: 'tablist' });
      top.append(tab(s.picture ? L.N('Picture Options') : L.N('Shape Options'), s.picture ? 'picture' : 'autoshapes', group === 'shape', () => setPage('shape', 'fill')));
      if (s.text) top.append(tab(L.N('Text Options'), 'font', group === 'text', () => setPage('text', 'fill')));
      body.append(top);
      const isText = group === 'text';
      const nav = h('div', { class: 'fmt-nav fmt-nav-pages', role: 'tablist' });
      const props = isText ? s.text : s;
      const pages = [];
      if (props.canFill || props.canLine) pages.push(['fill', L.N('Fill & Line'), isText ? 'fontColor' : 'fillColor']);
      if (props.canShadow) pages.push(['effects', L.N('Effects'), isText ? 'shadowText' : 'shadowStyle']);
      if (!isText || s.text.box) pages.push(['size', isText ? L.N('Text Box') : L.N('Size & Properties'), isText ? 'textbox' : 'ruler']);
      if (!isText && s.pictureInfo) pages.push(['picture', L.N('Picture'), 'formatPicture']);
      if (!pages.some(p => p[0] === page)) page = pages[0]?.[0];

      for (const [key, label, icon] of pages) nav.append(tab(label, icon, page === key, () => setPage(group, key)));
      body.append(nav);
      const edit = p => change(p, isText);
      if (page === 'fill') {
        if (props.canFill) {
          const f = props.fill || { t: 'none' };
          const picker = adapter.fillPicker(f, 'fill', v => edit({ fill: v }), isText);
          const kinds = [['none', L.N('No fill')], ['solid', L.N('Solid fill')], ['grad', L.N('Gradient fill')], ['img', L.N('Picture or texture fill')], ['patt', L.N('Pattern fill')]];
          const kind = props.solidOnly ? null : select(kinds, f.t || 'none', async v => {
            if (v === f.t) return;
            const c = f.c || '#4472C4';
            if (v === 'none') edit({ fill: { t: 'none' } });
            else if (v === 'solid') edit({ fill: { t: 'solid', c, a: 1 } });
            else if (v === 'grad') edit({ fill: { t: 'grad', stops: [{ p: 0, c, a: 1 }, { p: 1, c: '#FFFFFF', a: 1 }], ang: 90, path: 'lin' } });
            else if (v === 'patt') edit({ fill: { t: 'patt', fg: c, bg: '#FFFFFF', prst: 'pct50' } });
            else {
              const files = await L.pickFiles('image/*');
              if (files[0]) edit({ fill: { t: 'img', media: L.media.add(files[0], files[0].name) } });
              else kind.value = f.t || 'none';
            }
          });
          body.append(sec(isText ? 'Text Fill' : 'Fill', kind ? field('Fill type', kind) : null, field('Color', picker),
            f.t === 'solid' && props.alpha !== false ? field('Transparency', transparency((1 - (f.a ?? 1)) * 100, v => edit({ fillAlpha: 1 - v / 100 }))) : null));
        }
        if (props.canLine) {
          const ln = props.line || { t: 'none' };
          if (props.simpleLine) body.append(sec('Text Outline', ui.check('Outline', ln.t !== 'none', v => edit({ outline: v }))));
          else body.append(sec(isText ? 'Text Outline' : 'Line',
            field('Line type', select([['none', L.N('No line')], ['solid', L.N('Solid line')]], ln.t === 'none' ? 'none' : 'solid', v => edit({ line: v === 'none' ? { t: 'none' } : { c: ln.c || '#000000', w: ln.w ?? .75, dash: ln.dash || 'solid' } }))),
            field('Color', adapter.fillPicker(ln, 'line', v => edit({ line: v }), isText)),
            field('Width', spin(ln.w ?? .75, v => edit({ lineWidth: v }), { min: 0, max: 1584, step: .25, dec: 2, unit: ' pt' })),
            !isText && adapter.dashes ? field('Dash type', select(adapter.dashes(), ln.dash || 'solid', v => edit({ dash: v }))) : null));
        }
        if (!props.canFill && !props.canLine) body.append(h('div', { class: 'tp-note', text: 'No editable fill or line for this object.' }));
      } else if (page === 'effects') {
        if (props.canShadow) {
          const sh = props.shadow, v = sh || { c: '#000000', a: .5, dx: 3, dy: 3, blur: 0 };
          const distance = Math.hypot(v.dx ?? 3, v.dy ?? 3), angle = normalRot(Math.atan2(v.dy ?? 3, v.dx ?? 3) * 180 / Math.PI);
          const polar = (d, a) => ({ dx: d * Math.cos(a * Math.PI / 180), dy: d * Math.sin(a * Math.PI / 180) });
          body.append(sec('Shadow', ui.check('Shadow', !!sh, on => edit({ shadow: on ? v : null })),
            sh && !props.simpleShadow ? field('Color', adapter.fillPicker({ t: 'solid', c: v.c }, 'color', x => edit({ shadowProps: { c: x.c } }), isText)) : null,
            sh && !props.simpleShadow ? field('Transparency', transparency((1 - (v.a ?? .5)) * 100, n => edit({ shadowProps: { a: 1 - n / 100 } }))) : null,
            sh && !props.simpleShadow ? field('Blur', spin(v.blur || 0, n => edit({ shadowProps: { blur: n } }), { min: 0, max: 100, unit: ' pt' })) : null,
            sh && !props.simpleShadow ? field('Angle', spin(angle, n => edit({ shadowProps: polar(distance, n) }), { min: 0, max: 360, unit: '°' })) : null,
            sh && !props.simpleShadow ? field('Distance', spin(distance, n => edit({ shadowProps: polar(n, angle) }), { min: 0, max: 100, unit: ' pt' })) : null));
        } else body.append(h('div', { class: 'tp-note', text: 'No editable effects for this object.' }));
      } else if (page === 'picture') {
        const pic = s.pictureInfo;
        body.append(sec('Picture Corrections',
          field('Brightness', spin(pic.bright * 100, v => change({ bright: v / 100 }), { min: -100, max: 100, unit: '%', dec: 0 })),
          field('Contrast', spin(pic.contrast * 100, v => change({ contrast: v / 100 }), { min: -100, max: 100, unit: '%', dec: 0 }))),
          sec('Picture Color', field('Color', select(pic.modes, pic.mode, v => change({ pictureMode: v })))));
        if (adapter.pictureDialog) body.append(ui.button('More Picture Options...', adapter.pictureDialog, { class: 'btn' }));
      } else {
        if (!isText && !s.size) body.append(h('div', { class: 'tp-note', text: 'Select one object to edit its size and position.' }));
        if (!isText && s.size) {
          if (!bases.has(ts[0]) || (s.natW && s.natH)) bases.set(ts[0], { w: s.natW || s.w, h: s.natH || s.h });
          body.append(sec('Size', F.size(s, adapter.len, change, bases.get(ts[0]))));
          if (s.natW && s.natH) body.append(h('div', { class: 'tp-note', text: L.t('Original size: Height {0}"  Width {1}"', L.round(s.natH / 72, 2), L.round(s.natW / 72, 2)) }));
          if (adapter.position) body.append(sec('Position', ...adapter.position(s, change)));
        }
        if (s.text && s.text.box && (isText || adapter.textBoxInSize)) {
          const box = s.text.box;
          body.append(sec('Text Box',
            field('Vertical alignment', select([['t', 'Top'], ['ctr', 'Middle'], ['b', 'Bottom']], box.anchor || 't', v => change({ anchor: v }, true))),
            field('Text direction', select([['horz', 'Horizontal'], ['vert', 'Rotate all text 90°'], ['vert270', 'Rotate all text 270°']], box.vert || 'horz', v => change({ vert: v }, true))),
            field('Autofit', select(box.autofitOptions, box.autofit, v => change({ autofit: v }, true))),
            ui.check('Wrap text in shape', box.wrap, v => change({ wrap: v }, true)),
            ...['l','t','r','b'].map((k, i) => field([L.N('Left margin'),L.N('Top margin'),L.N('Right margin'),L.N('Bottom margin')][i], adapter.len(box.ins[i], { min: 0, onChange: v => change({ inset: [k, i, v] }, true) })))));
        }
        if (!isText && s.size) {
          const alt = h('textarea', { rows: 3, 'aria-label': 'Alternative text', class: 'fmt-alt' });
          alt.value = s.alt || '';
          alt.addEventListener('change', () => change({ alt: alt.value }));
          body.append(sec('Alternative text', alt));
        }
        if (!isText && adapter.moreLayout) body.append(ui.button('More Layout Options...', adapter.moreLayout, { class: 'btn' }));
      }
      for (const el of body.querySelectorAll('.fmt-section')) if (priorSections.has(el.firstChild.textContent)) el.open = priorSections.get(el.firstChild.textContent);
    }
    const refresh = body => {
      const { ts, s } = record();
      if (same(ts, targets) && JSON.stringify(s) === snapshot) return;
      // Do not replace an in-progress edit. When selection changes, invalidate
      // the old controls immediately; otherwise redraw once focus leaves them.
      if (same(ts, targets) && body.contains(document.activeElement) && document.activeElement.matches('input[type=text], input[type=range], textarea')) {
        if (!pending) {
          pending = true;
          body.addEventListener('focusout', () => { pending = false; setTimeout(() => { if (tp.current === 'formatShape' && (!body.contains(document.activeElement) || !document.activeElement.matches('input[type=text], input[type=range], textarea'))) refresh(body); }, 0); }, { once: true });
        }
        return;
      }
      draw(body);
    };
    tp.register({ id: 'formatShape', title: 'Format Shape', group: 'drawing', enabled: () => selected().length > 0, render: draw, refresh });
    return { open(p) { if (p) { group = 'shape'; page = p; } else if (tp.current !== 'formatShape' || !shown) { group = 'shape'; page = 'fill'; } tp.show('formatShape'); } };
  };
})();
