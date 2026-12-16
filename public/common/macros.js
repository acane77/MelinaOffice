/* Tools ▸ Macros. Ecrivaine, Oratrice and Matheuse fill L.macroHost and open this window after their notices.
   Step Into and Organizer stay disabled: stepping waits for the Visual Basic editor. */
(function (root) {
  'use strict';
  const L = root.L || (root.L = {});

  /** Which of the right-hand buttons do anything. Names are matched without regard to case. */
  L.macroButtonState = function (name, names, enabled) {
    const typed = String(name || '');
    const hit = !!(enabled && typed !== '' && (names || []).some((n) => String(n).toLowerCase() === typed.toLowerCase()));
    const fresh = !!(enabled && typed !== '' && !hit);
    return {
      run: hit,
      step: false,
      edit: hit,
      create: fresh,
      del: hit,
      organizer: false,
      cancel: true,
      primary: hit ? 'run' : fresh ? 'create' : null,
    };
  };

  L.openMacroDialog = function () {
    if (!L.ui || typeof L.ui.dialog !== 'function') return;
    const ui = L.ui;
    const host = L.macroHost;
    const enabled = !!(host && host.enabled);
    const nameInput = L.h('input', { type: 'text', id: 'macro-name', style: 'width:100%', spellcheck: 'false', autocomplete: 'off' });
    const list = L.h('div', { class: 'listbox macro-dlg-list', role: 'listbox', translate: 'no' });
    const where = L.h('select', { id: 'macro-in', disabled: !enabled },
      L.h('option', { value: 'document', text: 'Current Document' }),
      L.h('option', { value: 'all', text: 'All templates and documents' }));
    const desc = L.h('textarea', { id: 'macro-desc', class: 'macro-dlg-desc', readonly: 'readonly', spellcheck: 'false' });
    if (!enabled) { nameInput.disabled = true; desc.disabled = true; }
    const specs = [
      { id: 'run', label: '&Run' },
      { id: 'step', label: '&Step Into' },
      { id: 'edit', label: '&Edit' },
      { id: 'create', label: '&Create' },
      { id: 'del', label: '&Delete' },
      { id: 'organizer', label: 'Or&ganizer...' },
      { id: 'migrate', label: 'Migrate VBA...' },
      { id: 'cancel', label: 'Cancel' },
    ];
    const buttons = {};
    for (const { id, label } of specs) {
      const el = L.h('button', { type: 'button', class: 'btn' + (id === 'cancel' ? ' macro-cancel' : ''), id: id === 'cancel' ? 'macro-cancel' : null, html: ui.ampHTML(label) });
      el._macroKey = label;
      buttons[id] = el;
    }
    let names = [];
    let closeDlg = function () {};
    function typed() { return nameInput.value; }
    function loc() { return where.value === 'all' ? 'all' : 'document'; }
    function exact() {
      const t = typed().toLowerCase();
      return names.find((n) => n.toLowerCase() === t) || null;
    }
    function paint() {
      const state = L.macroButtonState(typed(), names, enabled);
      const hit = exact();
      L.clear(list);
      for (const n of names) {
        const row = L.h('div', { class: 'li' + (hit === n ? ' on' : ''), role: 'option', translate: 'no' }, document.createTextNode(n));
        row.addEventListener('mousedown', (e) => {
          e.preventDefault();
          nameInput.value = n;
          paint();
        });
        row.addEventListener('dblclick', () => { if (L.macroButtonState(n, names, enabled).run) press('run'); });
        list.appendChild(row);
      }
      desc.value = hit && host && host.describe ? host.describe(hit, loc()) : host?.status?.(loc()) || '';
      for (const id of Object.keys(buttons)) {
        if (id === 'migrate') {
          buttons[id].hidden = !host?.canMigrate?.(loc());
          buttons[id].disabled = buttons[id].hidden;
          continue;
        }
        const on = !!state[id] && (!host?.can || host.can(id, hit || typed(), loc()));
        buttons[id].disabled = !on;
        buttons[id].classList.toggle('primary', state.primary === id);
      }
    }
    function reload() {
      const listed = enabled && host && host.names ? host.names(loc()) : [];
      names = (listed || []).map((n) => (typeof n === 'string' ? n : n.name));
      names.sort((a, b) => a.localeCompare(b));
      paint();
    }
    function fail(e) {
      if (e && e.quiet) return;
      const msg = e && e.message ? e.message : String(e || '');
      ui.msg(msg || 'The macro could not run.', { icon: 'error', title: 'Macros' });
    }
    function press(id) {
      if(id==='migrate') {
        if(!host?.canMigrate?.(loc())) return;
        closeDlg();
        Promise.resolve(host.migrate()).catch(fail);
        return;
      }
      const state = L.macroButtonState(typed(), names, enabled);
      if (!state[id] || (host?.can && !host.can(id, exact() || typed(), loc()))) return;
      const name = exact() || typed();
      if (id === 'cancel') { closeDlg(); return; }
      if (id === 'del') {
        const ok = !host.remove || host.remove(name, loc());
        if (!ok) {
          if (loc() === 'all') ui.msg('The macros stored on this computer could not be saved.', { icon: 'error', title: 'Macros' });
          return;
        }
        nameInput.value = '';
        reload();
        return;
      }
      if (id === 'run') {
        closeDlg();
        Promise.resolve(host.run(name, loc())).catch(fail);
        return;
      }
      if (id === 'edit') { closeDlg(); if (host.edit) host.edit(name, loc()); return; }
      if (id === 'create') { closeDlg(); if (host.create) host.create(typed(), loc()); }
    }
    for (const id of Object.keys(buttons)) buttons[id].addEventListener('click', () => press(id));
    nameInput.addEventListener('input', paint);
    where.addEventListener('change', () => { nameInput.value = ''; reload(); });
    const body = L.h('div', { class: 'macro-dlg-body' },
      L.h('div', { class: 'macro-dlg-main' },
        L.h('label', { for: 'macro-name', html: ui.ampHTML('Macro na&me:') }),
        nameInput,
        list,
        L.h('label', { for: 'macro-in', html: ui.ampHTML('M&acros in:') }),
        where,
        L.h('label', { for: 'macro-desc', html: ui.ampHTML('Descr&iption:') }),
        desc),
      L.h('div', { class: 'macro-dlg-side' }, buttons.run, buttons.step, buttons.edit, buttons.create, buttons.del, buttons.organizer, buttons.migrate, buttons.cancel));
    const box = ui.dialog({
      title: 'Macros',
      width: 520,
      body: body,
      buttons: [],
      focus: enabled ? '#macro-name' : '#macro-cancel',
      onOpen: (el) => {
        el.classList.add('macro-dlg');
        el.addEventListener('keydown', (e) => {
          if (e.altKey && !e.ctrlKey && !e.metaKey && e.key.length === 1) {
            const ch = e.key.toLowerCase();
            if (ch === ui.accessKey('Macro na&me:') && !nameInput.disabled) { e.preventDefault(); nameInput.focus(); nameInput.select(); return; }
            if (ch === ui.accessKey('Descr&iption:') && !desc.disabled) { e.preventDefault(); desc.focus(); return; }
            if (ch === ui.accessKey('M&acros in:') && !where.disabled) { e.preventDefault(); where.focus(); return; }
            for (const id of Object.keys(buttons)) {
              if (buttons[id].disabled) continue;
              if (ui.accessKey(buttons[id]._macroKey) === ch) { e.preventDefault(); buttons[id].click(); return; }
            }
          }
          if (e.key === 'Enter' && !e.shiftKey && e.target && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON' && e.target.tagName !== 'SELECT') {
            const state = L.macroButtonState(typed(), names, enabled);
            if (state.primary) { e.preventDefault(); press(state.primary); }
          }
        });
      },
    });
    closeDlg = () => { if (box && box.close) box.close(); };
    reload();
    return box;
  };
})(typeof window !== 'undefined' ? window : globalThis);

/* Native VBA document adapter. The immutable OPC package owns the original
 * binary; history stores only source modules, never CFB streams or trust. */
(function (root) {
  'use strict';
  const L=root.L, RT='http://schemas.microsoft.com/office/2006/relationships/';
  const TYPE='application/vnd.ms-office.vbaProject', baselines=new WeakMap();
  const relation=d=>d?.pkg?.rels(d.pkg.main).find(r=>!r.external && r.type===RT+'vbaProject');
  const legacy=d=>d?.keep?.vibeMacros || d?.extra?.vibeMacros;
  const modules=d=>(d?.macros||[]).filter(m=>m.moduleName);
  const native=d=>!!(relation(d)||modules(d).length);
  const message=(s)=>L.t?L.t(s):s;
  const N=s=>s;
  async function codec() { if(!L.legacy?.vba?.openNative) await L.legacyImport.load(); return L.legacy.vba; }
  async function baseline(d) {
    const r=relation(d); if(!r) return null;
    if(!baselines.has(d.pkg)) {
      try { const v=await codec(); baselines.set(d.pkg,{project:v.openNative(d.pkg.bytes(r.part))}); }
      catch(error) { baselines.set(d.pkg,{error}); }
    }
    return baselines.get(d.pkg);
  }
  // Only procedures exposed by the Macros dialog are candidates for deletion.
  // Match physical lines (not whitespace across line breaks).
  const macroHeader=/^[ \t]*(?:(?:Public|Static)[ \t]+)*Sub[ \t]+([\w\u0080-\uffff]+)[ \t]*(?:\([ \t]*\))?[ \t]*(?:'[^\r\n]*)?$/i;
  function entries(m) {
    if(m.kind!=='standard' || m.private || /^\s*Option\s+Private\s+Module\b/im.test(m.source)) return [];
    return m.source.split(/\r\n|\r|\n/).flatMap(line=>{const hit=macroHeader.exec(line);return hit?[hit[1]]:[];});
  }
  function names(d) {
    const ms=modules(d), counts=new Map();
    for(const m of ms) for(const n of entries(m)) counts.set(n.toLowerCase(),(counts.get(n.toLowerCase())||0)+1);
    return ms.flatMap(m=>entries(m).map(n=>counts.get(n.toLowerCase())>1?m.moduleName+'.'+n:n));
  }
  function find(d,name) {
    const key=String(name).toLowerCase(), matches=[];
    for(const m of modules(d)) for(const n of entries(m)) if(n.toLowerCase()===key || (m.moduleName+'.'+n).toLowerCase()===key) matches.push({...m,name});
    return matches.length===1?matches[0]:null;
  }
  // Binding edits require native document-module creation/deletion, a later milestone.
  function excelBindings(d) { return Array.isArray(d.sheets) ? JSON.stringify([d.codeName || '',d.sheets.map(s=>s.codeName||'').sort()]) : null; }
  async function adopt(d) {
    if(!relation(d)) return false;
    const b=await baseline(d);
    if(b && b.excelBindings===undefined) b.excelBindings=excelBindings(d);
    if(b.project && !b.project.protected) d.macros=b.project.modules.map(m=>({moduleName:m.name,name:m.name,kind:m.kind,source:m.source,readOnly:!!m.readOnly,private:!!m.private}));
    return true;
  }
  function editable(d,name) {
    const b=d?.pkg && baselines.get(d.pkg);
    if(relation(d) && (!b?.project || b.project.protected || d.pkg.rels(relation(d).part).some(r=>/signature/i.test(r.type)))) return false;
    const m=find(d,name);
    return m ? !m.readOnly : (!legacy(d) || !d.macros?.length || modules(d).length>0);
  }
  // A macro is a procedure, not necessarily a whole module. Preserve every
  // other physical line, its line ending, and all unrelated attributes.
  // Refuse ambiguous/malformed or conditionally declared procedures rather
  // than guessing where their source ends.
  function deletion(d,name) {
    const m=find(d,name);
    if(!m || !editable(d,name)) return null;
    const proc=String(name).split('.').pop().toLowerCase();
    const lines=String(m.source).match(/[^\r\n]*(?:\r\n|\r|\n|$)/g).filter(Boolean);
    const plain=line=>line.replace(/[\r\n]+$/,'');
    const continued=line=>/[ \t]_[ \t]*$/.test(plain(line||''));
    let depth=0, start=-1, end=-1;
    for(let i=0;i<lines.length;i++) {
      const line=plain(lines[i]);
      if(/^\s*#If\b/i.test(line)) depth++;
      else if(/^\s*#End\s+If\b/i.test(line)) {if(--depth<0)return null;}
      else if(/^\s*#Else(?:If)?\b/i.test(line) && !depth) return null;
      const hit=macroHeader.exec(line);
      if(hit?.[1].toLowerCase()===proc) {
        if(start>=0 || depth || continued(lines[i-1])) return null;
        start=i;
      } else if(start>=0 && end<0) {
        if(/^\s*(?:(?:Public|Private|Friend|Static|Global)\s+)*(?:Sub|Function|Property)\b/i.test(line)) return null;
        if(/^\s*End[ \t]+Sub[ \t]*(?:'[^\r\n]*)?$/i.test(line)) {
          if(depth || continued(lines[i-1])) return null;
          end=i;
        }
      }
    }
    if(start<0 || end<0 || depth) return null;
    const attribute=new RegExp('^[ \t]*Attribute[ \t]+'+proc.replace(/[.*+?^\${}()|[\]\\]/g,'\\$&')+'\\.','i');
    const source=lines.filter((line,i)=>(i<start || i>end) && !attribute.test(line)).join('');
    const original=d.pkg && baselines.get(d.pkg)?.project?.modules.some(x=>x.name===m.moduleName);
    // Keep imported module identity even if now empty. A new module with
    // nothing except its own name need not be materialized in the package.
    const empty=!source.replace(/^[ \t]*Attribute[ \t]+VB_Name[ \t]*=[^\r\n]*(?:\r\n|\r|\n|$)/im,'').trim();
    return {moduleName:m.moduleName,source,drop:!original && empty};
  }
  function remove(d,name,change) {
    const edit=deletion(d,name);
    if(!edit) return false;
    return change(N('Delete Macro'),next=>{
      const i=next.findIndex(x=>x.moduleName===edit.moduleName);
      if(edit.drop) next.splice(i,1);
      else next[i]={...next[i],source:edit.source};
    });
  }
  function record(d,name,source) {
    const m=find(d,name);
    if(m) {
      const originalAttrs=m.source.match(/^\s*Attribute[^\r\n]*/gim)||[];
      if(m.projectId && originalAttrs.length===1 && !/^\s*Attribute\b/im.test(source))
        source=originalAttrs[0].trim()+'\r\n'+source;
      const nextAttrs=String(source).match(/^\s*Attribute[^\r\n]*/gim)||[];
      if(JSON.stringify(originalAttrs.map(s=>s.trim()))!==JSON.stringify(nextAttrs.map(s=>s.trim())))
        throw new Error(message(N('Hidden VBA attributes cannot be changed in this editor.')));
      const eol=m.source.includes('\r\n')?'\r\n':m.source.includes('\r')?'\r':'\n';
      return {...m,name:m.moduleName,source:String(source).replace(/\r\n|\r|\n/g,eol)};
    }
    const used=new Set(modules(d).flatMap(m=>[m.moduleName.toLowerCase(),...entries(m).map(n=>n.toLowerCase())])); let i=1;
    while(used.has('module'+i) || ('module'+i)===String(name).toLowerCase()) i++;
    const b=d?.pkg && baselines.get(d.pkg);
    const streams=new Set(b?.project?.cfb.entries.map(e=>e.path.toLowerCase())||[]);
    while(used.has('module'+i) || streams.has('vba/module'+i) || ('module'+i)===String(name).toLowerCase()) i++;
    const moduleName='Module'+i;
    return {moduleName,name:moduleName,kind:'standard',source:'Attribute VB_Name = "'+moduleName+'"\r\n'+String(source).replace(/\r\n|\r|\n/g,'\r\n'),
      projectId:modules(d)[0]?.projectId || '{'+L.opc.uuid().toUpperCase()+'}'};
  }
  // Document code has no network provider or host file-picker access in the
  // first execution milestone. Virtual VB filesystem and document IR are
  // still scoped to the existing VM. Standalone VB6 scripts/forms are untouched.
  function restrictHost(host,macros,engine) {
    if(!macros.some(m=>m.moduleName)) return host;
    const denied=()=>{throw new engine.VBError('External access is not available to native VBA macros',70);};
    return Object.create(host,{
      dataFetch:{value:denied}, dataHttpAuthorize:{value:async()=>false},
      openFile:{value:denied},saveFile:{value:denied},createForm:{value:null}
    });
  }
  function runtime(d, name, source) {
    const m=find(d,name);
    if(source!=null && !m) return [...modules(d).filter(x=>x.kind==='standard'),record(d,name,source)];
    return modules(d).filter(x=>x.kind==='standard').map(x=>m && x.moduleName===m.moduleName && source!=null?{...x,source}:x);
  }
  async function authorize(d,current) {
    if(!L.ui?.msg) return false;
    const before=JSON.stringify(d.macros);
    const result=await L.ui.msg(message(N('Run code from this VBA project? Only run macros you trust.')),{title:'Macros',icon:'warn',buttons:['Run','Cancel'],def:1});
    return result===0 && current()===d && JSON.stringify(d.macros)===before;
  }
  function canMigrate(d) { return !!(legacy(d) && !native(d) && d.macros?.length); }
  async function migrate(d,current,change) {
    if(!canMigrate(d)) return false;
    const snapshot=JSON.stringify(d.macros), v=await codec();
    const names=new Set(d.macros.map(m=>String(m.name).toLowerCase()));
    const id='{'+L.opc.uuid().toUpperCase()+'}', records=[];
    let i=1;
    for(const m of d.macros) {
      while(names.has('melinamodule'+i)) i++;
      const moduleName='MelinaModule'+i++;
      const source='Attribute VB_Name = "'+moduleName+'"\r\n'+String(m.source).replace(/\r\n|\r|\n/g,'\r\n');
      const item={moduleName,name:moduleName,kind:'standard',source,projectId:id};
      if(!entries(item).some(n=>n.toLowerCase()===String(m.name).toLowerCase())) throw new Error(message(N('A legacy macro could not be converted to a public VBA procedure.')));
      v.encode(source,1252); records.push(item);
    }
    const result=await L.vb.compileDraft(records);
    if(!result.valid) throw new Error(message(N('The legacy macros could not be compiled for migration.')));
    const choice=await L.ui.msg(message(N('Convert these legacy macros to a native VBA project? Save in a macro-enabled format. Microsoft Office compatibility must still be checked.')),{title:'Macros',icon:'question',buttons:['OK','Cancel'],def:1});
    if(choice!==0 || current()!==d || JSON.stringify(d.macros)!==snapshot) return false;
    return change(N('Migrate Macros'),next=>next.splice(0,next.length,...records));
  }
  function hostModules(d,main) {
    const doc=(name,guid)=>({name,kind:'document',source:'Attribute VB_Base = "0{'+guid+'}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n'});
    if(main==='word/document.xml') return [doc('ThisDocument','00020906-0000-0000-C000-000000000046')];
    if(main==='xl/workbook.xml') return [doc(d.codeName || 'ThisWorkbook','00020819-0000-0000-C000-000000000046'),...d.sheets.map((s,i)=>doc(s.codeName||'Sheet'+(i+1),'00020820-0000-0000-C000-000000000046'))];
    return [];
  }
  const macroVariant={docx:'docm',dotx:'dotm',xlsx:'xlsm',xltx:'xltm',pptx:'pptm',ppsx:'ppsm',potx:'potm'};
  function preferred(d,current,fallback) {
    if(!modules(d).length) return current;
    const format=L.opc.formats[current]?current:fallback;
    return macroVariant[format]||format;
  }
  function status(d) {
    const b=d?.pkg && baselines.get(d.pkg);
    if(b?.error) return message(N('This VBA project could not be read. Its original binary is preserved.'));
    if(b?.project?.protected) return message(N('This VBA project is protected.'));
    return '';
  }
  function prepare(d,main,format) {
    if(!format.macro && modules(d).length && !relation(d)) throw new Error(message(N('Save this document in a macro-enabled file format to keep the VBA project.')));
    if(format.macro && modules(d).length && !relation(d) && main==='xl/workbook.xml') {
      if(!d.codeName) d.codeName='ThisWorkbook';
      const names=new Set([d.codeName.toLowerCase(),...d.sheets.filter(s=>s.codeName).map(s=>s.codeName.toLowerCase())]);
      let i=1; for(const s of d.sheets) if(!s.codeName) {while(names.has('sheet'+i))i++;s.codeName='Sheet'+i++;names.add(s.codeName.toLowerCase());}
    }
  }
  function bSourceChanged(d,m) {
    const b=baselines.get(d.pkg);
    return b?.project?.modules.find(x=>x.name===m.moduleName)?.source!==m.source;
  }
  // MS-OFFMACRO2: Word records public macro names separately from module
  // source. Insert new descriptors without rewriting existing events or XML.
  function wordData(xml,projectName,ms,removed,added) {
    const ns='http://schemas.microsoft.com/office/word/2006/wordml';
    xml=xml.replace(/^\uFEFF/,'');
    let root=L.xmlTree.parse(xml,{strict:true,source:true});
    if(root?.namespaceURI!==ns || root.localName!=='vbaSuppData') throw new Error(message(N('Invalid Word VBA supplemental data')));
    let list=root.children.find(e=>e.namespaceURI===ns && e.localName==='mcds');
    const descriptors=(list?.children||[]).filter(e=>e.namespaceURI===ns && e.localName==='mcd');
    const cuts=descriptors.filter(e=>removed.has((e.getAttributeNS(ns,'macroName')||e.getAttributeNS(ns,'name')||'').toUpperCase())).map(e=>L.xmlTree.source.get(e)).sort((a,b)=>b.start-a.start);
    if(cuts.length) {
      for(const cut of cuts) xml=xml.slice(0,cut.start)+xml.slice(cut.end);
      root=L.xmlTree.parse(xml,{strict:true,source:true});
      list=root.children.find(e=>e.namespaceURI===ns && e.localName==='mcds');
    }
    const names=new Set((list?.children||[]).filter(e=>e.namespaceURI===ns && e.localName==='mcd').map(e=>e.getAttributeNS(ns,'macroName')));
    let fragment='';
    for(const m of ms) for(const proc of entries(m)) {
      const name=projectName+'.'+m.moduleName+'.'+proc, upper=name.toUpperCase();
      if(names.has(upper) || !added.has(upper)) continue;
      names.add(upper);
      fragment+='<wne:mcd xmlns:wne="'+ns+'" wne:macroName="'+L.opc.esc(upper)+'" wne:name="'+L.opc.esc(name)+'" wne:bEncrypt="00" wne:cmg="56"/>';
    }
    if(!fragment) return xml;
    const node=list||root, info=L.xmlTree.source.get(node);
    if(!list) fragment='<wne:mcds xmlns:wne="'+ns+'">'+fragment+'</wne:mcds>';
    if(info.openEnd===info.end)
      return xml.slice(0,info.openEnd-2)+'>'+fragment+'</'+node.nodeName+'>'+xml.slice(info.end);
    const close=xml.lastIndexOf('</',info.end-1);
    return xml.slice(0,close)+fragment+xml.slice(close);
  }
  async function finish(d,pack,main,format) {
    if(!native(d)) return false;
    const rel=relation(d), ms=modules(d), writer=pack.writer;
    if(!format.macro) {
      if(ms.length && (!rel || ms.some(m=>bSourceChanged(d,m)))) throw new Error(message(N('Save this document in a macro-enabled file format to keep the VBA project.')));
      return true;
    }
    const b=await baseline(d);
    if(rel && b?.excelBindings!=null && b.excelBindings!==excelBindings(d))
      throw new Error(message(N('Saving changes to sheet VBA bindings is not supported yet. Undo the sheet additions, copies or deletions before saving this VBA project.')));
    if(rel && (!b?.project || !ms.length)) return true; // untouched opaque carry
    const v=await codec();
    let bytes, additions=[];
    if(rel) {
      const edits=Object.create(null);
      for(const m of ms) {
        const original=b.project.modules.find(x=>x.name===m.moduleName);
        if(!original) {additions.push({name:m.moduleName,kind:m.kind,source:m.source});continue;}
        if(original.source!==m.source) edits[m.moduleName]=m.source;
      }
      if(!Object.keys(edits).length && !additions.length) return true;
      if(d.pkg.rels(rel.part).some(r=>/signature/i.test(r.type))) throw new Error(message(N('Editing signed VBA projects is not supported yet.')));
      bytes=v.writeNative(b.project,edits,additions);
    } else {
      bytes=v.createNative([...hostModules(d,main),...ms.map(m=>({name:m.moduleName,kind:m.kind,source:m.source.replace(/^Attribute VB_Name[^\r\n]*(?:\r\n|\r|\n)/i,'')}))],ms[0].projectId);
    }
    const owner=pack.part(main), part=rel?writer.claim(rel.part,'regenerated',writer.target(d.pkg,rel.part)):pack.part(main.replace(/[^/]+$/,'vbaProject.bin'));
    writer.put(part,bytes,TYPE);
    writer.rels(owner).add(RT+'vbaProject',L.opc.relative(owner,part),false,rel?.id);
    const supplemental=rel && d.pkg.rels(rel.part).find(r=>!r.external && r.type===RT+'wordVbaData');
    const projectName=rel?b.project.name:'VBAProject';
    const macroKeys=(moduleName,source,kind,priv)=>entries({source,kind,private:priv}).map(n=>(projectName+'.'+moduleName+'.'+n).toUpperCase());
    const beforeNames=new Set((b?.project?.modules||[]).flatMap(m=>macroKeys(m.name,m.source,m.kind,m.private)));
    const afterNames=new Set(ms.flatMap(m=>macroKeys(m.moduleName,m.source,m.kind,m.private)));
    const removed=new Set([...beforeNames].filter(n=>!afterNames.has(n)));
    const addedNames=new Set([...afterNames].filter(n=>!beforeNames.has(n)));
    const updateWord=main==='word/document.xml' && (!rel || removed.size || addedNames.size);
    if(rel) for(const r of d.pkg.rels(rel.part)) {
      if(updateWord && r.id===supplemental?.id) continue;
      writer.keepRel(part,{source:d.pkg.id,owner:rel.part,...r});
    }
    if(updateWord) {
      const supp=supplemental?writer.claim(supplemental.part,'merged',writer.target(d.pkg,supplemental.part)):pack.part('word/vbaData.xml');
      const original=supplemental?d.pkg.text(supplemental.part):'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>';
      const records=ms.filter(m=>macroKeys(m.moduleName,m.source,m.kind,m.private).some(n=>addedNames.has(n)));
      writer.put(supp,wordData(original,projectName,records,removed,addedNames),'application/vnd.ms-word.vbaData+xml');
      writer.rels(part).add(RT+'wordVbaData',L.opc.relative(part,supp),false,supplemental?.id);
      if(supplemental) writer.carryRels(d.pkg,supplemental.part,supp);
    }
    // Only an explicitly migrated project can reach this new-project branch
    // with a legacy XML part. Omit it in the output after native bytes exist.
    if(!rel && legacy(d)) {
      const old=legacy(d);
      for(const item of [old.item,old.props]) if(item && d.pkg?.has(item)) writer.omit(item,'Legacy macro storage replaced by the native VBA project.',{notify:false});
    }
    return true;
  }
  L.nativeMacros={native,imported:relation,legacy,modules,names,entries,find,adopt,editable,deletion,remove,record,runtime,authorize,prepare,finish,baseline,preferred,status,restrictHost,canMigrate,migrate};
})(typeof window !== 'undefined' ? window : globalThis);
