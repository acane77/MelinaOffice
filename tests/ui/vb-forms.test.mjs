// The shared native VBA editor and preview must fit the window, and the
// standard form controls inherit the selected look in all three hosts.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { open, pause } from '../lib/input.mjs';

for (const app of ['ecrivaine','matheuse','oratrice']) {
  test(app+': VBA project ribbon and themed UserForm preview fit the dialog', async () => {
    const look=app==='ecrivaine'?'ribbon2010':app==='matheuse'?'goldengate':'goldengatedark';
    const t=await open(app,{look,width:760,height:720});
    try {
      await t.evaluate('L.vbIde.openNativeProject("addForm")');
      await pause(500);
      const project=await t.evaluate(`(() => {
        const root=document.querySelector('.vb-native-project');
        if(!root)return null;
        const body=root.closest('.dlg-body');
        return {tabs:[...root.querySelectorAll('[role=tab]')].map(b=>b.textContent),
          row:!!root.querySelector('.vb-native-procedure select'),
          ribbonButtons:root.querySelectorAll('.rb-body .tb-btn.rb-large:has(svg.ico[width="32"])').length,
          title:root.closest('.dlg').querySelector('.dlg-ttl').textContent.includes('Code page:'),
          scopeRow:!!root.querySelector(':scope > .vb-ide-status:first-child'),
          fits:body.scrollWidth<=body.clientWidth+1};
      })()`);
      assert.deepEqual(project,{tabs:['Project','Forms','Run & Debug'],row:true,ribbonButtons:19,title:true,scopeRow:false,fits:true});
      if(look==='ribbon2010')assert.equal(await t.evaluate(`(() => {
        const dlg=document.querySelector('.vb-native-project-dlg'),bar=dlg.querySelector('.rb-bar');
        return getComputedStyle(dlg).backgroundImage!=='none'&&
          [dlg.querySelector('.dlg-title'),bar].every(el=>getComputedStyle(el).backgroundImage==='none'&&getComputedStyle(el).backgroundColor==='rgba(0, 0, 0, 0)');
      })()`),true,'the caption and ribbon tabs share the window glass');
      else assert.equal(await t.evaluate(`(() => {
        const ribbon=document.querySelector('.vb-native-ribbon');
        const bar=ribbon.querySelector('.rb-bar').getBoundingClientRect();
        const tabs=ribbon.querySelector('.rb-tabs').getBoundingClientRect();
        const panel=ribbon.querySelector('.rb-panel').getBoundingClientRect();
        return Math.abs((tabs.left+tabs.right)-(bar.left+bar.right))<2&&panel.top-tabs.bottom>=7;
      })()`),true,'Golden Gate tab capsule is centered with space above the panel');
      await t.evaluate(`[...document.querySelectorAll('.vb-native-project button')].find(b=>b.getAttribute('aria-label')==='Control Editor...').click()`);
      await pause(500);
      const design=await t.evaluate(`(() => {
        const body=document.querySelector('.vb-project-design')?.closest('.dlg-body');
        const frame=body?.querySelector('.designer-form');
        return {fits:!!body&&body.scrollWidth<=body.clientWidth+1,
          themed:!!frame?.querySelector('.dlg-title'),
          background:frame?getComputedStyle(frame.querySelector('.vb-form-content')).backgroundColor:null,
          dialog:body?getComputedStyle(body).backgroundColor:null};
      })()`);
      assert.equal(design.fits,true);
      assert.equal(design.themed,true);
      assert.equal(design.background,design.dialog);
      await t.evaluate(`document.querySelector('.vb-project-design').closest('.dlg').querySelector(':scope > .dlg-title > .dlg-x').click()`);
      await pause(400);
      // Directly exercise a wide authored design without running its code.
      await t.evaluate(`(() => {
        const design={name:'WideForm',type:'Form',properties:{Name:'WideForm',Caption:'WideForm',ClientWidth:14000,ClientHeight:3600,BackColor:-2147483633},
          controls:[{id:'toggle',name:'Toggle1',type:'ToggleButton',properties:{Caption:'Toggle',Left:1800,Top:150,Width:1440,Height:420,Value:-1,BackColor:-2147483633}},
            {id:'button',name:'Command1',type:'CommandButton',properties:{Caption:'Run',Left:150,Top:3030,Width:1440,Height:420,BackColor:-2147483633}},
            {id:'defaultButton',name:'Command2',type:'CommandButton',properties:{Caption:'OK',Default:-1,Left:1800,Top:3030,Width:1440,Height:420,BackColor:-2147483633}},
            {id:'label',name:'Label1',type:'Label',properties:{Caption:'RGB',Left:150,Top:900,Width:1440,Height:300,BackStyle:1,BackColor:255}}],
          menus:[]};
        void VO.vbForms.previewNativeForm(design);
      })()`);
      await pause(500);
      const preview=await t.evaluate(`(() => {
        const surface=document.querySelector('.vb-form-fit');
        if(!surface)return null;
        const content=surface.querySelector('.vb-form-content'),body=surface.closest('.dlg-body');
        const client=content.getBoundingClientRect(),scale=client.width/(14000/15);
        const buttons=[['Toggle1',1800,150],['Command1',150,3030],['Command2',1800,3030]];
        const positioned=buttons.every(([name,left,top])=>{
          const el=content.querySelector('[data-control="'+name+'"]'),r=el.getBoundingClientRect();
          return getComputedStyle(el).position==='absolute'&&
            Math.abs(r.left-client.left-left/15*scale)<2&&Math.abs(r.top-client.top-top/15*scale)<2&&
            r.bottom<=client.bottom+1;
        });
        return {fits:body.scrollWidth<=body.clientWidth+1,
          surfaceFits:surface.scrollWidth<=surface.clientWidth+1,positioned,
          themed:!!surface.querySelector('.vb-themed-command.btn'),
          background:getComputedStyle(content).backgroundColor,
          dialog:getComputedStyle(body).backgroundColor,
          literal:getComputedStyle(surface.querySelector('.vb-label')).backgroundColor};
      })()`);
      assert.ok(preview);
      assert.equal(preview.fits,true);
      assert.equal(preview.surfaceFits,true);
      assert.equal(preview.themed,true);
      assert.equal(preview.positioned,true,'themed default, ordinary and toggle buttons keep their twip positions and stay inside the form');
      assert.equal(preview.background,preview.dialog);
      assert.equal(preview.literal,'rgb(255, 0, 0)');
      const togglePaint=() => t.evaluate(`(() => {
        const el=document.querySelector('.vb-form-fit [data-control="Toggle1"]'),style=getComputedStyle(el);
        return {pressed:el.getAttribute('aria-pressed'),paint:[style.backgroundImage,style.backgroundColor,style.boxShadow,style.borderColor,getComputedStyle(el,'::after').opacity]};
      })()`);
      await pause(1200);
      const pressed=await togglePaint();
      assert.equal(pressed.pressed,'true');
      await t.evaluate(`document.querySelector('.vb-form-fit [data-control="Toggle1"]').click()`);
      await pause(1200);
      const released=await togglePaint();
      assert.equal(released.pressed,'false');
      assert.notDeepEqual(pressed.paint,released.paint,'latched ToggleButton retains a visibly pressed face');
      await t.evaluate(`document.querySelector('.vb-form-fit [data-control="Toggle1"]').click()`);
      await pause(1200);
      assert.deepEqual(await togglePaint(),pressed);
      t.clean();
    } finally { await t.close(); }
  });
}

// Translation applies to the editor's chrome, not the VBA identifiers it edits.
test('VBA designer keeps raw control classes, properties and authored captions in a localized UI', async () => {
  const t=await open('ecrivaine',{look:'ribbon2010',lang:'qps',width:900,height:720});
  try {
    await t.evaluate('L.vbIde.openNativeProject("addForm")');
    await pause(500);
    await t.evaluate(`[...document.querySelectorAll('.vb-native-project button')].find(b=>b.getAttribute('aria-label')===L.t('Control Editor...')).click()`);
    await pause(500);
    const result=await t.evaluate(`(() => {
      const design=document.querySelector('.vb-project-design');
      const toolbox=design.querySelector('.vb-project-tools select');
      const props=[...design.querySelectorAll('.vb-project-properties label > span')].map(n=>n.textContent);
      const authored=L.ui.dialog({title:'Name',rawTitle:true,body:L.h('div',{}),buttons:[]});
      const caption=authored.el.querySelector('.dlg-ttl').textContent;
      authored.close();
      return {types:[...toolbox.options].map(o=>[o.value,o.textContent]),props,caption};
    })()`);
    assert.ok(result.types.some(([v,caption])=>v==='CommandButton'&&caption==='CommandButton'));
    assert.ok(result.types.some(([v,caption])=>v==='ToggleButton'&&caption==='ToggleButton'));
    assert.ok(result.props.includes('Name'));
    assert.ok(result.props.includes('Caption'));
    assert.equal(result.caption,'Name');
    t.clean();
  } finally { await t.close(); }
});

test('standalone Visual Basic uses the same File and Debug ribbon layout', async () => {
  const t=await open('ecrivaine',{look:'ribbon2010',width:760,height:720});
  try {
    await t.evaluate('L.vbIde.openStandalone()');
    await pause(500);
    const info=await t.evaluate(`(() => {
      const dlg=document.querySelector('.vb-standalone-project-dlg'),ribbon=dlg.querySelector('.vb-native-ribbon');
      const tabs=[...ribbon.querySelectorAll('[role=tab]')],panels=[...ribbon.querySelectorAll('[role=tabpanel]')];
      const buttons=panels.map(p=>[...p.querySelectorAll('.tb-btn.rb-large:has(svg.ico[width="32"])')]);
      const body=dlg.querySelector('.dlg-body');
      const initial=tabs.find(t=>t.classList.contains('on')).textContent;
      const before=dlg.querySelector('.vb-ide-editor').getBoundingClientRect();
      tabs[1].click();
      const after=dlg.querySelector('.vb-ide-editor').getBoundingClientRect();
      return {tabs:tabs.map(t=>t.textContent),initial,
        counts:buttons.map(bs=>bs.length),
        debugDisabled:buttons[1].map(b=>b.disabled&&b.classList.contains('dis')),
        active:tabs.find(t=>t.classList.contains('on')).textContent,
        hidden:panels.map(p=>p.getAttribute('aria-hidden')==='true'&&p.inert),
        stable:Math.abs(before.top-after.top)<1&&Math.abs(before.height-after.height)<1,
        fits:body.scrollWidth<=body.clientWidth+1,
        fused:getComputedStyle(dlg).backgroundImage!=='none'&&getComputedStyle(ribbon.querySelector('.rb-bar')).backgroundImage==='none'};
    })()`);
    assert.deepEqual(info,{tabs:['File','Debug'],initial:'File',counts:[7,6],debugDisabled:[false,false,true,true,true,true],active:'Debug',hidden:[true,false],stable:true,fits:true,fused:true});
    t.clean();
  } finally { await t.close(); }
});
