/* MS-OFORMS 2.2/2.3/2.4 (Microsoft Open Specifications).
 * Native FormControl and OleSiteConcrete records, not VB6 FRX. All reads are
 * bounded by the enclosing record/site, and the original CFB stays authoritative.
 * https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/
 */
(function(root){
  'use strict';
  const V=root.L.legacy.vba;
  const fail=msg=>{throw new Error('MSForms: '+msg);};
  const twips=n=>Math.round(n*1440/2540);
  class Cursor {
    constructor(bytes){if(!(bytes instanceof Uint8Array))fail('Missing stream');this.bytes=bytes;this.v=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);this.p=0;this.end=bytes.length;this.base=0;}
    take(n){if(!Number.isSafeInteger(n)||n<0||this.p+n>this.end)fail('Truncated record');const p=this.p;this.p+=n;return p;}
    u8(){return this.v.getUint8(this.take(1));}
    u16(){return this.v.getUint16(this.take(2),true);}
    u32(){return this.v.getUint32(this.take(4),true);}
    align(n=4){this.take((n-(this.p-this.base)%n)%n);}
    field(n){this.align(n);return n===1?this.u8():n===2?this.u16():this.u32();}
    sub(n){const p=this.take(n);return this.bytes.subarray(p,p+n);}
    string(flag){if(flag==null)return '';const n=flag&0x7fffffff;if(n>1024*1024)fail('String too large');const b=this.sub(n);let s='';
      if(flag>>>31){for(let i=0;i<b.length;i+=4096)s+=String.fromCharCode(...b.subarray(i,i+4096));}
      else {if(n%2)fail('Odd UTF-16 string');s=new TextDecoder('utf-16le').decode(b);}
      this.align();return s;}
    pair(){return [this.u32()|0,this.u32()|0].map(twips);}
    record(version,wide=false){const start=this.p;if(this.u16()!==version)fail('Unknown record version');const n=this.u16(),end=this.p+n;if(end>this.end||n<(wide?8:4))fail('Invalid record length');const oldEnd=this.end,oldBase=this.base;this.end=end;this.base=start;const lo=this.u32(),hi=wide?this.u32():0;
      return {has:i=>i<32?!!(lo&(1<<i)):!!(hi&(1<<(i-32))),lo,hi,finish:()=>{if(this.p>end)fail('Record overrun');this.p=end;this.end=oldEnd;this.base=oldBase;}};}
  }
  function fields(c,r,defs,locations){const out={};for(const [bit,name,size] of defs)if(r.has(bit)){out[name]=c.field(size);if(locations)locations[name]=c.p-size;}c.align();return out;}
  const siteDefs=[[0,'name',4],[1,'tag',4],[2,'id',4],[3,'help',4],[4,'flags',4],[5,'size',4],[6,'tab',2],[7,'type',2],[9,'group',2],[11,'tip',4],[12,'license',4],[13,'source',4],[14,'row',4]];
  const formDefs=[[1,'BackColor',4],[2,'ForeColor',4],[3,'next',4],[6,'flags',4],[7,'border',1],[8,'pointer',1],[9,'scroll',1],[13,'groups',4],[15,'mouseIcon',2],[16,'cycle',1],[17,'effect',1],[18,'borderColor',4],[19,'caption',4],[20,'font',2],[21,'picture',2],[22,'zoom',4],[23,'pictureAlignment',1],[25,'pictureSize',1],[26,'cookie',4],[27,'buffer',4]];
  const buttons=[[0,'ForeColor',4],[1,'BackColor',4],[2,'flags',4],[3,'caption',4],[4,'picturePosition',4],[6,'pointer',1]];
  const labels=[...buttons,[7,'borderColor',4],[8,'BorderStyle',2],[9,'effect',2],[10,'picture',2],[11,'accelerator',2],[12,'mouseIcon',2]];
  const command=[...buttons,[7,'picture',2],[8,'accelerator',2],[10,'mouseIcon',2]];
  const morph=[[0,'flags',4],[1,'BackColor',4],[2,'ForeColor',4],[3,'MaxLength',4],[4,'BorderStyle',1],[5,'ScrollBars',1],[6,'display',1],[7,'pointer',1],[9,'password',2],[10,'listWidth',4],[11,'bound',2],[12,'textColumn',2],[13,'columns',2],[14,'rows',2],[15,'columnInfo',2],[16,'match',1],[17,'listStyle',1],[18,'dropWhen',1],[20,'dropStyle',1],[21,'MultiSelect',1],[22,'value',4],[23,'caption',4],[24,'picturePosition',4],[25,'borderColor',4],[26,'effect',4],[27,'mouseIcon',2],[28,'picture',2],[29,'accelerator',2],[32,'group',4]];
  const types={12:'Image',16:'SpinButton',17:'CommandButton',18:'TabStrip',21:'Label',23:'TextBox',24:'ListBox',25:'ComboBox',26:'CheckBox',27:'OptionButton',28:'ToggleButton',47:'ScrollBar'};
  const writableTypes=Object.freeze(Object.fromEntries(Object.entries(types).map(([index,type])=>[type,Number(index)])));
  const displayStyles={TextBox:1,ListBox:2,ComboBox:3,CheckBox:4,OptionButton:5,ToggleButton:6};
  const colors=(p,d)=>{for(const k of ['BackColor','ForeColor'])if(d[k]!=null)p[k]=d[k]|0;};
  const rangeHead=[[0,'ForeColor',4],[1,'BackColor',4],[2,'flags',4]];
  const rangeCore=[[5,'Min',4],[6,'Max',4],[7,'Value',4]];
  const rangeDefs={
    16:[...rangeHead,...rangeCore,[8,'prev',4],[9,'next',4],[10,'SmallChange',4],[11,'Orientation',4],[12,'Delay',4],[13,'mouseIcon',2],[14,'pointer',1]],
    47:[...rangeHead,[4,'pointer',1],...rangeCore,[9,'prev',4],[10,'next',4],[11,'SmallChange',4],[12,'LargeChange',4],
      [13,'Orientation',4],[14,'thumb',2],[15,'Delay',4],[16,'mouseIcon',2]],
  };
  const imageDefs=[[2,'BorderColor',4],[3,'BackColor',4],[4,'BorderStyle',1],[5,'pointer',1],[6,'PictureSizeMode',1],
    [7,'effect',1],[9,'picture',2],[10,'PictureAlignment',1],[12,'flags',4],[13,'mouseIcon',2]];
  const tabDefs=[[0,'selected',4],[1,'BackColor',4],[2,'ForeColor',4],[5,'items',4],[6,'pointer',1],
    [8,'TabOrientation',4],[9,'TabStyle',4],[11,'fixedWidth',4],[12,'fixedHeight',4],[15,'tips',4],
    [17,'names',4],[18,'flags',4],[20,'allocated',4],[21,'tags',4],[22,'tabData',4],[23,'accelerators',4],[24,'mouseIcon',2]];
  const stdPicture=Uint8Array.of(4,82,227,11,145,143,206,17,157,227,0,170,0,75,184,81);
  const maxPictureBytes=8*1024*1024;
  function imageType(b) {
    if([137,80,78,71,13,10,26,10].every((n,i)=>b[i]===n))return 'png';
    if(b[0]===255&&b[1]===216&&b[2]===255)return 'jpeg';
    if(b[0]===71&&b[1]===73&&b[2]===70&&b[3]===56&&(b[4]===55||b[4]===57)&&b[5]===97)return 'gif';
    if(b[0]===66&&b[1]===77)return 'bmp';
    if(b[0]===0&&b[1]===0&&b[2]===1&&b[3]===0)return 'x-icon';
    return null;
  }
  function pictureData(data) {
    const mime=imageType(data);
    if(!mime||data.length>maxPictureBytes)fail('Unsupported image format or size');
    let binary='';
    for(let i=0;i<data.length;i+=8192)binary+=String.fromCharCode(...data.subarray(i,i+8192));
    return 'data:image/'+mime+';base64,'+btoa(binary);
  }
  function readPicture(c,render=false) {
    if(!c.sub(stdPicture.length).every((n,i)=>n===stdPicture[i]))fail('Unknown picture format');
    if(c.u32()!==0x746c)fail('Invalid StdPicture preamble');
    const data=c.sub(c.u32());
    return render&&data.length?pictureData(data):'';
  }
  V.formPicture=async file=>{
    if(file.size>maxPictureBytes)fail('Image is too large');
    const data=new Uint8Array(await file.arrayBuffer());
    if(imageType(data)==='png')fail('Native Forms pictures use GIF, JPEG, BMP or ICO');
    return pictureData(data);
  };
  function writePicture(value) {
    const match=typeof value==='string'&&/^data:image\/(jpeg|gif|bmp|x-icon);base64,/.exec(value);
    if(!match||value.length>maxPictureBytes*4/3+32)fail('Unsupported image format or size');
    let data;
    try{data=Uint8Array.from(atob(value.slice(match[0].length)),c=>c.charCodeAt(0));}
    catch(_){fail('Invalid picture data');}
    if(data.length>maxPictureBytes||imageType(data)!==match[1])fail('Invalid picture type or size');
    return joinBytes(stdPicture,word(0x746c),word(data.length),data);
  }
  function readImage(c,r,p,trace) {
    if(!r.has(8)||r.lo&~0x3ffc)fail('Invalid Image properties');
    const d=fields(c,r,imageDefs);
    colors(p,d);
    if(d.flags!=null)p.Enabled=d.flags&2?-1:0;
    for(const key of ['BorderColor','BorderStyle','PictureAlignment','PictureSizeMode'])if(d[key]!=null)p[key]=d[key];
    p.Stretch=d.PictureSizeMode===1?-1:0;
    if(trace)trace.sizePairAt=c.p;
    [p.Width,p.Height]=c.pair();
    r.finish();
    if(d.picture!=null){
      if(d.picture!==0xffff)fail('Invalid Image picture marker');
      const start=c.p;
      p.Picture=readPicture(c,true);
      if(trace)trace.picture={start,end:c.p};
    }
    if(d.mouseIcon!=null)readPicture(c);
  }
  function readTabs(c,r,p,trace) {
    if(!r.has(4)||!r.has(19)||r.lo&~0x1febf77)fail('Invalid TabStrip properties');
    const d=fields(c,r,tabDefs);
    colors(p,d);
    if(d.flags!=null)p.Enabled=d.flags&2?-1:0;
    if(trace)trace.sizePairAt=c.p;
    [p.Width,p.Height]=c.pair();
    const strings=key=>{
      if(d[key]==null)return null;
      const a=new Cursor(c.sub(d[key])),items=[];
      while(a.p<a.end){
        if(items.length===1000)fail('Too many tabs');
        const size=a.u32(),chars=size&0x7fffffff;
        if(chars>10000)fail('Tab string too large');
        items.push(a.string(size>>>31?size:chars*2));
      }
      return items;
    };
    const items=strings('items')||[],tips=strings('tips'),names=strings('names'),tags=strings('tags'),keys=strings('accelerators');
    if([tips,names,tags,keys].some(a=>a&&a.length!==items.length)||d.tabData!=null&&d.tabData!==items.length)fail('Unmatched tab properties');
    p.Tab=d.selected==null?0:d.selected|0;
    p.TabOrientation=d.TabOrientation??0;
    p.Style=d.TabStyle??0;
    p.TabMaxWidth=twips(d.fixedWidth||0);
    p.TabHeight=twips(d.fixedHeight||0);
    r.finish();
    if(d.mouseIcon!=null)readPicture(c);
    textProps(c,p);
    p.Tabs=items.map((Caption,i)=>{
      const flag=d.tabData==null?3:c.u32();
      if(flag&~3)fail('Invalid tab flags');
      return {Caption,Key:names?.[i]||'Tab'+(i+1),ToolTipText:tips?.[i]||'',Tag:tags?.[i]||'',
        Accelerator:keys?.[i]||'',Visible:flag&1?-1:0,Enabled:flag&2?-1:0};
    });
  }
  function textProps(c,p) {
    if(c.p===c.end)return;
    const r=c.record(0x0200);if(r.lo&~0xf7)fail('Unknown text properties');
    const d=fields(c,r,[[0,'name',4],[1,'effects',4],[2,'height',4],[4,'charset',1],[5,'pitch',1],[6,'align',1],[7,'weight',2]]);
    if(d.name!=null)p.FontName=c.string(d.name);
    if(d.height!=null)p.FontSize=d.height/20;
    if(d.effects!=null){p.FontBold=d.effects&1?-1:0;p.FontItalic=d.effects&2?-1:0;p.FontUnderline=d.effects&4?-1:0;p.FontStrikethrough=d.effects&8?-1:0;}
    if(d.weight!=null)p.FontBold=d.weight>=700?-1:0;
    if(d.align!=null)p.Alignment=({1:0,2:2,3:1})[d.align]??0;
    r.finish();
  }
  function readFont(c,p){
    const b=c.sub(16),guid=new DataView(b.buffer,b.byteOffset,b.byteLength).getUint32(0,true);
    // Full GUID check, not just its first component.
    const hex=Array.from(b,n=>n.toString(16).padStart(2,'0')).join('');
    if(guid===0xafc20920&&hex==='2009c2af4eda ce11b94300aa006887b4'.replace(/ /g,'')){textProps(c,p);return;}
    if(hex!=='0352e30b918fce119de300aa004bb851')fail('Unknown font format');
    if(c.u8()!==1)fail('Unknown StdFont version');
    c.u16();const flags=c.u8(),weight=c.u16(),size=c.u32(),count=c.u8();
    p.FontName=new TextDecoder('windows-1252').decode(c.sub(count));p.FontSize=size/10000;p.FontBold=weight>=700?-1:0;p.FontItalic=flags&2?-1:0;p.FontUnderline=flags&4?-1:0;p.FontStrikethrough=flags&8?-1:0;
  }
  function site(c,trace) {
    const r=c.record(0);if(r.lo&~0x7bff)fail('Unknown site flags');
    const fieldsAt={},d=fields(c,r,siteDefs,fieldsAt),name=c.string(d.name),tag=c.string(d.tag);
    if(trace){trace.sizeAt=fieldsAt.size;trace.tabAt=fieldsAt.tab;trace.positionAt=r.has(8)?c.p:null;}
    const pos=r.has(8)?c.pair():[0,0];
    const tip=c.string(d.tip),license=c.string(d.license),source=c.string(d.source),row=c.string(d.row);r.finish();
    return {...d,name,tag,pos,tip,license,source,row};
  }
  function control(bytes,s,trace) {
    const type=types[s.type];if(!type)fail('Unsupported control class '+s.type);
    if(s.source||s.row||s.license)fail('Bound or licensed control: '+s.name);
    const p={Name:s.name,Left:s.pos[0],Top:s.pos[1],TabIndex:s.tab??0,Tag:s.tag,ToolTipText:s.tip,FontName:'Tahoma',FontSize:8.25,Visible:-1,Enabled:-1};
    if(s.flags!=null){p.TabStop=s.flags&1?-1:0;p.Visible=s.flags&2?-1:0;if(s.type===17){p.Default=s.flags&4?-1:0;p.Cancel=s.flags&8?-1:0;}}
    const c=new Cursor(bytes),range=rangeDefs[s.type],isMorph=s.type>=23&&s.type<=28,r=c.record(0x0200,isMorph);
    if(s.type===12||s.type===18){
      if(s.type===12)readImage(c,r,p,trace);
      else readTabs(c,r,p,trace);
      if(c.p!==c.end||p.Width<0||p.Height<0||p.Width>300000||p.Height>300000)fail('Invalid control data or geometry');
      return {id:'site-'+s.id,name:s.name,type,properties:p,parent:null};
    }
    if(range){
      if(!r.has(3)||r.lo&~(s.type===16?0x7fef:0x1feff))fail('Invalid range control properties');
      const fieldsAt={},d=fields(c,r,range,fieldsAt);
      colors(p,d);
      if(d.flags!=null)p.Enabled=d.flags&2?-1:0;
      if(trace){trace.sizePairAt=c.p;trace.numericValueAt=fieldsAt.Value;}
      [p.Width,p.Height]=c.pair();
      p.Min=d.Min|0;p.Max=d.Max==null?(s.type===16?100:32767):d.Max|0;p.Value=d.Value|0;
      p.Orientation=d.Orientation==null?-1:d.Orientation|0;
      p.SmallChange=d.SmallChange==null?1:d.SmallChange|0;
      p.LargeChange=d.LargeChange==null?1:d.LargeChange|0;
      if(p.Width<0||p.Height<0||p.Width>300000||p.Height>300000||p.Min>p.Max)fail('Invalid range control geometry or limits');
      r.finish();
      if(d.mouseIcon!=null||c.p!==c.end)fail('Unsupported range control resources');
      return {id:'site-'+s.id,name:s.name,type,properties:p,parent:null};
    }
    if(isMorph?(r.hi&~1||r.lo&0x40080000):r.lo&~(s.type===17?0x7ff:0x1fff))fail('Unknown control properties');
    const fieldsAt={},d=fields(c,r,isMorph?morph:s.type===17?command:labels,fieldsAt);
    const readString=key=>{
      const start=c.p,value=c.string(d[key]);
      if(trace&&d[key]!=null)trace[key]={lengthAt:fieldsAt[key],start,end:c.p};
      return value;
    };
    if(d.flags!=null){p.Enabled=d.flags&2?-1:0;p.BackStyle=d.flags&8?1:0;p.Locked=d.flags&4?-1:0;}
    colors(p,d);
    if(isMorph){
      if(!r.has(8))fail('Control size missing');
      if(trace)trace.sizePairAt=c.p;
      [p.Width,p.Height]=c.pair();const value=readString('value');
      p.Caption=d.caption!=null?readString('caption'):s.name;const group=c.string(d.group);
      if(group)p.GroupName=group;
      if(type==='CheckBox'||type==='OptionButton'||type==='ToggleButton')p.Value=value==='1'||value==='-1'?1:type==='CheckBox'&&value==='2'?2:0;
      else p.Text=value;
      if(type==='ComboBox'&&d.display===7)p.Style=2;
      for(const k of ['MaxLength','BorderStyle','ScrollBars','MultiSelect'])if(d[k]!=null)p[k]=d[k];
      if(d.password)p.PasswordChar=String.fromCharCode(d.password);
      if(d.columnInfo||d.columns>1)fail('Multi-column list not supported');
    }else{
      p.Caption=d.caption!=null?readString('caption'):s.name;if(!r.has(5))fail('Control size missing');
      if(trace)trace.sizePairAt=c.p;
      [p.Width,p.Height]=c.pair();
    }
    r.finish();
    if(d.picture!=null||d.mouseIcon!=null)fail('Control has picture or pointer resources');
    textProps(c,p);
    if(c.p!==c.end)fail('Unexpected control data');
    if(p.Width<0||p.Height<0||p.Width>300000||p.Height>300000)fail('Invalid control geometry');
    return {id:'site-'+s.id,name:s.name,type,properties:p,parent:null};
  }
  // Office packages persist Forms controls as a standalone stream prefixed
  // with their CLSID, or as a compound storage containing a contents stream.
  const MSFORMS='http://schemas.microsoft.com/office/2006/activeX';
  const morphClsid='-EC42-11CE-9E0D-00AA006002F3';
  const classIds={
    '4C599241-6926-101B-9992-00000B65C6F9':12,
    'EAE50EB0-4A62-11CE-BED6-00AA00611080':18,
    '79176FB0-B7F2-11CE-97EF-00AA006D2776':16,'D7053240-CE69-11CD-A777-00DD01143C57':17,
    '978C9E23-D4B0-11CE-BF2D-00AA003F40D0':21,
    ['8BD21D10'+morphClsid]:23,['8BD21D20'+morphClsid]:24,['8BD21D30'+morphClsid]:25,
    ['8BD21D40'+morphClsid]:26,['8BD21D50'+morphClsid]:27,['8BD21D60'+morphClsid]:28,
    'DFD181E0-5E2F-11CE-A449-00AA004A803D':47,
  };
  function guid(bytes) {
    if(bytes?.length!==16)return '';
    const hex=(from,to,reverse=false)=>{
      const b=Array.from(bytes.slice(from,to));
      return (reverse?b.reverse():b).map(n=>n.toString(16).padStart(2,'0')).join('');
    };
    return [hex(0,4,true),hex(4,6,true),hex(6,8,true),hex(8,10),hex(10,16)].join('-').toUpperCase();
  }
  function embeddedControl(pkg,owner,id,name){
    const rel=pkg.rels(owner).find(r=>r.id===id&&!r.external&&/\/control$/.test(r.type));
    if(!rel)return null;
    const node=pkg.xml(rel.part);
    if(node?.namespaceURI!==MSFORMS||node.localName!=='ocx'||node.getAttributeNS(MSFORMS,'license')!=null)return null;
    const clsid=(node.getAttributeNS(MSFORMS,'classid')||'').replace(/^\{|\}$/g,'').toUpperCase(), type=classIds[clsid];
    const mode=node.getAttributeNS(MSFORMS,'persistence');
    if(!type||!['persistStorage','persistStreamInit','persistStream'].includes(mode))return null;
    const streamId=node.getAttributeNS(root.L.opc.NS.rel,'id');
    const bin=pkg.rels(rel.part).find(r=>r.id===streamId&&!r.external&&/\/activeXControlBinary$/.test(r.type));
    const bytes=bin&&pkg.bytes(bin.part);
    if(!bytes)return null;
    let body,storage,contents;
    if(mode==='persistStorage'){
      storage=root.L.legacy.cfb(bytes);
      if(guid(storage.root.clsid)!==clsid)return null;
      contents=storage.entries.find(e=>e.type===2&&/^contents$/i.test(e.path));
      body=contents&&storage.stream(contents.path);
    }else if(guid(bytes.subarray(0,16))===clsid)body=bytes.subarray(16);
    if(!body)return null;
    const trace={},model=control(body,{id,name:name||types[type],pos:[0,0],tag:'',tip:'',type},trace);
    return {model,trace,part:bin.part,body,bytes,storage,contents};
  }
  V.readEmbeddedControl=(pkg,owner,id,name)=>{
    const source=embeddedControl(pkg,owner,id,name);
    if(!source)return null;
    const {model,trace}=source;
    const fields=[];
    if(trace.caption)fields.push('Caption');
    if(trace.numericValueAt!=null)fields.push('Value');
    if(trace.value)fields.push(model.type==='TextBox'||model.type==='ComboBox'?'Text':'Value');
    return {...model,relId:id,fields};
  };
  V.patchEmbeddedControl=(pkg,owner,id,name,edits)=>{
    const source=embeddedControl(pkg,owner,id,name);
    if(!source)fail('Unsupported embedded control');
    const {model,trace,part,body,bytes,storage,contents}=source,patches=[];
    let delta=0;
    for(const [key,value] of Object.entries(edits)){
      if(model.properties[key]===value)continue;
      if(key==='Caption'&&trace.caption&&typeof value==='string')delta+=patchString(trace.caption,value,patches);
      else if(key==='Text'&&trace.value&&['TextBox','ComboBox'].includes(model.type)&&typeof value==='string')delta+=patchString(trace.value,value,patches);
      else if(key==='Value'&&trace.numericValueAt!=null&&Number.isInteger(value)&&value>=model.properties.Min&&value<=model.properties.Max){
        patches.push({start:trace.numericValueAt,end:trace.numericValueAt+4,bytes:word(value)});
      }else if(key==='Value'&&trace.value&&['CheckBox','OptionButton','ToggleButton'].includes(model.type)&&
          (value===0||value===1||value===2&&model.type==='CheckBox'))delta+=patchString(trace.value,String(value),patches);
      else fail('Editable native control property not found: '+key);
    }
    if(!patches.length)return {part,bytes};
    patchRecordLength(body,delta,patches);
    const next=apply(body,patches);
    if(!storage)return {part,bytes:joinBytes(bytes.subarray(0,16),next)};
    const entries=storage.entries.map(e=>e===contents?{...e,size:next.length}:e);
    return {part,bytes:V.pack({root:storage.root,entries,stream:path=>path===contents.path?next:storage.stream(path)})};
  };
  function pageIds(bytes,site,count,tabSite) {
    if(!count||count>1000)fail('Invalid MultiPage page count');
    const c=new Cursor(bytes);
    for(let i=0;i<=count;i++)c.record(0x0200).finish();
    const r=c.record(0x0200);
    if(!r.has(1)||r.lo&~14||c.u32()!==count||r.has(2)&&c.u32()!==tabSite)fail('Invalid MultiPage page data for '+site.name);
    r.finish();
    const ids=Array.from({length:count},()=>c.u32());
    if(c.p!==c.end||new Set(ids).size!==ids.length)fail('Invalid MultiPage page identities');
    return ids;
  }
  function readContainer(site,location) {
    if(!location||location.depth>=24||site.id<1||site.id>0x7fffffff||site.source||site.row||site.license)fail('Unsupported parent control storage');
    const {cfb,depth,budget}=location,path=location.path+'/i'+String(site.id).padStart(2,'0');
    const kind=site.type===7?'Page':site.type===14?'Frame':'MultiPage';
    const id=location.prefix+'site-'+site.id;
    const parent=readForm(cfb.stream(path+'/f'),cfb.stream(path+'/o'),site.name,null,{cfb,path,kind,depth:depth+1,budget,prefix:id+'/'});
    const {ClientWidth,ClientHeight,...style}=parent.properties;
    const properties={...style,Left:site.pos[0],Top:site.pos[1],Width:ClientWidth,Height:ClientHeight,
      TabIndex:site.tab??0,Tag:site.tag,ToolTipText:site.tip,TabStop:(site.flags??3)&1?-1:0,
      Visible:(site.flags??3)&2?-1:0,Enabled:-1};
    const control={id,name:site.name,type:kind,properties,parent:null};
    const children=parent.controls;
    if(kind==='MultiPage'){
      const pages=parent.pages,tab=parent.tab;
      if(!tab)fail('Missing MultiPage TabStrip');
      const ids=pageIds(cfb.stream(path+'/x'),site,pages.size,tab.site.id);
      if(tab.control.properties.Tabs.length!==ids.length||ids.some(i=>!pages.has(i)))fail('Unmatched MultiPage tabs and pages');
      Object.assign(properties,{
        Tab:tab.control.properties.Tab,TabOrientation:tab.control.properties.TabOrientation,
        TabHeight:tab.control.properties.TabHeight,TabMaxWidth:tab.control.properties.TabMaxWidth,Style:tab.control.properties.Style,
        Tabs:ids.map((page,i)=>({...tab.control.properties.Tabs[i],Key:pages.get(page).control.name})),
      });
      for(const [i,page] of ids.entries()){
        for(const child of pages.get(page).children){
          if(!child.parent){child.parent=control.name;child.nativeParentId=control.id;child.properties.TabPage=i;}
          children.push(child);
        }
      }
    }
    for(const child of children)if(!child.parent){child.parent=control.name;child.nativeParentId=control.id;}
    return {control,children,unsupported:parent.unsupported};
  }
  function readForm(f,o,name,trace,location) {
    const fieldsAt={},c=new Cursor(f),r=c.record(0x0400),d=fields(c,r,formDefs,fieldsAt);
    if(r.lo&~0x0fffffcE)fail('Unknown form properties');
    const p={Name:name,Caption:name,ClientWidth:4800,ClientHeight:3600,FontName:'Tahoma',FontSize:8.25};
    colors(p,d);
    if(r.has(10)){if(trace)trace.sizePairAt=c.p;[p.ClientWidth,p.ClientHeight]=c.pair();}
    if(r.has(11))c.pair();if(r.has(12))c.pair();
    if(d.caption!=null){const start=c.p;p.Caption=c.string(d.caption);if(trace)trace.caption={lengthAt:fieldsAt.caption,start,end:c.p};}
    r.finish();
    if(d.mouseIcon!=null)readPicture(c);
    if(d.font!=null)readFont(c,p);
    if(d.picture!=null){
      const start=c.p;
      p.Picture=readPicture(c,true);
      if(trace)trace.picture={start,end:c.p};
    }
    if(!((d.flags??4)&0x8000)){const count=c.u16();if(count>1000)fail('Too many custom classes');for(let i=0;i<count;i++)c.record(0).finish();}
    if(trace){trace.countAt=c.p;trace.nextAt=fieldsAt.next;trace.nextId=d.next;}
    const count=c.u32(),length=c.u32(),end=c.p+length;
    if(count>10000||end>c.end)fail('Invalid site array');
    if(location&&(location.budget.sites-=count)<0)fail('Too many controls in nested form');
    if(trace)trace.siteEnd=end;
    const start=c.p,depths=[];
    while(depths.length<count){const depth=c.u8(),type=c.u8(),n=type&128?type&127:1,kind=type&128?c.u8():type;
      if(!n||kind!==1||depths.length+n>count)fail('Invalid site type array');for(let i=0;i<n;i++)depths.push(depth);}
    c.take((4-(c.p-start)%4)%4);c.end=end;
    const controls=[],unsupported=[],names=new Set(),ids=new Set(),pages=new Map();
    let at=0,tab;
    for(let i=0;i<count;i++){
      const siteStart=c.p,siteTrace={},s=site(c,siteTrace),size=s.size??0;
      const internalTab=location?.kind==='MultiPage'&&s.type===18&&!s.name;
      if(!s.name&&!internalTab||!Number.isInteger(s.id)||names.has(s.name.toLowerCase())||ids.has(s.id))fail('Duplicate or invalid site identity');
      names.add(s.name.toLowerCase());ids.add(s.id);
      if(size>(o?.length||0)-at)fail('Truncated object stream');
      const bytes=o?.subarray(at,at+size);at+=size;
      try{
        if(depths[i]!==0)fail('Unsupported site depth');
        if(!size){
          if(s.type!==14&&s.type!==57&&!(location?.kind==='MultiPage'&&s.type===7))fail('Unsupported storage control');
          const nested=readContainer(s,location);
          unsupported.push(...nested.unsupported);
          if(s.type===7){
            for(const child of nested.children)if(child.nativeParentId===nested.control.id){child.parent=null;delete child.nativeParentId;}
            pages.set(s.id,nested);
          }else controls.push(nested.control,...nested.children);
        }else{
          const objectTrace={},model=control(bytes,s,objectTrace);
          if(location?.prefix)model.id=location.prefix+model.id;
          if(internalTab)tab={site:s,control:model};
          else controls.push(model);
          if(trace)(trace.sites||=[]).push({...siteTrace,start:siteStart,end:c.p,object:objectTrace,offset:at-size,size});
        }
      }catch(error){unsupported.push({name:s.name,classIndex:s.type,reason:error.message});}
    }
    if(c.p!==end||at!==(o?.length||0))fail('Unmatched site/object bytes');
    if(p.ClientWidth<0||p.ClientHeight<0||p.ClientWidth>300000||p.ClientHeight>300000)fail('Invalid form geometry');
    return {id:'userform-'+name,name,type:'Form',nativeUserForm:true,properties:p,controls,menus:[],unsupported,
      ...(location?.kind==='MultiPage'?{pages,tab}:{})};
  }
  V.readFormStorage=(cfb,path,name)=>readForm(cfb.stream(path+'/f'),cfb.stream(path+'/o'),name,null,{cfb,path,prefix:'',depth:0,budget:{sites:10000}});
  // Surgical edits of fields already present in an imported record. No
  // unknown property mask, stream, site identity or class table is rebuilt.
  const word=(value,n=4)=>{const b=new Uint8Array(n),v=new DataView(b.buffer);if(n===2)v.setUint16(0,value,true);else v.setUint32(0,value,true);return b;};
  const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
  const hm=n=>{if(!Number.isFinite(n)||!Number.isInteger(n)||Math.abs(n)>300000)fail('Invalid edited control geometry');return Math.round(n*2540/1440);};
  function patchString({lengthAt,start,end},value,patches,base=0) {
    const data=encoded(value);
    patches.push({start:base+lengthAt,end:base+lengthAt+4,bytes:data.length},{start:base+start,end:base+end,bytes:data.bytes});
    return data.bytes.length-(end-start);
  }
  function patchRecordLength(bytes,delta,patches,base=0) {
    if(!delta)return;
    const cb=new DataView(bytes.buffer,bytes.byteOffset+base,bytes.byteLength-base).getUint16(2,true)+delta;
    if(cb<4||cb>65535)fail('Edited record is too large');
    patches.push({start:base+2,end:base+4,bytes:word(cb,2)});
  }
  function apply(bytes,patches){
    let out=bytes;
    for(const p of patches.sort((a,b)=>b.start-a.start)){
      const next=new Uint8Array(out.length+p.bytes.length-(p.end-p.start));
      next.set(out.subarray(0,p.start));next.set(p.bytes,p.start);next.set(out.subarray(p.end),p.start+p.bytes.length);out=next;
    }
    return out;
  }
  function patchFields(bytes,props,old,trace,keys,patches,base=0) {
    let delta=0;
    const put=(at,raw,n=raw.length)=>patches.push({start:base+at,end:base+at+n,bytes:raw});
    const pairs=[['Width','Height',trace.sizePairAt],['ClientWidth','ClientHeight',trace.sizePairAt],['Left','Top',trace.positionAt]];
    for(const [x,y,at] of pairs)if(keys.includes(x)&&keys.includes(y)){
      for(const [k,off] of [[x,0],[y,4]])if(props[k]!==old[k]){if(at==null)fail('Property has no editable native field: '+k);if((k.includes('Width')||k.includes('Height'))&&props[k]<0)fail('Invalid edited control size');put(at+off,word(hm(props[k])));}
    }
    if(keys.includes('Caption')&&props.Caption!==old.Caption){
      if(!trace.caption||typeof props.Caption!=='string'||props.Caption.length>10000)fail('Caption has no editable native field or is too long');
      delta=patchString(trace.caption,props.Caption,patches,base);
      patchRecordLength(bytes,delta,patches,base);
    }
    return delta;
  }
  function patchForm(f,o,name,design){
    const trace={},original=readForm(f,o,name,trace);
    if(original.unsupported.length)fail('Unsupported controls cannot be edited');
    const fPatch=[],oPatch=[],editable=(before,after,keys)=>{
      if(!after||!same(Object.keys(before).sort(),Object.keys(after).sort()))fail('Control properties cannot be added or removed');
      for(const k of Object.keys(before))if(!keys.includes(k)&&!same(before[k],after[k]))fail('Property cannot be edited: '+k);
    };
    if(!Array.isArray(design?.controls)||!same({...original,properties:null,controls:null},{...design,properties:null,controls:null}))fail('Form identity cannot be changed');
    if(!same(original.controls.map(c=>c.id),design.controls.map(c=>c.id)))return patchStructure(f,o,name,design,original,trace);
    const formKeys=['ClientWidth','ClientHeight','Caption'];
    if(trace.picture)formKeys.push('Picture');
    editable(original.properties,design.properties,formKeys);
    patchFields(f,design.properties,original.properties,trace,formKeys,fPatch);
    if(trace.picture&&design.properties.Picture!==original.properties.Picture)fPatch.push({...trace.picture,bytes:writePicture(design.properties.Picture)});
    original.controls.forEach((c,i)=>{
      const next=design.controls[i],t=trace.sites[i];
      if(!same({...c,properties:null},{...next,properties:null}))fail('Control identity cannot be changed');
      const keys=['Left','Top','Width','Height','Caption','TabIndex'];
      if(t.object.picture)keys.push('Picture');
      editable(c.properties,next.properties,keys);
      patchFields(f,next.properties,c.properties,t,['Left','Top'],fPatch);
      if(next.properties.TabIndex!==c.properties.TabIndex){
        const index=next.properties.TabIndex;
        if(t.tabAt==null||!Number.isInteger(index)||index<0||index>32767)fail('TabIndex has no editable native field or is out of range');
        fPatch.push({start:t.tabAt,end:t.tabAt+2,bytes:word(index,2)});
      }
      let delta=patchFields(o,next.properties,c.properties,t.object,['Width','Height','Caption'],oPatch,t.offset);
      if(t.object.picture&&next.properties.Picture!==c.properties.Picture){
        const {start,end}=t.object.picture,bytes=writePicture(next.properties.Picture);
        oPatch.push({start:t.offset+start,end:t.offset+end,bytes});
        delta+=bytes.length-(end-start);
      }
      if(delta){if(t.sizeAt==null)fail('Object stream size field missing');fPatch.push({start:t.sizeAt,end:t.sizeAt+4,bytes:word(t.size+delta)});}
    });
    const nextF=apply(f,fPatch),nextO=apply(o,oPatch);
    const result=readForm(nextF,nextO,name);
    if(result.unsupported.length||!same(result,design))fail('Edited control cannot be read exactly');
    return {f:nextF,o:nextO,design:result};
  }
  function patchStructure(f,o,name,design,original,trace) {
    if(design.controls.length>1000||new Set(design.controls.map(c=>c.id)).size!==design.controls.length)fail('Invalid control identities');
    const byId=new Map(original.controls.map((c,i)=>[c.id,i]));
    const requested=new Map(design.controls.map(c=>[c.id,c]));
    const existing=patchForm(f,o,name,{...design,controls:original.controls.map(c=>requested.get(c.id)||c)});
    const current={};readForm(existing.f,existing.o,name,current);
    const sites=[],objects=[],names=new Set();
    const reserved=new Set();
    const maximum=0x7fffffff;
    const nativeId=c=>/^site-([1-9][0-9]*)$/.test(c.id)?Number(c.id.slice(5)):0;
    const maxOriginal=original.controls.reduce((max,c)=>Math.max(max,nativeId(c)),0);
    const canAdd=Number.isInteger(trace.nextId)&&trace.nextId>maxOriginal&&trace.nextId<maximum;
    // An unapplied draft may already contain ids allocated by an earlier validation.
    for(const c of design.controls)if(!byId.has(c.id)&&canAdd&&nativeId(c)>=trace.nextId&&nativeId(c)<maximum)reserved.add(nativeId(c));
    let next=trace.nextId;
    for(const [index,c] of design.controls.entries()){
      if(typeof c.name!=='string'||names.has(c.name.toLowerCase()))fail('Duplicate control name');
      names.add(c.name.toLowerCase());
      if(byId.has(c.id)){
        const s=current.sites[byId.get(c.id)];
        sites.push(existing.f.subarray(s.start,s.end));
        objects.push(existing.o.subarray(s.offset,s.offset+s.size));
      }else{
        if(c.parent)fail('An imported flat form cannot add a nested control');
        if(!canAdd)fail('The form has no usable native control ID counter');
        let id=nativeId(c);
        if(!reserved.has(id)){
          while(reserved.has(next))next++;
          id=next;
        }
        next=Math.max(next,id+1);
        if(next>maximum)fail('No native control IDs remain');
        const entry=writeSite(c,id,index);
        sites.push(entry.site);objects.push(entry.object);
      }
    }
    const header=existing.f.slice(0,current.countAt);
    if(next!==trace.nextId)new DataView(header.buffer).setUint32(current.nextAt,next,true);
    const nextF=joinBytes(header,siteArray(sites),existing.f.subarray(current.siteEnd)),nextO=joinBytes(...objects);
    const result=readForm(nextF,nextO,name);
    if(result.unsupported.length||result.controls.length!==sites.length)fail('Edited control structure could not be read');
    return {f:nextF,o:nextO,design:result};
  }
  // MS-OFORMS native record writer for the flat intrinsic controls used by
  // imported VB6 projects. It never serializes FRM text as an Office form.
  const joinBytes=(...a)=>{const b=new Uint8Array(a.reduce((n,x)=>n+x.length,0));let p=0;for(const x of a){b.set(x,p);p+=x.length;}return b;};
  const pad=b=>joinBytes(b,new Uint8Array((4-b.length%4)%4));
  const encoded=s=>{
    s=String(s??'');if(s.length>10000||s.includes('\0'))fail('Invalid control string');
    const compressed=[...s].every(c=>c.length===1&&c.charCodeAt(0)<=255);
    const b=new Uint8Array(s.length*(compressed?1:2)),v=new DataView(b.buffer);
    for(let i=0;i<s.length;i++)compressed?b[i]=s.charCodeAt(i):v.setUint16(i*2,s.charCodeAt(i),true);
    return {length:word(b.length+(compressed?0x80000000:0)),bytes:pad(b)};
  };
  const rec=(ver,mask,data,extra=[],wide=false)=>{
    const b=joinBytes(word(mask),...(wide?[word(0)]:[]),pad(joinBytes(...data)),...extra);
    if(b.length>65535)fail('Form record too large');
    return joinBytes(word(ver,2),word(b.length,2),b);
  };
  const pair=(a,b)=>joinBytes(word(hm(Math.round(Number(a)))),word(hm(Math.round(Number(b)))));
  function fontRecord(p) {
    const name=encoded(p.FontName||'Tahoma'),size=Math.round(Number(p.FontSize||8.25)*20),weight=p.FontBold?700:400;
    const effects=(p.FontBold?1:0)|(p.FontItalic?2:0)|(p.FontUnderline?4:0)|(p.FontStrikethrough?8:0);
    const align=({0:1,1:3,2:2})[p.Alignment]||1;
    return rec(0x0200,0xc7,[name.length,word(effects),word(size),Uint8Array.of(align),Uint8Array.of(0),word(weight,2)],[name.bytes]);
  }
  function writeTabs(p,size) {
    const tabs=p.Tabs??Array.from({length:3},(_,i)=>({Caption:'Tab'+(i+1),Key:'Tab'+(i+1)}));
    if(!Array.isArray(tabs)||tabs.length>1000)fail('Invalid tab collection');
    const encode=strings=>joinBytes(...strings.map(text=>{
      const data=encoded(text),flag=new DataView(data.length.buffer).getUint32(0,true);
      return joinBytes(flag>>>31?data.length:word(flag/2),data.bytes);
    }));
    const selected=p.Tab??0,orientation=p.TabOrientation??0,style=p.Style??0;
    if(!Number.isInteger(selected)||selected<0||selected>=Math.max(1,tabs.length)||![0,1,2,3].includes(orientation)||![0,1,2].includes(style))
      fail('Invalid tab selection or style');
    const extra=[size],data=[word(selected)];
    let mask=(1<<0)|(1<<4)|(1<<19);
    const append=(bit,key)=>{
      if(!tabs.length)return;
      const bytes=encode(tabs.map((tab,i)=>tab[key]??(key==='Key'||key==='Caption'?'Tab'+(i+1):'')));
      mask|=1<<bit;data.push(word(bytes.length));extra.push(bytes);
    };
    append(5,'Caption');
    mask|=(1<<8)|(1<<9);data.push(word(orientation),word(style));
    append(15,'ToolTipText');append(17,'Key');append(21,'Tag');
    const flags=tabs.map(tab=>(tab.Visible===0||tab.Visible===false?0:1)|(tab.Enabled===0||tab.Enabled===false?0:2));
    if(flags.length){mask|=1<<22;data.push(word(flags.length));}
    append(23,'Accelerator');
    return joinBytes(rec(0x0200,mask,data,extra),fontRecord(p),...flags.map(flag=>word(flag)));
  }
  function writeSite(c,id,index,storageType=0,internalTab=false) {
    const p=c.properties||{},type=storageType||(Object.hasOwn(writableTypes,c.type)?writableTypes[c.type]:0);
    if(!type||!internalTab&&!/^[_A-Za-z][A-Za-z0-9_]*$/.test(c.name))fail('Unsupported control: '+c.name);
    const name=encoded(c.name),size=pair(p.Width??1800,p.Height??375);
    let obj;
    if(storageType){
      obj=new Uint8Array(0);
    }else if(type===12){
      const picture=p.Picture?writePicture(p.Picture):null;
      const mode=p.PictureSizeMode??(p.Stretch?1:0),props=[Uint8Array.of(mode)];
      let mask=(1<<6)|(1<<8);
      if(![0,1,3].includes(mode))fail('Invalid Image size mode');
      if(picture){mask|=1<<9;props.push(Uint8Array.of(0,255,255));}
      const data=rec(0x0200,mask,props,[size]);
      obj=picture?joinBytes(data,picture):data;
    }else if(type===18){
      obj=writeTabs(p,size);
    }else if(type===16||type===47){
      const spin=type===16;
      const min=p.Min??0,max=p.Max??(spin?100:32767),value=p.Value??min;
      const small=p.SmallChange??1,large=p.LargeChange??1,orientation=p.Orientation??-1;
      if(![min,max,value,small,large].every(n=>Number.isInteger(n)&&n>=-0x80000000&&n<=0x7fffffff)||
        min>value||value>max||small<1||large<1||![-1,0,1].includes(orientation))fail('Invalid range control properties');
      const mask=spin?0xce8:0x38e8,data=[word(min),word(max),word(value),word(small)];
      if(!spin)data.push(word(large));
      data.push(word(orientation));
      obj=rec(0x0200,mask,data,[size]);
    }else if(type>=23){
      const choice=type===26||type===27||type===28;
      if(p.Items?.length||p.List?.length||p.RowSource||p.ControlSource||p.GroupName)
        fail('Unsupported list, binding or group on '+c.name);
      const value=encoded(choice?(type===26&&Number(p.Value)===2?'2':Number(p.Value)?'1':'0'):p.Text??p.Value??'');
      const caption=choice?encoded(p.Caption??c.name):null;
      const display=c.type==='ComboBox'&&Number(p.Style)===2?7:displayStyles[c.type];
      const props=[Uint8Array.of(display,0,0,0),value.length];
      const extra=[size,value.bytes];
      let mask=(1<<6)|(1<<8)|(1<<22);
      if(caption){mask|=1<<23;props.push(caption.length);extra.push(caption.bytes);}
      obj=joinBytes(rec(0x0200,mask,props,extra,true),fontRecord(p));
    }else {
      const caption=encoded(p.Caption??c.name);
      obj=joinBytes(rec(0x0200,(1<<3)|(1<<5),[caption.length],[caption.bytes,size]),fontRecord(p));
    }
    const flags=(p.TabStop===0||type===21?0:1)|(p.Visible===0?0:2)|(p.Default?4:0)|(p.Cancel?8:0)|(storageType?32:16);
    const tab=p.TabIndex??index;
    if(!Number.isInteger(tab)||tab<0||tab>32767)fail('Invalid control TabIndex');
    const site=rec(0,internalTab?0x1f4:0x1f5,[...(internalTab?[]:[name.length]),word(id),word(flags),word(obj.length),word(tab,2),word(type,2)],
      [...(internalTab?[]:[name.bytes]),pair(p.Left??0,p.Top??0)]);
    return {site,object:obj};
  }
  function siteArray(sites) {
    const depths=[];
    for(let remaining=sites.length;remaining>0;){
      const count=Math.min(127,remaining);
      if(count===1)depths.push(0,1);
      else depths.push(0,0x80|count,1);
      remaining-=count;
    }
    const data=joinBytes(pad(Uint8Array.from(depths)),...sites);
    return joinBytes(word(sites.length),word(data.length),data);
  }
  function writeForm(design) {
    if(!design||design.type!=='Form'||design.controls.length>1000||design.menus?.length||design.unsupported?.length)fail('Unsupported form design');
    const names=new Map(),children=new Map(),storages=new Map();
    for(const control of design.controls){
      if(typeof control.name!=='string'||names.has(control.name.toLowerCase()))fail('Duplicate control name');
      names.set(control.name.toLowerCase(),control);
    }
    for(const control of design.controls){
      const parent=control.parent?names.get(String(control.parent).toLowerCase()):null;
      if(control.parent&&!['Frame','MultiPage'].includes(parent?.type))fail('Unsupported control container: '+control.parent);
      if(!children.has(parent))children.set(parent,[]);
      children.get(parent).push(control);
    }
    let next=1,written=0;
    const containerPath=(path,id)=>path+'/i'+String(id).padStart(2,'0');
    function writeStorage(model,path,depth,type,contents) {
      if(depth>=24)fail('Too many levels of nested controls');
      const props=model.properties||{},caption=encoded(props.Caption??model.name),sites=[],objects=[];
      let x;
      if(type==='MultiPage'){
        const tabs=props.Tabs??[{Key:'Page1',Caption:'Page1'},{Key:'Page2',Caption:'Page2'}];
        if(!Array.isArray(tabs)||!tabs.length||tabs.length>1000)fail('Invalid MultiPage page collection');
        const byPage=tabs.map(()=>[]);
        for(const child of contents){
          const page=child.properties?.TabPage??0;
          if(!Number.isInteger(page)||!byPage[page])fail('Invalid control page');
          byPage[page].push(child);
        }
        const tabID=next++;
        const internal=writeSite({name:'',type:'TabStrip',properties:{...props,Tabs:tabs}},tabID,0,0,true);
        sites.push(internal.site);objects.push(internal.object);
        const pageNames=new Set(),ids=[];
        for(const [i,tab] of tabs.entries()){
          const id=next++,name=tab.Key||'Page'+(i+1),dir=containerPath(path,id);
          if(typeof name!=='string'||pageNames.has(name.toLowerCase()))fail('Duplicate MultiPage page name');
          pageNames.add(name.toLowerCase());ids.push(id);
          const page={name,properties:{Width:props.Width,Height:props.Height}};
          storages.set(dir,writeStorage(page,dir,depth+1,'Page',byPage[i]));
          sites.push(writeSite(page,id,i+1,7).site);
        }
        x=joinBytes(...Array.from({length:ids.length+1},()=>rec(0x0200,0,[])),
          rec(0x0200,6,[word(ids.length),word(tabID)]),...ids.map(id=>word(id)));
      }else for(const [tab,control] of contents.entries()){
        const id=next++,kind=control.type,storageType=({Frame:14,MultiPage:57})[kind]||0;
        written++;
        if(storageType){
          const dir=containerPath(path,id);
          storages.set(dir,writeStorage(control,dir,depth+1,kind,children.get(control)||[]));
        }
        const entry=writeSite(control,id,tab,storageType);
        sites.push(entry.site);objects.push(entry.object);
      }
      const formProps=[word(next),word(0x8004),caption.length];
      const picture=props.Picture?writePicture(props.Picture):null;
      let mask=(1<<3)|(1<<6)|(1<<10)|(1<<19);
      if(picture){mask|=1<<21;formProps.push(word(0xffff,2));}
      const [width,height]=type==='Form'?[props.ClientWidth??4800,props.ClientHeight??3600]:[props.Width??1800,props.Height??375];
      const f=rec(0x0400,mask,formProps,[pair(width,height),caption.bytes]);
      return {f:joinBytes(f,...(picture?[picture]:[]),siteArray(sites)),o:joinBytes(...objects),type,x};
    }
    const streams=writeStorage(design,design.name,0,'Form',children.get(null)||[]);
    if(written!==design.controls.length)fail('Cyclic control container');
    const cfb={stream:path=>{
      const slash=path.lastIndexOf('/'),dir=path.slice(0,slash);
      return (dir===design.name?streams:storages.get(dir))?.[path.slice(slash+1)];
    }};
    const decoded=V.readFormStorage(cfb,design.name,design.name);
    if(decoded.unsupported.length)fail('Could not encode form design');
    return {f:streams.f,o:streams.o,storages,design:decoded};
  }
  V.writeForm=writeForm;
  V.writableFormControls=Object.freeze(Object.keys(writableTypes));
  V.formEditableFields=(f,o,name)=>{
    const t={},form=readForm(f,o,name,t);if(form.unsupported.length)return null;
    const keys=(trace,x,y)=>[...(trace.sizePairAt!=null?[x,y]:[]),...(trace.caption?['Caption']:[]),...(trace.picture?['Picture']:[])];
    return Object.fromEntries([[form.id,keys(t,'ClientWidth','ClientHeight')],...form.controls.map((c,i)=>[c.id,[...(t.sites[i].positionAt!=null?['Left','Top']:[]),...(t.sites[i].tabAt!=null?['TabIndex']:[]),...keys(t.sites[i].object,'Width','Height')]])]);
  };
  V.canAddFormControls=(f,o,name)=>{
    const t={},form=readForm(f,o,name,t);
    return !form.unsupported.length&&Number.isInteger(t.nextId)&&t.nextId>0&&t.nextId<0x7fffffff
      && form.controls.every(c=>Number(c.id.slice(5))<t.nextId);
  };
  V.readForm=readForm;
  V.patchForm=patchForm;
})(typeof window!=='undefined'?window:globalThis);
