// Construct a bounded MS-OFORMS f/o record for a streamed CommandButton.
// This is synthetic specification data, not an Office-authored sample.
const u16=n=>Buffer.from([n&255,n>>>8&255]);
const u32=n=>Buffer.from([n&255,n>>>8&255,n>>>16&255,n>>>24&255]);
const concat=(...parts)=>Buffer.concat(parts);
const str=s=>concat(Buffer.from(s),Buffer.alloc((4-s.length%4)%4));
const record=(version,mask,...fields)=>{
  const body=concat(u32(mask),...fields);return concat(u16(version),u16(body.length),body);
};
export function formStreams(withCounter=false){
  const object=record(0x0200,(1<<3)|(1<<5),u32(0x80000002),str('OK'),u32(2540),u32(1270));
  const site=record(0,0x1f5,u32(0x80000007),u32(1),u32(3),u32(object.length),u16(0),u16(17),str('Button1'),u32(254),u32(508));
  const sites=concat(Buffer.from([0,1,0,0]),site);
  const f=concat(record(0x0400,(withCounter?1<<3:0)|(1<<6)|(1<<10)|(1<<19),...(withCounter?[u32(1)]:[]),
    u32(0x8004),u32(0x80000004),u32(5080),u32(2540),str('Test')),u32(1),u32(sites.length),sites);
  return {f,object};
}

export function nestedFormStorage(V) {
  const leaf=name=>{
    const {f,o}=V.writeForm({name:'Page',type:'Form',controls:[{name,type:'Label',properties:{Caption:name}}]});
    return {f,o};
  };
  const site=(name,id,type,size)=>{
    const mask=0x1d4|(name?1:0)|(size?32:0);
    return record(0,mask,...(name?[u32(0x80000000+name.length)]:[]),u32(id),u32(size?0x33:0x23),
      ...(size?[u32(size)]:[]),u16(0),u16(type),...(name?[str(name)]:[]),u32(0),u32(0));
  };
  const form=(...sites)=>{
    const data=concat(Buffer.from([0,0x80|sites.length,1,0]),...sites);
    return concat(record(0x0400,0x440,u32(0x8004),u32(4200),u32(3200)),u32(sites.length),u32(data.length),data);
  };
  const tab=record(0x0200,0x80030,u32(24),u32(4200),u32(3200),
    u32(0x80000005),str('First'),u32(0x80000006),str('Second'));
  const root='Nested', tabs=root+'/i02';
  const streams=new Map([
    [root+'/f',form(site('Frame1',1,14),site('Pages',2,57))],
    [root+'/o',Buffer.alloc(0)],
    [tabs+'/f',form(site('',3,18,tab.length),site('FirstPage',4,7),site('SecondPage',5,7))],
    [tabs+'/o',tab],
    [tabs+'/x',concat(record(0x0200,0),record(0x0200,0),record(0x0200,0),record(0x0200,6,u32(2),u32(3)),u32(5),u32(4))],
  ]);
  for(const [path,name] of [[root+'/i01','InFrame'],[tabs+'/i04','InFirst'],[tabs+'/i05','InSecond']]){
    const {f,o}=leaf(name);streams.set(path+'/f',f);streams.set(path+'/o',o);
  }
  return {stream:path=>streams.get(path)};
}

export function nativeFormProject(B,withCounter=false,lifecycle=false) {
  const V=B.vba, {f,object}=formStreams(withCounter);
  const scalar='Attribute VB_PredeclaredId = True\r\n';
  const bytes=V.createNative([
    {name:'Module1',kind:'standard',source:'Public Sub Hello()\r\nUserForm1.Show\r\nMsgBox "M7_AFTER"\r\nEnd Sub\r\n'},
    {name:'UserForm1',kind:'class',source:scalar+(lifecycle?'Private closeAttempts As Integer\r\n':'')+
      'Private Sub UserForm_Initialize()\r\nButton1.Caption = "Ready"\r\nMsgBox "M7_INITIALIZE"\r\nEnd Sub\r\nPrivate Sub UserForm_Activate()\r\nMsgBox Button1.Caption\r\n'+
      (lifecycle?'Unload Me\r\nUnload Me\r\n':'Me.Hide\r\n')+'End Sub\r\n'+
      (lifecycle?'Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)\r\ncloseAttempts = closeAttempts + 1\r\nMsgBox "M7_QUERYCLOSE"\r\nIf closeAttempts = 1 Then Cancel = 1\r\nEnd Sub\r\nPrivate Sub UserForm_Terminate()\r\nMsgBox "M7_TERMINATE"\r\nEnd Sub\r\n':'')}
  ],'{12345678-1234-4234-8234-123456789ABC}');
  const cfb=B.cfb(bytes), replacements=new Map([
    ['PROJECT',V.encode(B.decode(cfb.stream('PROJECT'),1252).replace(/^Class=UserForm1$/m,'BaseClass=UserForm1'),1252)],
    ['UserForm1/f',f],['UserForm1/o',object],
  ]);
  const entries=cfb.entries.map(e=>({...e,size:replacements.get(e.path)?.length??e.size}));
  entries.push({name:'UserForm1',path:'UserForm1',type:1,size:0});
  for(const [path,data] of replacements)if(path.includes('/'))entries.push({name:path.split('/').at(-1),path,type:2,size:data.length});
  return V.pack({root:cfb.root,entries,stream:path=>replacements.get(path)??cfb.stream(path)});
}
