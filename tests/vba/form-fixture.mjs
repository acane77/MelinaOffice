// Construct a bounded MS-OFORMS f/o record for a streamed CommandButton.
// This is synthetic specification data, not an Office-authored sample.
const u16=n=>Buffer.from([n&255,n>>>8&255]);
const u32=n=>Buffer.from([n&255,n>>>8&255,n>>>16&255,n>>>24&255]);
const concat=(...parts)=>Buffer.concat(parts);
const str=s=>concat(Buffer.from(s),Buffer.alloc((4-s.length%4)%4));
const record=(version,mask,...fields)=>{
  const body=concat(u32(mask),...fields);return concat(u16(version),u16(body.length),body);
};
export function formStreams(){
  const object=record(0x0200,(1<<3)|(1<<5),u32(0x80000002),str('OK'),u32(2540),u32(1270));
  const site=record(0,0x1f5,u32(0x80000007),u32(1),u32(3),u32(object.length),u16(0),u16(17),str('Button1'),u32(254),u32(508));
  const sites=concat(Buffer.from([0,1,0,0]),site);
  const f=concat(record(0x0400,(1<<6)|(1<<10)|(1<<19),u32(0x8004),u32(0x80000004),u32(5080),u32(2540),str('Test')),u32(1),u32(sites.length),sites);
  return {f,object};
}

export function nativeFormProject(B) {
  const V=B.vba, {f,object}=formStreams();
  const scalar='Attribute VB_PredeclaredId = True\r\n';
  const bytes=V.createNative([
    {name:'Module1',kind:'standard',source:'Public Sub Hello()\r\nUserForm1.Show\r\nMsgBox "M7_AFTER"\r\nEnd Sub\r\n'},
    {name:'UserForm1',kind:'class',source:scalar+'Private Sub UserForm_Initialize()\r\nButton1.Caption = "Ready"\r\nMsgBox "M7_INITIALIZE"\r\nEnd Sub\r\nPrivate Sub UserForm_Activate()\r\nMsgBox Button1.Caption\r\nMe.Hide\r\nEnd Sub\r\n'}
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
