'use strict';
const MiB=1024*1024, T='[Content_Types].xml',enc=new TextEncoder(),dec=new TextDecoder('utf-8',{fatal:true});
const CRC=Uint32Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n});
function crc32(b){let h=0xffffffff;for(let i=0;i<b.length;i++)h=(h>>>8)^CRC[(h^b[i])&255];return (~h)>>>0}
const bytes64=s=>{const raw=atob(s),out=new Uint8Array(raw.length);for(let i=0;i<raw.length;i++)out[i]=raw.charCodeAt(i);return out};
function fail(msg){throw new Error(msg)}
const copyMsg='文件已损坏、已加密或格式不兼容，请用 Office 重新另存为普通文档。';
async function decompress(data,size){
 let r=new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
 const out=new Uint8Array(size);let n=0;
 try{for(;;){let {done,value}=await r.read();if(done)break;if(n+value.length>size){await r.cancel();fail(copyMsg)}out.set(value,n);n+=value.length}}finally{r.releaseLock()}
 if(n!==size)fail(copyMsg);return out;
}
async function compress(bytes){
 const stream=new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate-raw'));
 return new Uint8Array(await new Response(stream).arrayBuffer());
}
class Archive{
 constructor(){this.parts=new Map()}
 static async open(input){
  const a=new Archive(),b=input instanceof Uint8Array?input:new Uint8Array(await input.arrayBuffer()),v=new DataView(b.buffer,b.byteOffset,b.byteLength);
  const u=i=>v.getUint16(i,true),l=i=>v.getUint32(i,true);
  let e=b.length-22;
  for(;e>=Math.max(0,b.length-65557);e--)if(l(e)===0x06054b50&&e+22+u(e+20)===b.length)break;
  if(e<Math.max(0,b.length-65557)||l(e+4)||u(e+10)>30000||l(e+16)+l(e+12)>e)fail(copyMsg);
  let expanded=0,offset=l(e+16);
  for(let i=0;i<u(e+10);i++){
   const o=offset;
   if(o+46>e||l(o)!==0x02014b50||u(o+8)&1||![0,8].includes(u(o+10)))fail(copyMsg);
   const name=dec.decode(b.subarray(o+46,o+46+u(o+28))),len=l(o+20),size=l(o+24),pos=l(o+42),method=u(o+10);
   offset=o+46+u(o+28)+u(o+30)+u(o+32);
   if(!name||name.startsWith('/')||/[\0\\]/.test(name)||name.split('/').includes('..')||a.has(name)||pos+30>e||l(pos)!==0x04034b50)fail(copyMsg);
   const start=pos+30+u(pos+26)+u(pos+28);expanded+=size;
   if(start+len>l(e+16)||(!method&&size!==len)||u(pos+8)!==method)fail(copyMsg);
   if(expanded>750*MiB||size>400*MiB)fail('文件解压后过大，请拆分后再试。');
   if(name.endsWith('/'))continue;
   a.parts.set(name,{data:b.subarray(start,start+len),size,hash:l(o+16),method});
  }
  return a
 }
 names(){return Array.from(this.parts.keys())}
 has(p){return this.parts.has(p)}
 async read(p){
  const e=this.parts.get(p);if(!e)fail('缺少文档部件 '+p);
  if(e.pending)return e.data;
  if(e.size>64*MiB)fail('单个文档部件超过 64 MB，请拆分文件后再试。');
  const buf=e.method===8?await decompress(e.data,e.size):e.data;
  if(crc32(buf)!==e.hash)fail('文件完整性检查失败，请重新保存原文件。');return buf
 }
 async string(p){
  const b=await this.read(p);
  return (b[0]===255&&b[1]===254?new TextDecoder('utf-16le'):b[0]===254&&b[1]===255?new TextDecoder('utf-16be'):dec).decode(b)
 }
 async xml(p){return parse(await this.string(p))}
 put(p,data,pack=true){
  if(data instanceof Document ||data instanceof Element)data=serialize(data);
  if(typeof data==='string')data=enc.encode(data);
  this.parts.set(p,{data,size:data.length,pack,pending:true});
 }
 async blob(mime='application/zip'){
  let offset=0;const headers=[],files=[],now=new Date(),date=((now.getFullYear()-1980)<<9)|((now.getMonth()+1)<<5)|now.getDate(),time=(now.getHours()<<11)|(now.getMinutes()<<5)|(now.getSeconds()>>1);
  for(const [name,entry] of this.parts){
   let {size,method,data,hash}=entry;
   if(entry.pending){hash=crc32(data);method=0;if(entry.pack&&size>160){const z=await compress(data);if(z.length<size){method=8;data=z}}}
   const utf=enc.encode(name),lh=new Uint8Array(30+utf.length),ch=new Uint8Array(46+utf.length);
   const a=new DataView(lh.buffer),c=new DataView(ch.buffer);
   a.setUint32(0,0x04034b50,true);a.setUint16(4,20,true);a.setUint16(6,0x800,true);a.setUint16(8,method,true);a.setUint16(10,time,true);a.setUint16(12,date,true);
   a.setUint32(14,hash,true);a.setUint32(18,data.length,true);a.setUint32(22,size,true);a.setUint16(26,utf.length,true);lh.set(utf,30);
   c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);ch.set(lh.subarray(4,30),6);c.setUint32(42,offset,true);ch.set(utf,46);
   files.push(lh,data);headers.push(ch);offset+=lh.length+data.length;
  }
  const end=new DataView(new ArrayBuffer(22));end.setUint32(0,0x06054b50,true);end.setUint16(8,headers.length,true);end.setUint16(10,headers.length,true);
  end.setUint32(12,headers.reduce((n,h)=>n+h.length,0),true);end.setUint32(16,offset,true);
  return new Blob([...files,...headers,end.buffer],{type:mime})
 }
}
const defaults={
 pptx:['ppt/presentation.xml','PowerPoint','presentationml.presentation'],
 docx:['word/document.xml','Word','wordprocessingml.document'],
 xlsx:['xl/workbook.xml','Excel','spreadsheetml.sheet']
};
const mimeOf=ext=>'application/vnd.openxmlformats-officedocument.'+defaults[ext][2];
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',PR='http://schemas.openxmlformats.org/package/2006/relationships',CT='http://schemas.openxmlformats.org/package/2006/content-types',P='http://schemas.openxmlformats.org/presentationml/2006/main',D='http://schemas.openxmlformats.org/drawingml/2006/main',W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const nsmap={r:R,a:D,w:W,p:P,xml:'http://www.w3.org/XML/1998/namespace'};
function parse(s){
 if(/<!DOCTYPE|<!ENTITY/i.test(s))fail('含有不支持的 XML 声明。');
 const doc=new DOMParser().parseFromString(s,'application/xml');
 if(doc.getElementsByTagName('parsererror').length)fail('文档 XML 无法解析，请在 Office 中另存后重试。');
 return doc
}
function serialize(node){return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+new XMLSerializer().serializeToString(node.documentElement||node)}
const all=(n,k,ns='*')=>n?[...n.getElementsByTagNameNS(ns,k)]:[], first=(n,k,ns='*')=>n?.getElementsByTagNameNS(ns,k)[0]||null;
const kids=(n,k)=>n?[...n.children].filter(x=>!k||x.localName===k):[],child=(n,k)=>kids(n,k)[0]||null;
const ga=(n,k,d='')=>n?.getAttribute(k)??d, gn=(n,ns,k,d='')=>n?.getAttributeNS(ns,k)??d;
const at=(n,o)=>{for(const [k,v] of Object.entries(o)){const pre=nsmap[k.split(':')[0]];if(k.includes(':')&&pre)n.setAttributeNS(pre,k,String(v));else n.setAttribute(k,String(v))}return n};
function el(n,ns,tag,attrs={},text=null){
 const x=at((n.ownerDocument||n).createElementNS(ns,tag),attrs);if(text!==null)x.textContent=text;return x
}
function add(n,ns,k,attrs={},txt=null){let x=el(n,ns,k,attrs,txt);n.appendChild(x);return x}
function inOrder(n,x,order){
 const i=order.indexOf(x.localName),before=kids(n).find(y=>order.indexOf(y.localName)>i);
 n.insertBefore(x,before||null);return x
}
function ensure(n,ns,k,order){return child(n,k.split(':').pop())||inOrder(n,el(n,ns,k),order)}
function deleteAll(arr){for(const x of arr)x.remove()}
function resolvePath(origin,relative){
 const stack=relative.startsWith('/')?[]:origin.split('/').slice(0,-1);
 for(let s of relative.split('/')){if(s==='..'){if(!stack.length)fail(copyMsg);stack.pop()}else if(s&&s!=='.')stack.push(s)}
 return stack.join('/')
}
function relPath(path){let a=path.split('/'),f=a.pop();return [...a,'_rels',f+'.rels'].join('/')}
const emptyRels=()=>parse('<Relationships xmlns="'+PR+'"/>');
async function relations(z,p){return z.has(relPath(p))?z.xml(relPath(p)):emptyRels()}
const byType=(doc,kind)=>kids(doc.documentElement).find(e=>ga(e,'Type').endsWith('/'+kind));
const byRid=(doc,id)=>kids(doc.documentElement).find(e=>ga(e,'Id')===id);
const target=(origin,rel)=>resolvePath(origin,ga(rel,'Target'));
function link(doc,type,path,external=false){
 let n=1;const used=new Set(kids(doc.documentElement).map(k=>ga(k,'Id')));
 while(used.has('rIdMicas'+n))n++;
 const id='rIdMicas'+n;add(doc.documentElement,PR,'Relationship',{Id:id,Type:R+'/'+type,Target:path,...(external?{TargetMode:'External'}:{})});return id
}
function content(ct,path,type){
 let x=kids(ct.documentElement,'Override').find(e=>ga(e,'PartName')==='/'+path);
 if(x)x.setAttribute('ContentType',type);else add(ct.documentElement,CT,'Override',{PartName:'/'+path,ContentType:type});
}
function unique(z,path){
 let n=2,p=path;while(z.has(p))p=path.replace(/(\.[^.]+)$/,'_'+n+++'$1');return p
}
const basename=f=>f.replace(/\.[^.]+$/,'').replace(/_Micas(?: \(\d+\))?$/i,'');
const labelWidth=s=>Array.from(s).reduce((n,c)=>n+(/[^\x00-\xff]/.test(c)?1.82:1),0);
const cleanText=s=>String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').trim();
const templates=new Map();
async function template(ext){
 if(!templates.has(ext)){
  const zip=await Archive.open(bytes64(document.getElementById('data-'+ext).textContent.trim()));templates.set(ext,zip)
 }return templates.get(ext)
}
async function inspect(file){
 const ext=file.name.split('.').pop().toLowerCase();
 if(!Object.hasOwn(defaults,ext))fail('请使用 .pptx、.docx 或 .xlsx 格式。');
 if(file.name.startsWith('~$'))fail('这是 Office 临时文件，请选择原文档。');
 if(file.size>120*MiB)fail('单个文件请控制在 120 MB 以内。');
 let z=await Archive.open(file);const actual=Object.keys(defaults).filter(k=>z.has(defaults[k][0]));
 if(actual.length!==1||!z.has(T))fail(copyMsg);
 if(actual[0]!==ext)fail('文件内容与扩展名不符，请另存为 .'+actual[0]+'。');
 if(!z.has('_rels/.rels'))fail(copyMsg);
 const main=defaults[ext][0],rootRel=byType(await z.xml('_rels/.rels'),'officeDocument');
 if(!rootRel||ga(rootRel,'TargetMode')==='External'||target('',rootRel)!==main)fail(copyMsg);
 if(ext==='xlsx'||ext==='pptx'){
  const root=(await z.xml(main)).documentElement,r=await relations(z,main);
  const entries=ext==='xlsx'?kids(child(root,'sheets'),'sheet'):kids(child(root,'sldIdLst'),'sldId');
  if(!entries.length)fail(copyMsg);
  const refs=new Map(kids(r.documentElement).map(x=>[ga(x,'Id'),x]));
  for(const entry of entries){
   const ref=refs.get(gn(entry,R,'id'));
   if(!ref||ga(ref,'TargetMode')==='External'||!z.has(target(main,ref)))fail('文件缺少工作表或幻灯片，请在 Office 中检查并另存后重试。')
  }
 }
 const ct=await z.xml(T);
 if(z.names().some(p=>/(_xmlsignatures\/|vbaProject\.bin$)/i.test(p)))fail('为保护宏或数字签名，请先导出不含宏和签名的副本。');
 if(!kids(ct.documentElement,'Override').some(e=>ga(e,'PartName')==='/'+defaults[ext][0]&&ga(e,'ContentType')===mimeOf(ext)+'.main+xml'))fail('暂不支持此 Office 变体，请另存为普通 .'+ext+' 文件。');
 return ext
}
async function convertOne(file,ext,year,opts){
 const z=await Archive.open(file),t=await template(ext),ct=await z.xml(T),main=defaults[ext][0],doc=await z.xml(main),rels=await relations(z,main);
 if(doc.documentElement.namespaceURI!==({docx:W,xlsx:S,pptx:P})[ext])fail('请另存为普通 Office Open XML 格式后重试。');
 if(!byType(ct,'rels')&&!kids(ct.documentElement,'Default').some(e=>ga(e,'Extension')==='rels')) add(ct.documentElement,CT,'Default',{Extension:'rels',ContentType:'application/vnd.openxmlformats-package.relationships+xml'});
 const data={file,ext,year:String(year),...opts,z,t,ct,doc,main,rels};
 const msg=await ({docx:applyWord,pptx:applySlides,xlsx:applyExcel})[ext](data);
 z.put(main,doc);z.put(relPath(main),rels);z.put(T,ct);
 return {blob:await z.blob(mimeOf(ext)),msg}
}
