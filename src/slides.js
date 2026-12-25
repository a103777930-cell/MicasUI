const pptType=s=>'application/vnd.openxmlformats-officedocument.presentationml.'+s+'+xml';
const emu=914400;
const pText=x=>all(x,'t',D).map(e=>e.textContent).join('').trim();
const shapePh=x=>child(child(kids(x).find(e=>/^nv.*Pr$/.test(e.localName)),'nvPr'),'ph');
const shapes=x=>kids(first(x,'spTree',P)).filter(e=>!['nvGrpSpPr','grpSpPr','extLst'].includes(e.localName));
const pptGeometry=x=>child(x,'xfrm')||child(child(x,'spPr')||child(x,'grpSpPr'),'xfrm');
function stampSlide(doc,year,templateDate=false){
 let n=0;
 for(const para of all(doc,'p',D)){
  const nodes=all(para,'t',D),text=nodes.map(x=>x.textContent).join('');
  for(const match of text.matchAll(/©\s*(\d{4})(?=\s*Micas\s*Networks)/gi)){
   const start=match.index+match[0].length-4;let offset=0;
   for(const t of nodes){
    const v=t.textContent,a=Math.max(0,start-offset),b=Math.min(v.length,start+4-offset);
    if(a<b)t.textContent=v.slice(0,a)+year.slice(offset+a-start,offset+b-start)+v.slice(b);
    offset+=v.length;
   }
   n++
  }
 }
 if(templateDate)for(const dt of all(doc,'fld',D))if(/^datetime/.test(ga(dt,'type')))for(const t of all(dt,'t',D)){
  if(/^\d{4}\/5\/13$/.test(t.textContent)){t.textContent=t.textContent.replace(/^\d{4}/,year);n++}
 }
 return n
}
function mapTarget(p){return p.replace(/([^/]+)$/,'micasUI_$1')}
async function installMaster({z,t,rels,ct,doc,year}){
 let parent=child(doc.documentElement,'sldMasterIdLst');
 if(!parent){parent=el(doc,P,'p:sldMasterIdLst');doc.documentElement.prepend(parent)}
 const used=new Set(kids(parent).map(e=>+ga(e,'id')));let id=2147483648;
 for(const p of z.names().filter(k=>/^ppt\/slideMasters\/[^/]+\.xml$/.test(k))){
  for(const e of all(await z.xml(p),'sldLayoutId',P))used.add(+ga(e,'id'))
 }
 const next=()=>{while(used.has(id))id++;return id++};
 const mid=next();
 const layouts=new Map();
 for(const path of t.names()){
  const dest=mapTarget(path);
  if(z.has(dest))fail('检测到另一套 Micas 版式，请使用原始文件重新转换。');
  if(path.endsWith('.rels')){
   const part=await t.xml(path);
   for(const l of kids(part.documentElement))at(l,{Target:mapTarget(ga(l,'Target'))});
   z.put(dest,part)
  }else if(path.startsWith('ppt/media/')){
   z.parts.set(dest,t.parts.get(path));
   content(ct,dest,({png:'image/png',jpeg:'image/jpeg',jpg:'image/jpeg',emf:'image/x-emf',svg:'image/svg+xml'})[path.split('.').pop()]);
  }else if(path.startsWith('ppt/theme/')){
   z.parts.set(dest,t.parts.get(path));content(ct,dest,'application/vnd.openxmlformats-officedocument.theme+xml')
  }else{
   const part=await t.xml(path),isMaster=path.includes('/slideMasters/');
   stampSlide(part,year,true);
   if(isMaster){
    for(const e of all(part,'sldLayoutId',P))at(e,{id:next()});
    at(first(part,'cSld',P),{name:'Micas Networks'});
   }else{
    const num=+path.match(/Layout(\d+)\./)[1];layouts.set(num,part);
   }
   z.put(dest,part);content(ct,dest,pptType(isMaster?'slideMaster':'slideLayout'));
  }
 }
 const rid=link(rels,'slideMaster','slideMasters/micasUI_slideMaster1.xml');
 parent.prepend(el(doc,P,'p:sldMasterId',{id:mid,'r:id':rid}));
 return layouts
}
function geometryRect(x){
 const off=child(x,'off'),extent=child(x,'ext');if(!off||!extent)return null;
 return [+ga(off,'x'),+ga(off,'y'),+ga(extent,'cx'),+ga(extent,'cy')].map(x=>x/emu)
}
function sourceRect(shape,layout,master){
 const own=geometryRect(pptGeometry(shape));if(own)return own;
 const ph=shapePh(shape);if(!ph)return null;
 const idx=ga(ph,'idx','0'),role=ga(ph,'type','obj');
 const lp=shapes(layout).find(y=>shapePh(y)&&ga(shapePh(y),'idx','0')===idx);
 const mp=shapes(master).find(y=>shapePh(y)&&ga(shapePh(y),'type')===(['title','ctrTitle'].includes(role)?'title':'body'));
 return geometryRect(pptGeometry(lp))||geometryRect(pptGeometry(mp))
}
function writeRect(shape,rect){
 const tag=shape.localName;
 let xf=pptGeometry(shape);
 if(!xf){
  if(tag==='graphicFrame'){xf=el(shape,P,'p:xfrm');shape.insertBefore(xf,child(shape,'graphic'))}
  else{
   const p=child(shape,tag==='grpSp'?'grpSpPr':'spPr');if(!p)return false;
   xf=el(p,D,'a:xfrm');p.prepend(xf)
  }
 }
 const [x,y,cx,cy]=rect.map(v=>Math.round(v*emu));
 at(ensure(xf,D,'a:off',['off','ext','chOff','chExt']),{x,y});
 at(ensure(xf,D,'a:ext',['off','ext','chOff','chExt']),{cx:Math.max(0,cx),cy:Math.max(0,cy)});return true
}
function placeText(shape,layout,idx,cap,color){
 const tpl=shapes(layout).find(x=>{const ph=shapePh(x);return ph&&ga(ph,'idx','0')===String(idx)});
 if(!tpl)fail('无法匹配所选版式的文本位置。');
 const orig=first(shape,'nvPr',P);if(!orig)fail('文本形状无法编辑。');
 const ph=shapePh(tpl).cloneNode(true);ph.removeAttribute('hasCustomPrompt');
 child(orig,'ph')?.remove();orig.prepend(ph);
 const sp=child(shape,'spPr');
 if(sp)sp.replaceChildren();child(shape,'style')?.remove();
 const tx=child(shape,'txBody');
 if(!tx)return;
 let bp=child(tx,'bodyPr');
 if(bp)bp.replaceWith(el(tx,D,'a:bodyPr'));else tx.prepend(el(tx,D,'a:bodyPr'));
 bp=child(tx,'bodyPr');add(bp,D,'a:normAutofit');
 const list=child(tx,'lstStyle');if(list)list.replaceChildren();
 const t=pText(shape),len=labelWidth(t),lines=kids(tx,'p').length;
 let sz=Math.min(cap,Math.max(1200,Math.round((idx===22?3600:cap)*100/Math.max(100,len))));
 if(idx===22)sz=Math.min(cap,Math.max(1500,Math.floor((len<27?102000:184000)/Math.max(1,len))));
 if(idx===0)sz=Math.min(cap,Math.max(1300,Math.floor(148500/Math.max(1,len))));
 if(cap===2000)sz=Math.max(1300,Math.min(2000,Math.floor(22400/Math.max(lines,1)),Math.floor((idx===1?1550000:670000)/Math.max(1,len))));
 for(const p of kids(tx,'p')){
  const pp=child(p,'pPr');if(pp){
   const level=ga(pp,'lvl','0');const bullets=kids(pp).filter(x=>x.localName.startsWith('bu'));
   pp.replaceChildren();for(const attr of [...pp.attributes])pp.removeAttributeNode(attr);
   if(cap===2000){at(pp,{lvl:level});for(const e of bullets)pp.append(e)}
  }
  for(const r of kids(p).filter(n=>n.localName==='r'||n.localName==='fld')){
   let rp=child(r,'rPr');
   if(!rp){rp=el(r,D,'a:rPr');r.prepend(rp)}
   const keep=kids(rp).filter(x=>['hlinkClick','hlinkMouseOver','rtl','extLst'].includes(x.localName));
   rp.replaceChildren();at(rp,{sz:Math.round(sz*(cap===2000?Math.max(.75,1-.075*Number(ga(pp,'lvl','0'))):1))});
   add(add(rp,D,'a:solidFill'),D,'a:srgbClr',{val:color});
   add(rp,D,'a:latin',{typeface:'Arial'});add(rp,D,'a:ea',{typeface:'微软雅黑'});
   for(const e of keep)rp.append(e);
  }
  child(p,'endParaRPr')?.remove()
 }
}
function scaleContent(items,sw,sh,hasTitle){
 const list=items.filter(it=>it.rect);
 if(!list.length)return;
 let left=Math.min(0,...list.map(x=>x.rect[0])),top=Math.min(...list.map(x=>x.rect[1])),right=Math.max(sw,...list.map(x=>x.rect[0]+x.rect[2])),bottom=Math.max(...list.map(x=>x.rect[1]+x.rect[3]));
 top=Math.min(top,hasTitle?sh*.145:0);bottom=Math.max(bottom,sh*.9);
 const width=13.3333,height=6.68,minY=hasTitle?1.05:.08;
 const scale=Math.min(width/(right-left),(height-minY)/Math.max(.2,bottom-top),width/sw,7.5/sh);
 const x0=(width-scale*(right-left))/2-left*scale,y0=minY+(height-minY-scale*(bottom-top))*.5-top*scale;
 for(const it of list){
  const [x,y,w,h]=it.rect,shape=it.node;
  if(!writeRect(shape,[x*scale+x0,y*scale+y0,w*scale,h*scale]))continue;
  const oldPh=shapePh(shape);if(oldPh)oldPh.remove();
  for(const rp of [...all(shape,'rPr',D),...all(shape,'defRPr',D),...all(shape,'endParaRPr',D)]){
   if(rp.hasAttribute('sz'))at(rp,{sz:Math.min(400000,Math.max(100,Math.round(+ga(rp,'sz')*scale)))});
   else if(oldPh)at(rp,{sz:Math.round(1900*scale)});
  }
  for(const tc of all(shape,'gridCol',D))if(tc.hasAttribute('w'))at(tc,{w:Math.round(+ga(tc,'w')*scale)});
  for(const tr of all(shape,'tr',D))if(tr.hasAttribute('h'))at(tr,{h:Math.round(+ga(tr,'h')*scale)})
 }
}
function preserveBackdrop(slide,cs,sw,sh,conservative){
 const bg=child(cs,'bg'),spTree=child(cs,'spTree');
 if(!bg||!spTree)return false;
 const prop=child(bg,'bgPr'),fill=kids(prop).find(e=>e.localName.endsWith('Fill'));
 if(!fill)return conservative;
 const solid=child(fill,'srgbClr'),scheme=child(fill,'schemeClr');
 if(fill.localName==='noFill'||(fill.localName==='solidFill'&&(/^(fff|ffffff)$/i.test(ga(solid,'val'))||/^(bg1|lt1)$/.test(ga(scheme,'val')))))return false;
 // Place background art in the same coordinate system as editable content, above the footer.
 const used=new Set(all(slide,'cNvPr').map(e=>+ga(e,'id')));let id=1;while(used.has(id))id++;
 const pic=fill.localName==='blipFill',shape=el(slide,P,pic?'p:pic':'p:sp');
 const nv=add(shape,P,pic?'p:nvPicPr':'p:nvSpPr');
 add(nv,P,'p:cNvPr',{id,name:'Background '+id});
 add(nv,P,pic?'p:cNvPicPr':'p:cNvSpPr');add(nv,P,'p:nvPr');
 if(pic){
  const blip=add(shape,P,'p:blipFill');
  for(const a of fill.attributes)if(!a.name.startsWith('xmlns'))blip.setAttributeNS(a.namespaceURI,a.name,a.value);
  for(const x of kids(fill))blip.append(x.cloneNode(true))
 }
 const sp=add(shape,P,'p:spPr');writeRect(shape,[0,0,sw,sh]);
 add(add(sp,D,'a:prstGeom',{prst:'rect'}),D,'a:avLst');
 if(!pic)sp.append(fill.cloneNode(true));
 add(add(sp,D,'a:ln'),D,'a:noFill');
 const before=kids(spTree).find(x=>!['nvGrpSpPr','grpSpPr'].includes(x.localName));
 spTree.insertBefore(shape,before||null);bg.remove();return true
}
async function applySlides(input){
 const {z,t,doc,ct,main,rels,year,conservative}=input;
 const slides=kids(child(doc.documentElement,'sldIdLst'),'sldId');
 if(!slides.length)fail('演示文稿中未找到幻灯片。');
 const masterPaths=z.names().filter(s=>/^ppt\/slideMasters\/[^/]+\.xml$/.test(s));
 const stored=masterPaths.some(k=>k.includes('micasUI_'));
 const candidates=z.names().filter(p=>/^ppt\/(slideLayouts|slideMasters)\/[^/]+\.xml$/.test(p)&&(!stored||p.includes('micasUI_')));
 if(stored||candidates.length>=20){
  const branded=[],dates=[];
  for(const k of candidates){
   const d=await z.xml(k);
   if(stampSlide(d,year))branded.push([k,d]);
   if(/Layout23.xml$/i.test(k))dates.push([k,d])
  }
  if(stored||branded.length>=5){
   if(!branded.length)fail('未找到可更新的 Micas 版权标识。');
   for(const [k,d] of branded)z.put(k,d);
   for(const [k,d] of dates)if(stampSlide(d,year,true))z.put(k,d);
   return '已更新 Micas 母版年份，保留 '+slides.length+' 页原排版'
  }
 }
 const layouts=await installMaster(input),size=child(doc.documentElement,'sldSz');
 const sw=(+ga(size,'cx')||9144000)/emu,sh=(+ga(size,'cy')||6858000)/emu;
 if(size)at(size,{cx:12192000,cy:6858000,type:'screen16x9'});
 else inOrder(doc.documentElement,el(doc,P,'p:sldSz',{cx:12192000,cy:6858000,type:'screen16x9'}),['sldIdLst','sldSz','notesSz','defaultTextStyle','extLst']);
 const cache=new Map(),review=[];
 async function loadRef(origin,rels,type){
  const rel=byType(rels,type);if(!rel)return [null,''];
  const path=target(origin,rel);if(!z.has(path))return [null,''];
  if(!cache.has(path))cache.set(path,await z.xml(path));return [cache.get(path),path]
 }
 for(const [index,node] of slides.entries()){
  const sr=byRid(rels,gn(node,R,'id'));if(!sr)fail('第 '+(index+1)+' 页的引用不完整。');
  const path=target(main,sr),slide=await z.xml(path),rr=await relations(z,path),root=slide.documentElement,cs=child(root,'cSld');
  if(!cs)fail(copyMsg);
  const [oldLayout,lp]=await loadRef(path,rr,'slideLayout'),[oldMaster]=oldLayout?await loadRef(lp,await relations(z,lp),'slideMaster'):[null];
  const backdrop=preserveBackdrop(slide,cs,sw,sh,conservative);
  const objects=shapes(slide).map(node=>({node,text:pText(node),role:ga(shapePh(node),'type','obj'),rect:sourceRect(node,oldLayout,oldMaster)}));
  const text=objects.filter(it=>it.node.localName==='sp'&&it.text&&!['dt','sldNum','ftr','hdr'].includes(it.role));
  const extras=objects.filter(it=>!text.includes(it));
  let title=text.find(it=>['title','ctrTitle'].includes(it.role));
  if(!title){
   const top=[...text].sort((a,b)=>(a.rect?.[1]??99)-(b.rect?.[1]??99))[0];
   if(top&&labelWidth(top.text)<98&&(top.rect?.[1]<=sh*.15||index===0&&text.length<=2&&extras.length===0||text.length===1&&extras.length===0))title=top
  }
  const others=text.filter(it=>it!==title).sort((a,b)=>(a.rect?.[0]??0)-(b.rect?.[0]??0));
  const hasSimpleText=text.every(it=>{const sp=child(it.node,'spPr');return !child(sp,'solidFill')&&!child(sp,'blipFill')&&!child(sp,'gradFill')&&!child(sp,'custGeom')&&['rect',''].includes(ga(child(sp,'prstGeom'),'prst'))});
  const basic=title&&!conservative&&hasSimpleText&&extras.length===0&&!first(slide,'timing',P)&&!first(slide,'oleObj')&&labelWidth(title.text)<115&&all(title.node,'p',D).length<=2;
  let layout=9,complex=false;
  if(basic&&index===slides.length-1&&others.length===0&&/^(thank\s*you|thanks|感谢|谢谢|问答|Q\s*&\s*A)/i.test(title.text)){
   layout=21;placeText(title.node,layouts.get(21),10,4000,'FFFFFF');
  }else if(basic&&index===0&&others.length<3&&others.every(i=>labelWidth(i.text)<90&&all(i.node,'p',D).length<=2)&&(title.role==='ctrTitle'||!others.length||others.some(i=>i.role==='subTitle')||title.rect?.[1]>sh*.18||others.length===1&&others[0].role==='obj'&&all(others[0].node,'p',D).length===1)){
   layout=2;placeText(title.node,layouts.get(2),22,4800,'FFFFFF');
   others.sort((a,b)=>(a.rect?.[1]??0)-(b.rect?.[1]??0)).forEach((i,n)=>placeText(i.node,layouts.get(2),n?21:10,n?1600:2300,'FFFFFF'));
  }else if(basic&&others.length<=2&&others.every(it=>labelWidth(it.text)<(others.length===2?480:980)&&all(it.node,'p',D).length<=18)){
   layout=others.length===2?7:5;placeText(title.node,layouts.get(layout),0,3300,'FFFFFF');
   others.forEach((it,n)=>placeText(it.node,layouts.get(layout),layout===7&&n?12:1,2000,'4D5E69'))
  }else{
   complex=true;
   const moveTitle=title&&!backdrop&&!conservative&&['title','ctrTitle'].includes(title.role)&&labelWidth(title.text)<84&&!first(slide,'timing',P);
   if(moveTitle){layout=5;placeText(title.node,layouts.get(5),0,3300,'FFFFFF')}
   const rest=objects.filter(it=>!(moveTitle&&it===title));
   for(const it of rest)if(!it.rect&&it.text)it.rect=[.65,1.25,sw-1.3,sh-1.75];
   scaleContent(rest,sw,sh,!!moveTitle);
  }
  if(complex||others.some(it=>labelWidth(it.text)>350)||labelWidth(title?.text||'')>62)review.push(index+1);
  if(!backdrop)child(cs,'bg')?.remove();at(root,{showMasterSp:'1'});
  const override=child(root,'clrMapOvr');if(override)override.replaceChildren(el(override,D,'a:masterClrMapping'));
  const l=byType(rr,'slideLayout'),newTarget='../slideLayouts/micasUI_slideLayout'+layout+'.xml';
  if(l)at(l,{Target:newTarget});else link(rr,'slideLayout',newTarget);
  z.put(path,slide);z.put(relPath(path),rr)
 }
 return slides.length+' 页已套用母版'+(review.length?' · 请复核第 '+review.slice(0,14).join('、')+(review.length>14?' 等':'')+' 页的图文位置':'')
}

