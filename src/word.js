const wType=k=>'application/vnd.openxmlformats-officedocument.wordprocessingml.'+k+'+xml';
const wText=p=>all(p,'t',W).map(x=>x.textContent).join('').trim();
const wsid=p=>gn(child(child(p,'pPr'),'pStyle'),W,'val');
const wVal=(el,v)=>at(el,{'w:val':v});
function wordLine(p,text,color='',sz=0){
 const pp=child(p,'pPr');
 deleteAll(kids(p).filter(x=>x!==pp));
 const run=add(p,W,'w:r'),rp=add(run,W,'w:rPr');
 add(rp,W,'w:rFonts',{'w:ascii':'Poppins','w:hAnsi':'Poppins','w:eastAsia':'微软雅黑'});
 if(color)add(rp,W,'w:color',{'w:val':color});
 if(sz)add(rp,W,'w:sz',{'w:val':sz});
 add(run,W,'w:t',{'xml:space':'preserve'},text)
}
function makeReferences(sect,header,footer){
 deleteAll(kids(sect).filter(x=>x.localName==='headerReference'||x.localName==='footerReference'));
 const firstNode=sect.firstChild;
 for(const [type,id] of [['header',header],['footer',footer]]){
  if(!id)continue;
  for(const kind of ['default','even','first'])sect.insertBefore(el(sect,W,'w:'+type+'Reference',{'w:type':kind,'r:id':id}),firstNode);
 }
}
function wordCover(front,year,title,version,existing,aliases=new Map()){
 let cover=child(front,'tbl'),n=0,changed=0;
 if(!cover)return 0;
 for(const para of all(cover,'p',W)){
  const sid=aliases.get(wsid(para))||wsid(para).replace(/^MicasUI\d*_/,''),old=wText(para);
  if(sid==='aff'&&title){
   const width=labelWidth(title);const fs=Math.min(66,Math.max(23,Math.floor((width>33?1650:875)/Math.max(width,1))));
   wordLine(para,title,'FFFFFF',fs)
  }
  if(sid==='aff0'&&old&&(!existing||version))wordLine(para,version?'Version '+version:'Micas Networks','FFFFFF',38);
  if(sid==='aff2'){
   if(n===0&&version)wordLine(para,'Document version: '+version,'595959',18);
   if(n===1&&(!existing||/^(Year:|Date: xx)/i.test(old)))wordLine(para,'Year: '+year,'595959',18);
   n++
  }
 }
 let sec=0;
 for(const x of kids(front)){
  const paras=x.localName==='p'?[x]:all(x,'p',W);
  for(const p of paras){
   if(/^Copyright\s*©\s*\d{4}\s*Micas Networks Inc\.?$/i.test(wText(p))){
    wordLine(p,'Copyright © '+year+' Micas Networks Inc'+(sec?'.':''),sec?'262626':'595959',18);changed++
   }
  }
  if(first(x,'sectPr',W)&&++sec===2)break
 }
 return changed
}
function restyleBody(body,styles,map){
 const names=new Map(all(styles,'style',W).map(n=>[gn(n,W,'styleId'),gn(child(n,'name'),W,'val').toLowerCase()]));
 for(const p of all(body,'p',W)){
  if(!wText(p))continue;
  const id=wsid(p),name=names.get(id)||id,match=name.match(/^(?:heading|标题)\s*([1-9])$/i)||id.match(/^Heading([1-9])$/i);
  let pp=child(p,'pPr'),style=child(pp,'pStyle'),targetId;
  if(match)targetId=match[1];
  else if(/^(?:title|标题)$/i.test(name))targetId='1';
  else if((!id||/^(normal|body text|正文|text body|standard)$/i.test(name))&&!child(pp,'numPr')){
   let inTable=false;for(let u=p.parentElement;u&&u!==body;u=u.parentElement)if(u.localName==='tc')inTable=true;
   targetId=inTable?'TableText':'Text-1'
  }
  if(!map[targetId])continue;
  if(!pp){pp=el(p,W,'w:pPr');p.prepend(pp)}
  if(!style){style=el(pp,W,'w:pStyle');pp.prepend(style)}
  wVal(style,map[targetId]);
  // Retain linked text, identifiers, emphasis, lists and monospace samples.
  for(const r of kids(p,'r')){
   const rp=child(r,'rPr');if(!rp||child(rp,'rStyle')||!child(r,'t'))continue;
   if(/consolas|courier|mono|menlo|symbol|wingdings/i.test(gn(child(rp,'rFonts'),W,'ascii')))continue;
   child(rp,'rFonts')?.remove();
   if(/^\d$/.test(targetId)){child(rp,'sz')?.remove();child(rp,'szCs')?.remove();child(rp,'color')?.remove()}
  }
 }
 for(const tbl of all(body,'tbl',W)){
  let pr=child(tbl,'tblPr');
  if(!pr){pr=el(tbl,W,'w:tblPr');tbl.prepend(pr)}
  if(child(pr,'tblStyle')||child(pr,'tblBorders'))continue;
  const br=inOrder(pr,el(tbl,W,'w:tblBorders'),['tblStyle','tblpPr','tblOverlap','bidiVisual','tblStyleRowBandSize','tblStyleColBandSize','tblW','jc','tblCellSpacing','tblInd','tblBorders','shd','tblLayout','tblCellMar','tblLook','tblCaption','tblDescription','tblPrChange']);
  for(const edge of ['top','left','bottom','right','insideH','insideV'])add(br,W,'w:'+edge,{'w:val':'single','w:sz':edge==='top'?10:4,'w:color':edge==='top'?'0097A8':'CFDFE1'});
 }
}
async function applyWord({z,ct,rels,main,doc,t,year,file,title,version,replaceHeaders}){
 const body=child(doc.documentElement,'body');
 if(!body)fail(copyMsg);
 let styleRel=byType(rels,'styles'),stylePath=styleRel?target(main,styleRel):unique(z,'word/styles.xml');
 const styles=styleRel?await z.xml(stylePath):parse('<w:styles xmlns:w="'+W+'"/>');
 const aliases=new Map();
 for(const st of all(styles,'style',W)){
  const nm=gn(child(st,'name'),W,'val').replace(/^Micas\s+/i,'');
  const role={'封面标题':'aff','封面副标题':'aff0','封面文档版本':'aff2'}[nm];
  if(typeof role==='string')aliases.set(gn(st,W,'styleId'),role)
 }
 const firstTable=child(body,'tbl'),existing=firstTable&&all(firstTable,'pStyle',W).some(e=>aliases.get(gn(e,W,'val'))==='aff'||/^(MicasUI\d*_)?aff$/.test(gn(e,W,'val')))&&/Copyright\s*©.*Micas Networks/.test(wText(firstTable));
 if(existing){
  const placeholder=/M2-?Wxxx/.test(wText(firstTable));
  const changed=wordCover(body,year,title||(placeholder?basename(file.name):''),version||(placeholder?'V1.0':''),!placeholder,aliases);
  if(placeholder){
   const anchor=first(firstTable,'anchor');
   if(anchor){
    at(anchor,{layoutInCell:0});
    for(const [mode,pos] of [['positionH','-43000'],['positionV','1810000']]){
     const axis=child(anchor,mode);if(axis&&child(axis,'posOffset')){at(axis,{relativeFrom:'page'});child(axis,'posOffset').textContent=pos}
    }
   }
  }
  if(!changed)fail('已有封面结构已改变，请检查版权年份。');
  const path='word/_rels/settings.xml.rels';
  if(z.has(path)){
   const settingsRels=await z.xml(path),tpl=byType(settingsRels,'attachedTemplate');
   if(tpl&&ga(tpl,'Target').startsWith('file:')&&z.has('word/settings.xml')){
    const settings=await z.xml('word/settings.xml');deleteAll(all(settings,'attachedTemplate',W));tpl.remove();z.put(path,settingsRels);z.put('word/settings.xml',settings)
   }
  }
  return '已更新封面和版权年份，未重复插入'
 }
 if(!styleRel){link(rels,'styles',stylePath.slice(5));content(ct,stylePath,wType('styles'))}
 const src=await t.xml('word/styles.xml'),frontDoc=await t.xml('word/document.xml'),front=child(frontDoc.documentElement,'body');
 const used=new Set(all(styles,'style',W).map(e=>gn(e,W,'styleId'))),map={};
 const titleIds=new Set(all(styles,'style',W).filter(n=>/^(Title|标题)$/i.test(gn(child(n,'name'),W,'val'))).map(n=>gn(n,W,'styleId')));
 let base='MicasUI_',i=1;while([...used].some(k=>k.startsWith(base)))base='MicasUI'+i+++'_';
 let head=kids(body,'p').find(p=>titleIds.has(wsid(p))&&wText(p));
 const coverTitle=title||(head&&wText(head).length<110?wText(head):basename(file.name).replace(/_/g,' '));
 wordCover(front,year,coverTitle,version||'V1.0',false);
 for(const st of all(src,'style',W)){
  const old=gn(st,W,'styleId');map[old]=base+old;at(st,{'w:styleId':map[old],'w:customStyle':1});
  const name=child(st,'name');wVal(name,'Micas '+gn(name,W,'val'));
  styles.documentElement.appendChild(styles.importNode(st,true))
 }
 z.put(stylePath,styles);
 const ids=new Set(all(doc,'docPr').map(e=>ga(e,'id')));let drawId=1;
 const mapStyles=n=>{
  for(const p of all(n,'pStyle',W)){let k=gn(p,W,'val');if(map[k])wVal(p,map[k])}
  for(const x of all(n,'docPr')){while(ids.has(String(drawId)))drawId++;at(x,{id:drawId});ids.add(String(drawId++))}
 };
 mapStyles(front);
 const media={};
 for(const k of [11,12]){
  const path=unique(z,'word/media/micas'+k+'.png');
  media[k]=path.slice(5);z.put(path,await t.read('word/media/image'+k+'.png'),false);content(ct,path,'image/png')
 }
 const relmap={rId9:link(rels,'image',media[11]),rId10:link(rels,'image',media[12]),rId17:link(rels,'hyperlink','https://www.micasnetworks.com/',true),rId18:link(rels,'hyperlink','mailto:support@micasnetworks.com',true)};
 for(const e of all(front,'*'))for(const k of ['id','embed']){const old=gn(e,R,k);if(relmap[old])at(e,{['r:'+k]:relmap[old]})}
 const refs=[];
 for(const kind of ['header','footer']){
  const part=await t.xml('word/'+kind+'5.xml'),path=unique(z,'word/micas'+kind+'.xml');
  mapStyles(part);
  if(kind==='header'){
   const rr=emptyRels(),rid=link(rr,'image',media[11]);at(first(part,'blip',D),{'r:embed':rid});z.put(relPath(path),rr)
  }
  z.put(path,part);content(ct,path,wType(kind));refs.push(link(rels,kind,path.slice(5)))
 }
 restyleBody(body,styles,map);
 if(!child(body,'sectPr')){
  const sect=add(body,W,'w:sectPr');
  add(sect,W,'w:pgSz',{'w:w':11906,'w:h':16838});add(sect,W,'w:pgMar',{'w:left':1134,'w:right':1134,'w:top':1418,'w:bottom':1418,'w:header':680,'w:footer':680,'w:gutter':0})
 }
 let firstSec=true,kept=false;
 for(const sec of all(body,'sectPr',W)){
  if(sec.parentNode.localName==='sectPrChange')continue;
  const hasHeader=child(sec,'headerReference'),hasFooter=child(sec,'footerReference');
  if(replaceHeaders||firstSec&&!hasHeader&&!hasFooter)makeReferences(sec,...refs);
  else if(!replaceHeaders&&(hasHeader||hasFooter)){
   kept=true;
   if(firstSec&&(!hasHeader||!hasFooter)){
    const fresh=el(sec,W,'w:sectPr');
    makeReferences(fresh,hasHeader?null:refs[0],hasFooter?null:refs[1]);
    const fixed=kids(sec).find(x=>x.localName!=='headerReference'&&x.localName!=='footerReference')||null;
    for(const ref of kids(fresh))sec.insertBefore(ref,hasHeader?fixed:hasFooter)
   }
  }
  if(firstSec&&!child(sec,'pgNumType'))inOrder(sec,el(sec,W,'w:pgNumType',{'w:start':1}),['headerReference','footerReference','type','pgSz','pgMar','paperSrc','pgBorders','lnNumType','pgNumType','cols','formProt','vAlign','noEndnote','titlePg','textDirection','bidi','rtlGutter','docGrid','printerSettings','sectPrChange']);
  firstSec=false
 }
 // Prepend only the cover and legal sections. User content and in-document relationships stay in place.
 const oldFirst=body.firstChild;
 for(const part of kids(front))body.insertBefore(doc.importNode(part,true),oldFirst);
 return kept?'已加入封面与版权页，保留原页眉页脚':'已套用封面、版权页、页眉页脚与正文样式'
}
