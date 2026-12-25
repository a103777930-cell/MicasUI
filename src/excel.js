const xType=k=>'application/vnd.openxmlformats-officedocument.spreadsheetml.'+k+'+xml';
function xValue(doc,cell,value){
 const c=all(doc,'c',S).find(t=>ga(t,'r')===cell);
 if(!c)return;
 c.replaceChildren();c.setAttribute('t','inlineStr');add(add(c,S,'is'),S,'t',{},value)
}
const styleOrder=['numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors','extLst'];
function mergeStyles(current,source){
 const offsets={},numMap={},root=current.documentElement;
 for(const k of ['numFmts','fonts','fills','borders','cellXfs']){
  const dest=ensure(root,S,k,styleOrder),nodes=kids(child(source.documentElement,k));offsets[k]=kids(dest).length;
  if(k==='numFmts'){
   const used=new Set(kids(dest).map(x=>Number(ga(x,'numFmtId'))));
   for(const node of nodes){
    let id=164;while(used.has(id))id++;used.add(id);numMap[ga(node,'numFmtId')]=id;at(node,{numFmtId:id})
   }
  }
  if(k==='cellXfs'){
   for(const node of nodes){
    const fmt=ga(node,'numFmtId','0');
    at(node,{xfId:0,fontId:+ga(node,'fontId')+offsets.fonts,borderId:+ga(node,'borderId')+offsets.borders,fillId:+ga(node,'fillId')+offsets.fills,numFmtId:numMap[fmt]??fmt,applyFont:1,applyBorder:1,applyFill:1})
   }
  }
  for(const node of nodes)dest.appendChild(current.importNode(node,true));
  at(dest,{count:kids(dest).length})
 }
 return offsets.cellXfs
}
async function applyExcel({z,t,main,rels,ct,doc,file,year,title,status,level}){
 const root=doc.documentElement,sheets=child(root,'sheets'),list=kids(sheets,'sheet');
 if(!list.length)fail('找不到 Excel 工作表。');
 if(['1','true'].includes(ga(child(root,'workbookProtection'),'lockStructure')))fail('工作簿结构受保护，无法插入封面。请使用允许编辑的副本。');
 const findSheet=node=>{const rel=byRid(rels,gn(node,R,'id'));return rel?target(main,rel):''};
 if(list.some(item=>!z.has(findSheet(item))))fail(copyMsg);
 const firstPath=findSheet(list[0]);
 const copyright='© '+year+' Micas Networks';
 if(z.has(firstPath)&&z.parts.get(firstPath).size<2*MiB&&/^(Micas )?Cover( \d+)?$/i.test(ga(list[0],'name'))){
  const art=await z.xml(firstPath),cells=new Map(all(art,'c',S).map(e=>[ga(e,'r'),e]));
  if(/MAX\(A14:A500\)/.test(cells.get('F7')?.textContent||'')&&/MAX\(F14:F500\)/.test(cells.get('F9')?.textContent||'')&&cells.has('A5')&&cells.has('A4')){
   const sr=byType(rels,'sharedStrings');
   let shared;
   if(['A4','A5'].some(k=>ga(cells.get(k),'t')==='s')){
    if(!sr||!z.has(target(main,sr)))fail(copyMsg);
    if(z.parts.get(target(main,sr)).size>16*MiB)fail('已有封面的文本索引过大，请用原始文件转换以避免重复插入。');
    shared=(await z.xml(target(main,sr))).documentElement.children;
   }
   const value=k=>{const c=cells.get(k);return ga(c,'t')==='s'?shared[+c.textContent]?.textContent||'':c.textContent};
   const isBrand=/©\s*\d{4}\s*Micas Networks/i.test(value('A5'));
   const isPlaceholder=value('A4')==='xxx.xlsx'&&/^xxx$/i.test(value('A5'));
   if(isBrand||isPlaceholder){
    xValue(art,'A5',copyright);if(title||isPlaceholder)xValue(art,'A4',title||file.name);
    if(status||isPlaceholder)xValue(art,'F8',status||'Draft');if(level)xValue(art,'F10',level);
    if(isPlaceholder){
     const clean=await t.xml('xl/worksheets/sheet1.xml');
     for(const tag of ['sheetPr','cols','pageSetup','pageMargins','printOptions','dataValidations']){
      let e=child(art.documentElement,tag),from=child(clean.documentElement,tag);
      if(e)e.replaceWith(art.importNode(from,true));
      else if(tag==='sheetPr')art.documentElement.prepend(art.importNode(from,true));
      else if(tag==='printOptions')child(art.documentElement,'pageMargins')?.before(art.importNode(from,true))
     }
    }
    z.put(firstPath,art);
    return '已更新已有封面，保留修订记录'
   }
  }
 }
 const art=await t.xml('xl/worksheets/sheet1.xml'),src=await t.xml('xl/styles.xml');
 const preserveSelection=list.some(item=>z.parts.get(findSheet(item)).size>16*MiB);
 if(preserveSelection)at(first(art,'sheetView',S),{tabSelected:0});
 const styleLink=byType(rels,'styles');
 let offset=0;
 if(styleLink){
  const path=target(main,styleLink),style=await z.xml(path);
  offset=mergeStyles(style,src);z.put(path,style)
 }else{
  const path=unique(z,'xl/styles.xml');z.put(path,src);content(ct,path,xType('styles'));link(rels,'styles',path.slice(3))
 }
 for(const kind of ['c','row','col']){
  const attribute=kind==='col'?'style':'s';for(const k of all(art,kind,S))if(k.hasAttribute(attribute))at(k,{[attribute]:+ga(k,attribute)+offset})
 }
 const a4=title||file.name;
 xValue(art,'A4',a4);xValue(art,'A5',copyright);xValue(art,'F8',status||'Draft');xValue(art,'F10',level||'C');
 at(all(art,'c',S).find(e=>ga(e,'r')==='A4'),{s:offset+23});
 const covPath=unique(z,'xl/worksheets/micasCover.xml'),dwPath=unique(z,'xl/drawings/micasCover.xml'),imPath=unique(z,'xl/media/micasLogo.png');
 const sheetR=emptyRels(),drawR=emptyRels(),dw=await t.xml('xl/drawings/drawing1.xml');
 at(first(art,'drawing',S),{'r:id':link(sheetR,'drawing','../'+dwPath.slice(3))});
 at(first(dw,'blip',D),{'r:embed':link(drawR,'image','../'+imPath.slice(3))});
 const logoEnd=first(dw,'to');if(logoEnd){first(logoEnd,'col').textContent='1';first(logoEnd,'colOff').textContent='762000'}
 z.put(covPath,art);z.put(relPath(covPath),sheetR);z.put(dwPath,dw);z.put(relPath(dwPath),drawR);z.put(imPath,await t.read('xl/media/image1.png'),false);
 content(ct,covPath,xType('worksheet'));content(ct,dwPath,'application/vnd.openxmlformats-officedocument.drawing+xml');content(ct,imPath,'image/png');
 const names=new Set(list.map(x=>ga(x,'name').toLowerCase()));let name='Cover',i=2;
 if(names.has('cover'))name='Micas Cover';while(names.has(name.toLowerCase()))name='Micas Cover '+i++;
 const sid=Math.max(...list.map(s=>+ga(s,'sheetId')))+1;
 const sheet=el(sheets,S,'sheet',{name,sheetId:sid,'r:id':link(rels,'worksheet',covPath.slice(3))});
 sheets.insertBefore(sheet,list[0]);
 for(const k of all(doc,'definedName',S))if(k.hasAttribute('localSheetId'))at(k,{localSheetId:+ga(k,'localSheetId')+1});
 const defined=ensure(root,S,'definedNames',['sheets','functionGroups','externalReferences','definedNames','calcPr','oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst']);
 add(defined,S,'definedName',{name:'_xlnm.Print_Area',localSheetId:'0'},"'"+name+"'!$A$1:$I$31");
 if(preserveSelection&&!first(doc,'workbookView',S)){
  const views=child(root,'bookViews')||root.insertBefore(el(root,S,'bookViews'),sheets);
  add(views,S,'workbookView')
 }
 for(const v of all(doc,'workbookView',S))at(v,{activeTab:preserveSelection?+ga(v,'activeTab')+1:0,firstSheet:0});
 for(const sv of all(doc,'customWorkbookView',S))if(sv.hasAttribute('activeSheetId'))at(sv,{activeSheetId:+ga(sv,'activeSheetId')+1});
 if(!preserveSelection)for(const x of list){
  let path=findSheet(x);
  if(!z.has(path)||z.parts.get(path).size>16*MiB)continue;
  const source=await z.string(path);
  if(/\btabSelected\s*=\s*["'](true|1)["']/.test(source)){
   z.put(path,source.replace(/<(?:\w+:)?sheetView\b[^>]*>/g,v=>v.replace(/\btabSelected\s*=\s*["'](true|1)["']/g,'tabSelected="0"')).replace(/encoding=["']utf-16["']/i,'encoding="UTF-8"'))
  }
 }
 const calc=child(root,'calcPr');if(calc)at(calc,{fullCalcOnLoad:'1'});
 return '已添加 '+name+'，保留 '+list.length+' 张原表'+(preserveSelection?'，打开时显示原工作表':'')
}
