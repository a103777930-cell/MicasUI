const $=id=>document.getElementById(id);
const node=(tag,cl,txt)=>{const n=document.createElement(tag);if(cl)n.className=cl;if(txt!==undefined)n.textContent=txt;return n};
const icon=k=>{const v=document.createElementNS('http://www.w3.org/2000/svg','svg'),use=document.createElementNS(v.namespaceURI,'use');use.setAttribute('href','#i-'+k);v.setAttribute('aria-hidden','true');v.append(use);return v};
const curr=new Date().getFullYear();
$('now').textContent=curr;
const years=[...new Set([2025,2026,2027,curr-2,curr-1,curr,curr+1,curr+2])].sort((a,b)=>a-b);
for(const y of years)$('year').add(new Option(String(y),String(y),false,y===curr));
$('year').add(new Option('自定义','custom'));
$('custom-year').value=String(curr);
const getYear=()=>$('year').value==='custom'?$('custom-year').value.trim():$('year').value;
const validYear=()=>/^[1-9]\d{3}$/.test(getYear());
const modal=$('modal');
function openModal(title,inside){
 $('dialog-title').textContent=title;$('modal-body').replaceChildren(inside);modal.showModal();modal.scrollTop=0;
}
$('dismiss').onclick=()=>modal.close();
modal.addEventListener('click',e=>{if(e.target===modal){const r=modal.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)modal.close()}});
$('help').onclick=()=>openModal('使用帮助',$('helpText').content.cloneNode(true));
const descriptions={
 pptx:'使用 Micas 16∶9 母版。常见标题、单栏、双栏、致谢页面自动匹配。含图片、拓扑或动画的复杂页面尽量保留相对位置，请在 PowerPoint 里复核。',
 docx:'加入 Micas 封面、版权和免责声明，应用页眉、页码及常用标题和正文样式。默认从文档标题或文件名生成封面标题。',
 xlsx:'在原表前插入 Micas 封面，包含文件名、状态、保密等级与修订记录。版本和生效日期仍由修订记录计算。'
};
for(const card of document.querySelectorAll('.card'))card.onclick=()=>{
 const ext=card.dataset.ext,box=node('div'),preview=node('div','preview');
 const img=card.querySelector('img').cloneNode(true);img.alt=defaults[ext][1]+' 模板样例';preview.append(img);
 box.append(preview,node('p',null,descriptions[ext]+' 预览为固定示例，实际转换使用所选年份。'));openModal(defaults[ext][1]+' 模板示例',box)
};
function edit(item){
 const form=node('form','dialog-form'),fields={};
 form.append(node('div','filename',item.file.name));
 const field=(label,key,ph='',options=null,max=90)=>{
  const l=node('label','',label),i=options?node('select'):node('input');
  if(options){for(const [value,name] of options)i.add(new Option(name,value))}
  else{i.maxLength=max;i.placeholder=ph}
  i.value=item.opts[key]||'';l.append(i);form.append(l);fields[key]=i
 };
 const flag=(label,key)=>{
  const l=node('label','check'),c=node('input');c.type='checkbox';c.checked=!!item.opts[key];l.append(c,document.createTextNode(label));form.append(l);fields[key]=c
 };
 if(item.ext==='docx'){
  field('封面标题','title','自动提取标题，或使用原文件名',null,75);
  field('文档版本','version','新封面默认为 V1.0',null,18);
  flag('用 Micas 页眉和页脚替换已有内容','replaceHeaders');
 }else if(item.ext==='xlsx'){
  field('封面文件名','title',item.file.name,null,80);
  field('文档状态','status','',[['','新封面使用 Draft，已有封面不改'],['Draft','草稿 · Draft'],['Revision','修订 · Revision'],['Official','正式 · Official']]);
  field('保密等级','level','新封面默认为 C',null,12);
 }else{
  flag('保留原内容布局，统一套用 Micas 页脚版式','conservative');
 }
 form.append(node('p','',descriptions[item.ext]));
 const actions=node('div','actions'),cancel=node('button','text-btn','取消'),ok=node('button','primary','保存设置');
 cancel.type='button';cancel.onclick=()=>modal.close();ok.type='submit';actions.append(cancel,ok);form.append(actions);
 form.onsubmit=e=>{
  e.preventDefault();for(const [key,n] of Object.entries(fields))item.opts[key]=n.type==='checkbox'?n.checked:cleanText(n.value);
  resetItem(item);render();modal.close()
 };
 openModal('转换设置',form)
}
let files=[],busy=false,validBrowser=true;
const stateText={ready:'待转换',done:'已完成',working:'转换中',error:'未处理',reading:'识别中'};
const fmtSize=n=>n>=MiB?(n/MiB).toFixed(1)+' MB':Math.max(1,Math.round(n/1024))+' KB';
const warning=s=>{$('warning').textContent=s;$('warning').hidden=!s};
const resetItem=i=>{if(i.ext){i.result=null;i.state='ready';i.message=''}};
function setYear(){
 $('custom-year').hidden=$('year').value!=='custom';
 files.forEach(resetItem);warning(validYear()?'':'请输入有效的四位年份，如 2027。');render()
}
$('year').onchange=()=>{setYear();if(!$('custom-year').hidden)$('custom-year').select()};
$('custom-year').oninput=setYear;
function iconBtn(id,label,fn,extra=''){
 const b=node('button','icon-button '+extra);b.title=label;b.setAttribute('aria-label',label);b.append(icon(id));b.disabled=busy;b.onclick=fn;return b
}
function render(){
 const job=files.length>0,good=files.filter(i=>i.state==='ready'),done=files.filter(i=>i.state==='done'),bad=files.filter(i=>i.state==='error');
 $('work').classList.toggle('has-items',job);$('jobs').hidden=!job;$('choose').disabled=busy||!validBrowser;
 $('choose').replaceChildren(icon(job?'plus':'up'),document.createTextNode(job?'继续添加':'选择文件'));
 $('dropTitle').textContent=job?'拖入更多文件':'将文件拖到这里';
 $('dropText').textContent=job?'可混合添加 PowerPoint、Word 和 Excel 文件':'支持 .pptx、.docx、.xlsx，可一次选择多份文件';
 for(const k of ['year','custom-year','clear','picker'])$(k).disabled=busy||!validBrowser;
 $('count').textContent=files.length;$('queue').replaceChildren();
 for(const i of files){
  const status=i.state,x=i.ext,wrap=node('div','file-row '+(x||''));wrap.dataset.state=status;
  const fileIcon=node('div','file-icon',({docx:'W',xlsx:'X',pptx:'P'})[x]||'!'),info=node('div','meta'),name=node('div','filename',i.file.name);name.title=i.file.name;
  const detail=node('div','detail',i.message||(x?defaults[x][1]+' 模板  ·  '+fmtSize(i.file.size)+(Object.values(i.opts).some(Boolean)?'  ·  已自定义':''):'检查文件格式…'));
  if(i.message?.includes('请复核'))detail.classList.add('caution');
  info.append(name,detail);const state=node('span','state '+status,stateText[status]);
  const controls=node('div','controls');
  if(i.result)controls.append(iconBtn('download','下载 '+i.output,()=>download(i.result,i.output),'download'));
  if(x)controls.append(iconBtn('gear','转换设置 '+i.file.name,()=>edit(i)));
  controls.append(iconBtn('close','移除 '+i.file.name,()=>{files=files.filter(o=>o!==i);render();warning('')}));
  wrap.append(fileIcon,info,state,controls);$('queue').append(wrap)
 }
 const button=$('convert'),running=files.find(x=>x.state==='working'),isExport=!good.length&&done.length>0;
 button.disabled=busy||!validYear()||(!good.length&&!done.length);
 button.replaceChildren(document.createTextNode(busy?(running?'转换中…':document.body.dataset.reading?'识别中…':'正在打包…'):isExport?(done.length===1?'重新下载':'下载 ZIP'):(good.length>1?'全部转换':'开始转换')),icon(isExport?'download':'arrow'));
 let text=good.length?(good.length+' 份待转换'+(good.length+done.length>1?'，完成后打包下载':'，生成新的可编辑文件')):'';
 if(done.length)text=(text?text+' · ':'')+done.length+' 份已完成';
 if(bad.length)text+=(text?' · ':'')+bad.length+' 份未处理';
 if(running)text='正在处理 '+(done.length+1)+' / '+(done.length+good.length+1);
 $('feedback').textContent=text;
}
function fileNames(){
 let names=new Set(files.map(i=>i.file.name.toLowerCase()));
 for(const i of files){
  if(!i.ext)continue;
  let root=cleanText(basename(i.file.name)).replace(/[\\/:*?"<>|\u202a-\u202e\u2066-\u2069]/g,'_').trim()||'Document';
  root=Array.from(root).slice(0,100).join('');while(enc.encode(root).length>206)root=Array.from(root).slice(0,-1).join('');
  let label=root+'_Micas',n=1;
  while(names.has((label+'.'+i.ext).toLowerCase()))label=root+'_Micas ('+(++n)+')';
  i.output=label+'.'+i.ext;names.add(i.output.toLowerCase())
 }
}
async function enqueue(selected){
 if(busy||!validBrowser||!selected.length)return;
 if(files.length+selected.length>30){warning('一次最多处理 30 份文件，请分批选择。');return}
 let bytes=files.filter(i=>i.ext).reduce((n,i)=>n+i.file.size,0);
 if(selected.reduce((n,f)=>n+f.size,bytes)>300*MiB){warning('本批总大小超过 300 MB，请分批选择。');return}
 document.body.dataset.reading='1';busy=true;warning('');
 const items=selected.map(file=>({file,state:'reading',opts:{}}));
 files.push(...items);render();
 try{
  for(const i of items){
   try{i.ext=await inspect(i.file);i.state='ready'}
   catch(e){i.message=e instanceof TypeError?copyMsg:e.message||copyMsg;i.state='error'}
  }
 }finally{fileNames();busy=false;delete document.body.dataset.reading;render()}
}
$('clear').onclick=()=>{if(!busy){files=[];$('picker').value='';warning('');render()}};
$('choose').onclick=ev=>{ev.stopPropagation();$('picker').click()};
$('drop').onclick=()=>{if(!busy&&validBrowser)$('picker').click()};
$('picker').onchange=e=>{const list=Array.from(e.target.files||[]);e.target.value='';enqueue(list)};
let dragDepth=0;
for(const event of ['dragenter','dragleave','dragover','drop'])document.addEventListener(event,e=>{
 e.preventDefault();
 if(event==='dragenter')dragDepth++;
 if(event==='dragleave')dragDepth=Math.max(0,dragDepth-1);
 if(event==='drop'){dragDepth=0;enqueue(Array.from(e.dataTransfer?.files||[]))}
 if(event==='dragover'&&e.dataTransfer)e.dataTransfer.dropEffect='copy';
 document.body.classList.toggle('dragging',dragDepth>0&&!busy)
});
function download(blob,name){
 const url=URL.createObjectURL(blob),a=node('a');a.href=url;a.download=name;a.hidden=true;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000)
}
async function exportFiles(){
 const ready=files.filter(i=>i.result);
 if(!ready.length)return;
 if(ready.length===1){download(ready[0].result,ready[0].output);return}
 const archive=new Archive();
 for(let f of ready)archive.put(f.output,new Uint8Array(await f.result.arrayBuffer()),false);
 download(await archive.blob(),'MicasUI_'+getYear()+'.zip')
}
$('convert').onclick=async()=>{
 if(busy||!validYear())return;
 const jobs=files.filter(i=>i.state==='ready');
 busy=true;warning('');$('progress').hidden=!jobs.length;$('progress').firstElementChild.style.width='0';render();
 try{
  for(const [k,i] of jobs.entries()){
   i.state='working';render();await new Promise(r=>setTimeout(r,10));
   try{
    const result=await convertOne(i.file,i.ext,getYear(),i.opts);
    i.result=result.blob;i.message=result.msg;i.state='done';
   }catch(e){
    i.state='error';i.message=e instanceof TypeError?'此文档结构暂不兼容，请另存为普通 Office 文件后再试。':e.message||copyMsg;
    console.warn('转换中止',e)
   }
   $('progress').firstElementChild.style.width=(100*(k+1)/jobs.length)+'%';render()
  }
  await exportFiles()
 }catch(e){warning('打包未完成，请使用各文件旁的下载按钮单独保存。')}
 finally{busy=false;$('progress').hidden=true;render()}
};
try{new CompressionStream('deflate-raw');new DecompressionStream('deflate-raw');if(!Object.hasOwn)throw Error()}catch{
 validBrowser=false;warning('此浏览器缺少本地解压功能，请下载文件后使用新版 Chrome 或 Edge 打开。')
}
render();
