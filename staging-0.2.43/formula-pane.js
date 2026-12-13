(()=>{
'use strict';
const F=NoteMarkFormula,O=NoteMarkFormulaOffice;
let target=null,editing=false,lastPreview=null,request=null;
const container=document.createElement('details');container.id='formula-panel';container.innerHTML='<summary>独立 LaTeX 公式</summary><p>在独立段落输入 $$ LaTeX $$ 后按 ⌘,（Windows 为 Ctrl+,）生成公式。点击公式后再按一次即可恢复源码。源码随公式图片同步。</p><button id="formula-source">载入当前段落</button><button id="formula-list">读取本页公式</button><select id="formula-choice" aria-label="本页公式"><option value="">选择已有公式…</option></select><textarea id="formula-tex" aria-label="LaTeX 公式源码" placeholder="\\frac{a}{b}"></textarea><button id="formula-preview">预览公式</button><img id="formula-preview-image" alt="公式预览" hidden style="max-width:100%"><button id="formula-apply" disabled>应用到已载入的位置</button><button id="formula-resume">核对当前笔记块的上次公式插入</button><button id="formula-copy">复制 LaTeX Markdown</button><p id="formula-status"></p>';
document.getElementById('convert').before(container);
const el=id=>document.getElementById('formula-'+id),say=text=>el('status').textContent=text;
const hostRequests=new Map();
function host(command,extra={}){
 const id=crypto.randomUUID();return new Promise((resolve,reject)=>{
  const timer=setTimeout(()=>{hostRequests.delete(id);reject(Error('扩展未响应；原内容保留。'));},5000);
  hostRequests.set(id,{resolve,reject,timer});parent.postMessage({channel:'notemark.v2',hostCommand:command,id,...extra},'https://onenote.officeapps.live.com');
 });
}
async function guarded(work,input=null){
 const lease=await host('formula-begin');
 if(typeof lease?.token!=='string')throw Error('扩展未提供有效的公式操作标识，正文未修改。');
 const check=async()=>{if(input!==null&&el('tex').value!==input)throw Error('公式源码在处理期间变化，原内容保留。');await host('formula-check',{token:lease.token});};
 try{return await work(check);}finally{await host('formula-end',{token:lease.token}).catch(()=>{});}
}
window.addEventListener('message',e=>{
 if(e.origin!=='https://onenote.officeapps.live.com'||e.source!==parent||e.data?.channel!=='notemark.formula.host')return;
 const p=hostRequests.get(e.data.id);if(!p)return;clearTimeout(p.timer);hostRequests.delete(e.data.id);e.data.ok?p.resolve(e.data.result):p.reject(Error(e.data.error));
});
function show(tex,point,writable=true,unavailable=false){target=point;el('tex').value=tex;el('apply').disabled=!writable;lastPreview=null;el('preview-image').hidden=true;container.open=true;say(writable?'已载入，可预览或应用。':unavailable?'图片尚未加载，请先在正文中显示该公式，再重新读取。':'图片已被编辑；已取回保存源码，禁用覆盖。可以复制源码另建公式。');}
async function prepare(point){
 const data=await O.load(point);
 show(data.tex,point,data.writable,data.unavailable);
 say('已载入公式，正在生成预览…');
 preview().catch(error=>{if(target===point&&el('tex').value===data.tex)say(error.message);});
}
window.NoteMarkFormulaPane={prepare};
async function action(work){if(typeof ready!=='undefined'&&!ready)throw Error('OneNote 尚未就绪。');if(editing||typeof busy!=='undefined'&&busy)throw Error('正在处理，请稍后重试。');editing=true;if(typeof busy!=='undefined')busy=true;try{return await work();}finally{editing=false;if(typeof busy!=='undefined')busy=false;}}
function click(id,work){el(id).onclick=()=>Promise.resolve().then(work).catch(e=>say((e.wrote?'写入已发出，请检查图片与原文；未自动重试。 ':'')+(e.message||String(e))));}
click('source',()=>{
 if(typeof bridgeFormula!=='undefined'&&!bridgeFormula)throw Error('请先加载支持公式的新版本 Chrome 扩展。');
 if(request)throw Error('正在定位当前段落。');
 const id=crypto.randomUUID();return new Promise((resolve,reject)=>{
  const timer=setTimeout(()=>{request=null;reject(Error('扩展未响应，请先点击正文中的 $$ 公式段落。'));},12000);
  request={id,resolve,reject,timer};parent.postMessage({channel:'notemark.v2',hostCommand:'formula-prepare',id},'https://onenote.officeapps.live.com');
 });
});
let choices=[];
click('list',()=>action(async()=>{choices=await O.scan();const select=el('choice');select.replaceChildren(new Option('选择已有公式…',''));choices.forEach((point,i)=>select.add(new Option((i+1)+'. '+point.tex.slice(0,55),String(i))));say('读取到 '+choices.length+' 个带源码的 NoteMark 公式。');}));
el('choice').onchange=()=>{const point=choices[Number(el('choice').value)];if(el('choice').value===''||!point)return;action(async()=>{await host('formula-locate',{description:point.description}).catch(()=>{});const data=await O.load(point);show(data.tex,point,data.writable,data.unavailable);}).catch(e=>say(e.message));};
async function preview(){
 const input=el('tex').value,current=target;
 const png=await F.png(input);
 if(target!==current||el('tex').value!==input)return;
 lastPreview=png;
 el('preview-image').src='data:image/png;base64,'+png.base64;
 el('preview-image').hidden=false;
 say('预览已生成。点击“应用到已载入的位置”保存。');
}
click('preview',()=>action(preview));
click('apply',()=>action(async()=>{
 if(typeof bridgeFormula!=='undefined'&&!bridgeFormula)throw Error('请先加载支持公式的新版本 Chrome 扩展。');
 const point=target;
 if(!point)throw Error('请先载入当前段落或已有公式。');
 const input=el('tex').value,source=F.tex(input);
 const png=lastPreview?.tex===source?lastPreview:await F.png(source);
 if(target!==point||el('tex').value!==input)throw Error('预览时公式位置或源码发生变化，取消写入。');
 const result=await guarded(check=>O.replace(point,png,check),input);target=null;el('apply').disabled=true;
 say('公式已保存，源码随图片同步。点击公式后的空行继续输入；修改时请重新读取本页公式。');
 return result;
}));
click('resume',()=>action(async()=>{const result=await guarded(check=>O.resumePending(check));target=null;el('apply').disabled=true;say(result.undone?'已核对撤销后的原内容。可以重新载入公式。':result.text?'已核对公式还原后的 LaTeX 源码。':'已核对上次插入的公式图片。');}));
click('copy',async()=>{await navigator.clipboard.writeText(F.markdown(el('tex').value));say('已复制公式 Markdown。');});
async function toggleFormula(anchor){
 if(typeof anchor?.token!=='string')throw Error('请先重新加载新版 NoteMark 扩展。');
 const check=()=>host('formula-check',{token:anchor.token});
 await check();
 if(anchor.description)return O.restore(anchor.description,check);
 const before=await snapshot(undefined,false,anchor.location);
 if(before.list||before.visualList)throw Error('请把公式写在列表外的独立段落中。');
 if(before.text!==anchor.source)throw Error('当前公式源码已变化，取消转换。');
 const point={...before.location,type:'RichText',text:before.text};
 const png=await F.png(before.text);
 await check();
 return O.replace(point,png,check);
}
window.addEventListener('message',async event=>{
 if(event.origin!=='https://onenote.officeapps.live.com'||event.source!==parent||event.data?.channel!=='notemark.v2')return;
 if(event.data.hostCommand)return;
 if(request&&event.data.id===request.id&&'ok' in event.data){clearTimeout(request.timer);const p=request;request=null;event.data.ok?p.resolve():p.reject(Error(event.data.error));return;}
 const {mode,id,anchor}=event.data;
 if(typeof id!=='string'||!['formula-source','formula-toggle'].includes(mode)||!document.getElementById('bridge').checked)return;
 try{
  if(typeof ready!=='undefined'&&!ready)throw Error('OneNote 未就绪。');
  const result=await action(async()=>{
   if(mode==='formula-toggle'){
    const result=await toggleFormula(anchor);
    say(anchor.description?'已还原 LaTeX 源码。':'公式已写入正文。点击公式后可按快捷键恢复源码。');
    return result;
   }
   const before=await snapshot(undefined,false,anchor);
   if(before.list||before.visualList)throw Error('请将公式放在列表外的独立段落。');
   await prepare({...before.location,type:'RichText',text:before.text});
   return {loaded:true};
  });
  event.source.postMessage({channel:'notemark.v2',id,ok:true,result},event.origin);
 }catch(error){say(error.message);event.source.postMessage({channel:'notemark.v2',id,ok:false,error:error.message,wrote:error.wrote??false},event.origin);}
});
})();
