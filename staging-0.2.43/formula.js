(function(root){
'use strict';
const prefix='NoteMarkFormula/v1:';
function tex(value){
 if(typeof value!=='string'||value.length>4000||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))throw Error('公式必须是最多 4000 字符的 LaTeX 文本。');
 let source=value.trim();
 if(source.startsWith('$$')){if(!source.endsWith('$$')||source.length<5)throw Error('独立公式需要成对的 $$。');source=source.slice(2,-2).trim();}
 if(!source||source.includes('$$'))throw Error('请只输入一个独立公式。');
 // No external packages, links, HTML, or file access. The renderer is local.
 if(/\\(?:require|href|url|html\w*|includegraphics|input|include|write|read|def|gdef|let|newcommand|renewcommand)\b/i.test(source))throw Error('首期公式不支持外部资源、HTML 或自定义宏。');
 return source;
}
function markdown(value){return '$$\n'+tex(value)+'\n$$';}
function description(source,digest,original,id){
 if(!/^[a-f0-9]{64}$/.test(digest))throw Error('公式图片校验码无效。');
 const data={tex:tex(source),sha256:digest};
 if(original!==undefined||id!==undefined){
  if(typeof original!=='string'||!/^\s*\$\$[^\r\n]+\$\$\s*$/.test(original)||/[\r\n]/.test(original)||tex(original)!==data.tex||typeof id!=='string'||!/^[a-f0-9-]{36}$/.test(id))throw Error('公式原文记录无效。');
  data.source=original;data.id=id;
 }
 const result=prefix+JSON.stringify(data);
 if(result.length>26000)throw Error('公式说明过长。');
 return result;
}
function fromDescription(value){
 if(typeof value!=='string'||!value.startsWith(prefix))return null;
 if(value.length>26000)throw Error('公式说明过长。');
 let data;try{data=JSON.parse(value.slice(prefix.length));}catch{throw Error('公式源码记录损坏，未修改图片。');}
 const fields=data&&Object.keys(data).sort().join(',');
 if(fields!=='sha256,tex'&&fields!=='id,sha256,source,tex')throw Error('公式源码记录无效，未修改图片。');
 description(data.tex,data.sha256,data.source,data.id);
 return {...data,tex:tex(data.tex)};
}
function imageBytes(value){
 if(typeof value!=='string'||value.length>6000000)throw Error('公式图片过大，未修改。');
 const base64=value.replace(/^data:image\/[a-z0-9.+-]+;base64,/i,'');
 if(!/^[a-z0-9+/]+={0,2}$/i.test(base64))throw Error('公式图片编码无效。');
 return Uint8Array.from(atob(base64),c=>c.charCodeAt(0));
}
async function digest(bytes){
 const hash=await crypto.subtle.digest('SHA-256',bytes);
 return [...new Uint8Array(hash)].map(n=>n.toString(16).padStart(2,'0')).join('');
}
const imageDigest=async value=>digest(imageBytes(value));
async function pixelDigest(value){
 const bytes=imageBytes(value);
 if(bytes.length<33||![137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82].every((byte,i)=>bytes[i]===byte))return null;
 const header=new DataView(bytes.buffer);
 const width=header.getUint32(16),height=header.getUint32(20);
 if(!width||!height||width>2000||height>2000)return null;
 const bitmap=await createImageBitmap(new Blob([bytes],{type:'image/png'}));
 try{
  if(bitmap.width!==width||bitmap.height!==height)return null;
  const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;
  const ctx=canvas.getContext('2d');ctx.drawImage(bitmap,0,0);
  const hash=await digest(ctx.getImageData(0,0,width,height).data);
  return width+'x'+height+':'+hash;
 }finally{bitmap.close();}
}
let rendererPromise;
async function renderer(){
 if(root.MathJax?.tex2svgPromise){
  let timer;
  try{await Promise.race([root.MathJax.startup?.promise,new Promise((_,reject)=>{timer=setTimeout(()=>reject(Error('公式渲染器启动超时，正文未修改。')),20000);})]);return root.MathJax;}
  finally{clearTimeout(timer);}
 }
 if(!rendererPromise)rendererPromise=new Promise((resolve,reject)=>{
  root.MathJax={startup:{typeset:false},tex:{packages:{'[-]':['autoload','require','configmacros','noundefined']},maxMacros:500,maxBuffer:5000},svg:{fontCache:'none'},options:{enableMenu:false}};
  const script=document.createElement('script');script.src='vendor/mathjax-tex-svg-3.2.2.js';
  let settled=false;
  const fail=error=>{if(settled)return;settled=true;clearTimeout(timer);rendererPromise=null;script.remove();reject(error);};
  const timer=setTimeout(()=>fail(Error('公式渲染器加载超时，正文未修改。')),20000);
  script.onload=()=>Promise.resolve(root.MathJax?.startup?.promise).then(()=>{
   if(settled)return;
   if(typeof root.MathJax?.tex2svgPromise!=='function')return fail(Error('公式渲染器未能启动，正文未修改。'));
   settled=true;clearTimeout(timer);resolve(root.MathJax);
  },()=>fail(Error('公式渲染器启动失败，正文未修改。')));
  script.onerror=()=>fail(Error('公式渲染器未能加载，正文未修改。'));
  document.head.append(script);
 });
 return rendererPromise;
}
async function png(value){
 const source=tex(value),mj=await renderer();
 const result=await mj.tex2svgPromise(source,{display:true,em:18,ex:9,containerWidth:900});
 if(result.querySelector('[data-mjx-error],[data-mml-node="merror"]'))throw Error('LaTeX 语法不受支持或不完整，源码已保留。');
 const svg=result.querySelector('svg');if(!svg)throw Error('未生成公式，源码已保留。');
 const box=svg.getAttribute('viewBox').split(/\s+/).map(Number);
 if(box.length!==4||box.some(x=>!Number.isFinite(x))||box[2]<=0||box[3]<=0)throw Error('公式尺寸无效。');
 const factor=Math.min(.018,880/box[2],580/box[3]);
 const w=Math.ceil(box[2]*factor),h=Math.ceil(box[3]*factor),width=w+16,height=h+16;
 svg.setAttribute('xmlns','http://www.w3.org/2000/svg');svg.setAttribute('width',String(w));svg.setAttribute('height',String(h));svg.style.color='#000';
 const url=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(svg)],{type:'image/svg+xml'}));
 try{
  const image=new Image();await new Promise((resolve,reject)=>{image.onload=resolve;image.onerror=()=>reject(Error('公式转图片失败，正文未修改。'));image.src=url;});
  const canvas=document.createElement('canvas');canvas.width=width*2;canvas.height=height*2;
  const ctx=canvas.getContext('2d');ctx.scale(2,2);ctx.fillStyle='#fff';ctx.fillRect(0,0,width,height);ctx.drawImage(image,8,8,w,h);
  return {tex:source,base64:canvas.toDataURL('image/png').split(',')[1],width,height};
 }finally{URL.revokeObjectURL(url);}
}
const api={tex,markdown,description,fromDescription,imageDigest,pixelDigest,renderer,png,prefix};
if(typeof module!=='undefined')module.exports=api;else root.NoteMarkFormula=api;
})(typeof window!=='undefined'?window:globalThis);
