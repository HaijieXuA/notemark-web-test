(function(root){
'use strict';
const F=root.NoteMarkFormula;
async function pageOutlines(ctx){
 const app=ctx.application,book=app.getActiveNotebook(),page=app.getActivePage();
 book.load('id');page.load('id,title');page.contents.load('items/type');await ctx.sync();
 if(typeof document!=='undefined'&&document.getElementById('allpages')?.checked===false&&page.title.trim()!=='NoteMark Web Test')throw Error('已限制为测试页。');
 const outlines=page.contents.items.filter(x=>x.type==='Outline').map(x=>x.outline);
 if(outlines.length>400)throw Error('页面内容块过多，取消公式操作。');
 for(const o of outlines){o.load('id');o.paragraphs.load('items/id,items/type');}await ctx.sync();
 return {book,page,outlines};
}
async function resolve(ctx,point){
 const state=await pageOutlines(ctx);
 if(state.book.id!==point.notebook||state.page.id!==point.page)throw Error('当前页面已变化，取消公式操作。');
 const outline=state.outlines.find(o=>o.id===point.outline),items=outline?.paragraphs.items;
 if(!items||!point.ids||items.length!==point.ids.length||items.some((p,i)=>p.id!==point.ids[i]))throw Error('公式所在笔记块已变化，请重新载入公式。');
 const paragraph=items.find(p=>p.id===point.paragraph);
 if(!paragraph||paragraph.type!==point.type)throw Error('公式目标已变化，未修改。');
 paragraph.paragraphs.load('items/id');
 if(point.type==='Image'){paragraph.image.load('id,description');}
 else if(point.type==='RichText')paragraph.richText.load('text');else throw Error('不支持此公式目标。');
 await ctx.sync();
 if(paragraph.paragraphs.items.length)throw Error('此段落含子内容，不能替换为公式。');
 return {...state,outline,paragraph};
}
async function scan(){return OneNote.run(async ctx=>{
 const {book,page,outlines}=await pageOutlines(ctx),rows=[];
 for(const o of outlines)for(const p of o.paragraphs.items)if(p.type==='Image'){p.image.load('description');rows.push({p,o});}
 await ctx.sync();
 return rows.flatMap(({p,o})=>{try{const data=F.fromDescription(p.image.description);return data?[{...data,notebook:book.id,page:page.id,outline:o.id,paragraph:p.id,type:'Image',ids:o.paragraphs.items.map(x=>x.id)}]:[];}catch{return [];}});
});}
async function load(point){return OneNote.run(async ctx=>{
 const {paragraph}=await resolve(ctx,point);
 if(point.type==='RichText'){
  if(paragraph.richText.text!==point.text)throw Error('公式源码已经变化，请重新载入。');
  if(!point.text.trim().startsWith('$$')||!point.text.trim().endsWith('$$'))throw Error('请先在独立段落输入 $$ LaTeX $$，再载入源码。');
  return {tex:F.tex(point.text),writable:true};
 }
 const data=F.fromDescription(paragraph.image.description);if(!data)throw Error('所选图片不是 NoteMark 公式。');
 const raw=paragraph.image.getBase64Image();await ctx.sync();
 if(typeof raw.value!=='string'||!raw.value.length)return {...data,writable:false,unavailable:true};
 return {...data,writable:await F.imageDigest(raw.value)===data.sha256};
});}
// After insertImageAsSibling, the host asynchronously replaces the temporary
// image. Wait with fresh reads; setting description before that replacement is lost.
async function inserted(point,original,png,guard=async()=>{}){return OneNote.run(async ctx=>{
 const state=await pageOutlines(ctx);
 if(state.book.id!==point.notebook||state.page.id!==point.page)throw Error('页面已切换；原内容保留。');
 const o=state.outlines.find(o=>o.id===point.outline),rows=o?.paragraphs.items;
 if(!rows||rows.filter(q=>point.ids.includes(q.id)).map(q=>q.id).join('|')!==point.ids.join('|'))throw Error('原段落已移动；原内容保留。');
 const p=rows.find(q=>q.id===point.paragraph),images=rows.filter(q=>!point.ids.includes(q.id)&&q.type==='Image');
 if(!p||p.type!==point.type)throw Error('公式目标已变化，原内容保留。');
 if(!images.length&&rows.length===point.ids.length)return null;
 if(images.length!==1)throw Error('不能唯一定位新公式图片；原内容保留。');
 const candidate=images[0],start=rows.indexOf(candidate),end=rows.indexOf(p);
 const extras=rows.filter(q=>!point.ids.includes(q.id)&&q!==candidate);
 if(start>=end||extras.some(q=>q.type!=='RichText'||rows.indexOf(q)<=start||rows.indexOf(q)>=end))throw Error('新公式周围结构发生变化；原内容保留。');
 p.paragraphs.load('items/id');
 if(point.type==='RichText')p.richText.load('text');else p.image.load('description');
 for(const q of extras){q.richText.load('text');q.paragraphs.load('items/id');}
 candidate.image.load('id');const binary=candidate.image.getBase64Image();await ctx.sync();
 if(p.paragraphs.items.length||extras.some(q=>q.richText.text.trim()||q.paragraphs.items.length)||point.type==='RichText'&&p.richText.text!==point.text||point.type==='Image'&&p.image.description!==F.description(original.tex,original.sha256))throw Error('原内容或新增空行已被编辑；保留两份内容。');
 if(typeof binary.value!=='string'||!binary.value.length)return null;
 const digest=await F.imageDigest(binary.value);
 if(digest!==png.expectedSha256)throw Error('新图片与本次公式预览不一致；原内容保留，未标记其他图片。');
 const saved=F.description(png.tex,digest);
 await guard();candidate.image.description=saved;await ctx.sync();
 return {paragraph:candidate.id,image:candidate.image.id,ids:rows.map(q=>q.id),extras:extras.map(q=>q.id),description:saved};
});}
async function replace(point,png,guard=async()=>{}){
 const pending=readPending();
 if(pending?.point)throw Error('还有上次的公式插入待核对。请先点“完成上次尚未就绪的公式插入”，避免重复插图。');
 const original=await load(point);
 if(!original.writable)throw Error('公式图片已被编辑，不能用保存的源码覆盖；可以复制源码另建公式。');
 if(typeof png.base64!=='string'||png.base64.length>4000000||![png.width,png.height].every(n=>Number.isFinite(n)&&n>0&&n<=1000))throw Error('公式图片或尺寸无效。');
 const expectedSha256=await F.imageDigest(png.base64);
 F.description(png.tex,expectedSha256);
 png={...png,expectedSha256};
 let wrote=false;
 try{
  await OneNote.run(async ctx=>{
   const {paragraph:p}=await resolve(ctx,point);
   if(point.type==='RichText'&&p.richText.text!==point.text)throw Error('源码已变化，取消替换。');
   if(point.type==='Image'){
    const current=F.fromDescription(p.image.description),binary=p.image.getBase64Image();await ctx.sync();
    if(!current||current.tex!==original.tex||current.sha256!==original.sha256||await F.imageDigest(binary.value)!==original.sha256)throw Error('公式在预览期间已被编辑，未替换。');
   }
   await guard();
   if(readPending()?.point)throw Error('已有公式插入待核对，已取消此次插图。');
   localStorage.setItem('notemark.formula.pending.v1',JSON.stringify({tex:png.tex,expectedSha256,previous:original.tex,point,at:Date.now()}));
   // Office image layout uses points; the PNG preview dimensions use CSS pixels.
   wrote=true;p.insertImageAsSibling('Before',png.base64,png.width*.75,png.height*.75);await ctx.sync();
  });
  const saved=await waitForImage(point,original,png,guard);
  if(!saved)throw Error('公式图片尚未就绪；原文保留，未重复插入。');
  return await finish(point,original,png,saved,guard);
 }catch(error){error.wrote=wrote;throw error;}
}
async function waitForImage(point,original,png,guard,timeout=25000){
 const deadline=Date.now()+timeout;
 const attempts=Math.ceil(timeout/200);
 for(let i=0;i<attempts&&Date.now()<deadline;i++){
  if(i)await new Promise(resolve=>setTimeout(resolve,200));
  await guard();
  const saved=await inserted(point,original,png,guard);
  if(saved)return saved;
 }
 return null;
}
async function finish(point,original,png,saved,guard=async()=>{}){
 await OneNote.run(async ctx=>{
   const state=await pageOutlines(ctx);if(state.book.id!==point.notebook||state.page.id!==point.page)throw Error('页面已切换；原内容保留。');
   const o=state.outlines.find(o=>o.id===point.outline),rows=o?.paragraphs.items;
   if(!rows||rows.map(q=>q.id).join('|')!==saved.ids.join('|'))throw Error('公式周围内容发生变化；保留两份内容。');
   const p=rows.find(q=>q.id===point.paragraph),q=rows.find(q=>q.id===saved.paragraph);
   if(!p||p.type!==point.type||q?.type!=='Image')throw Error('公式目标已变化，未删除原文。');
   q.image.load('id,description');const newBinary=q.image.getBase64Image();p.paragraphs.load('items/id');
   const oldBinary=point.type==='Image'?p.image.getBase64Image():null;
   if(point.type==='RichText')p.richText.load('text');else p.image.load('description');
   const blanks=point.type==='Image'?rows.filter(x=>saved.extras.includes(x.id)):[];
   for(const blank of blanks){blank.richText.load('text');blank.paragraphs.load('items/id');}
   await ctx.sync();
   const metadata=F.fromDescription(q.image.description);
   if(q.image.description!==saved.description||!metadata||await F.imageDigest(newBinary.value)!==metadata.sha256)throw Error('新公式源码或图片未通过独立核对，原内容保留。');
   if(p.paragraphs.items.length||point.type==='RichText'&&p.richText.text!==point.text||point.type==='Image'&&(p.image.description!==F.description(original.tex,original.sha256)||await F.imageDigest(oldBinary.value)!==original.sha256))throw Error('原内容在写入期间已被编辑，两份内容均保留。');
   if(blanks.some(x=>x.richText.text.trim()||x.paragraphs.items.length))throw Error('新增空段落已被编辑，停止清理。');
   await guard();
   for(const blank of blanks)blank.delete();
   p.delete();await ctx.sync();
  });

 try{localStorage.removeItem('notemark.formula.pending.v1');}catch{}
 return {image:saved.image,tex:png.tex,description:saved.description};
}
function readPending(){
 try{return JSON.parse(localStorage.getItem('notemark.formula.pending.v1')||'null');}
 catch{throw Error('无法读取待完成的公式记录。');}
}
async function resumePending(guard=async()=>{}){
 const pending=readPending();
 if(!pending?.point||typeof pending.tex!=='string')throw Error('没有待完成的公式插入。');
 if(!/^[a-f0-9]{64}$/.test(pending.expectedSha256||''))throw Error('旧记录缺少公式图片指纹；保留原文，请重新载入源码，不能猜测图片归属。');
 const point=pending.point,original={tex:pending.previous,sha256:point.sha256},png={tex:F.tex(pending.tex),expectedSha256:pending.expectedSha256};
 // This only locates and finalizes the single existing insertion. Never insert
 // another image, even if the previous write timed out or the page was refreshed.
 const saved=await waitForImage(point,original,png,guard,8000);
 if(!saved){
  // After the host undo, the original IDs, order and contents must be back.
  // A surviving placeholder keeps the record so Apply cannot insert a duplicate.
  const restored=await load(point).catch(()=>null);
  if(restored?.writable&&restored.tex===pending.previous){
   await guard();
   if(localStorage.getItem('notemark.formula.pending.v1')!==JSON.stringify(pending))throw Error('待完成的公式记录已变化，请重新核对。');
   localStorage.removeItem('notemark.formula.pending.v1');
   return {undone:true};
  }
  throw Error('上次图片仍未就绪，原内容保留。若一直卡住，可在 OneNote 撤销插图后再点此按钮核对。');
 }
 try{return await finish(point,original,png,saved,guard);}catch(e){e.wrote=true;throw e;}
}
root.NoteMarkFormulaOffice={scan,load,replace,resumePending};
})(typeof window!=='undefined'?window:globalThis);
