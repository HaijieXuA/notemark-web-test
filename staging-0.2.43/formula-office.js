(function(root){
'use strict';
const F=root.NoteMarkFormula;
const legacyPending='notemark.formula.pending.v1';
const pendingKey=point=>'notemark.formula.pending.v2:'+JSON.stringify([point.notebook,point.page,point.outline]);
const sameOutline=(a,b)=>a?.notebook===b.notebook&&a.page===b.page&&a.outline===b.outline;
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
 return rows.flatMap(({p,o})=>{try{const description=p.image.description,data=F.fromDescription(description);return data?[{...data,description,notebook:book.id,page:page.id,outline:o.id,paragraph:p.id,type:'Image',ids:o.paragraphs.items.map(x=>x.id)}]:[];}catch{return [];}});
});}
async function load(point){return OneNote.run(async ctx=>{
 const {paragraph}=await resolve(ctx,point);
 if(point.type==='RichText'){
  if(paragraph.richText.text!==point.text)throw Error('公式源码已经变化，请重新载入。');
  if(!point.text.trim().startsWith('$$')||!point.text.trim().endsWith('$$'))throw Error('请先在独立段落输入 $$ LaTeX $$，再载入源码。');
  return {tex:F.tex(point.text),source:point.text,writable:true};
 }
 const description=paragraph.image.description,data=F.fromDescription(description);
 if(!data||point.description&&point.description!==description)throw Error('所选公式图片已变化。');
 const raw=paragraph.image.getBase64Image();await ctx.sync();
 if(typeof raw.value!=='string'||!raw.value.length)return {...data,description,writable:false,unavailable:true};
 return {...data,description,writable:await F.imageDigest(raw.value)===data.sha256};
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
 if(start>=end||end-start!==extras.length+1||extras.some(q=>q.type!=='RichText'||rows.indexOf(q)<=start||rows.indexOf(q)>=end))throw Error('新公式周围结构发生变化；原内容保留。');
 p.paragraphs.load('items/id');
 if(point.type==='RichText')p.richText.load('text');else p.image.load('description');
 for(const q of extras){q.richText.load('text');q.paragraphs.load('items/id');}
 candidate.image.load('id');const binary=candidate.image.getBase64Image();await ctx.sync();
 if(p.paragraphs.items.length||extras.some(q=>q.richText.text.trim()||q.paragraphs.items.length)||point.type==='RichText'&&p.richText.text!==point.text||point.type==='Image'&&p.image.description!==original.description)throw Error('原内容或新增空行已被编辑；保留两份内容。');
 if(typeof binary.value!=='string'||!binary.value.length)return null;
 const digest=await F.imageDigest(binary.value);
 if(digest!==png.expectedSha256){
  const pixels=png.expectedPixels&&await F.pixelDigest(binary.value).catch(()=>null);
  if(!pixels||pixels!==png.expectedPixels)throw Error('新图片与本次公式预览不一致；原内容保留，未标记其他图片。');
 }
 const saved=F.description(png.tex,digest,png.source,png.id);
 await guard();candidate.image.description=saved;await ctx.sync();
 return {paragraph:candidate.id,image:candidate.image.id,ids:rows.map(q=>q.id),extras:extras.map(q=>q.id),description:saved};
});}
async function replace(point,png,guard=async()=>{}){
 const pending=readPending(point);
 if(pending?.point)throw Error('还有上次的公式插入待核对。请先点“完成上次尚未就绪的公式插入”，避免重复插图。');
 const original=await load(point);
 if(!original.writable)throw Error('公式图片已被编辑，不能用保存的源码覆盖；可以复制源码另建公式。');
 const tex=F.tex(png.tex);
 if(!/[\r\n]/.test(tex)){
  const originalSource=original.tex===tex&&original.source;
  const source=originalSource&&!/[\r\n]/.test(originalSource)?originalSource:'$$ '+tex+' $$';
  png={...png,tex,source,id:crypto.randomUUID()};
 }
 if(typeof png.base64!=='string'||png.base64.length>4000000||![png.width,png.height].every(n=>Number.isFinite(n)&&n>0&&n<=1000))throw Error('公式图片或尺寸无效。');
 const expectedSha256=await F.imageDigest(png.base64);
 const expectedPixels=await F.pixelDigest(png.base64).catch(()=>null);
 F.description(png.tex,expectedSha256,png.source,png.id);
 png={...png,expectedSha256,expectedPixels};
 let wrote=false;
 try{
  await OneNote.run(async ctx=>{
   const {paragraph:p}=await resolve(ctx,point);
   if(point.type==='RichText'&&p.richText.text!==point.text)throw Error('源码已变化，取消替换。');
   if(point.type==='Image'){
    const current=F.fromDescription(p.image.description),binary=p.image.getBase64Image();await ctx.sync();
    if(!current||p.image.description!==original.description||await F.imageDigest(binary.value)!==original.sha256)throw Error('公式已被编辑，未替换。');
   }
   await guard();
   if(readPending(point)?.point)throw Error('当前笔记块已有公式插入待核对，已取消此次插图。');
   localStorage.setItem(pendingKey(point),JSON.stringify({tex:png.tex,source:png.source,id:png.id,expectedSha256,expectedPixels,previous:original.tex,previousDescription:original.description,point,at:Date.now()}));
   // Office image layout uses points; the PNG preview dimensions use CSS pixels.
   wrote=true;p.insertImageAsSibling('Before',png.base64,png.width*.75,png.height*.75);await ctx.sync();
  });
  const saved=await waitForImage(point,original,png,guard);
  if(!saved)throw Error('公式图片尚未就绪；原文保留，未重复插入。');
  return await finish(point,original,png,saved,guard,pendingKey(point));
 }catch(error){error.wrote=wrote;throw error;}
}
async function waitForImage(point,original,png,guard,timeout=25000){
 const deadline=Date.now()+timeout;
 const attempts=Math.ceil(timeout/500);
 for(let i=0;i<attempts&&Date.now()<deadline;i++){
  if(i)await new Promise(resolve=>setTimeout(resolve,500));
  await guard();
  const saved=await inserted(point,original,png,guard);
  if(saved)return saved;
 }
 return null;
}
async function finish(point,original,png,saved,guard,key){
 const finalPoint={...point,type:'Image',paragraph:saved.paragraph,
  ids:saved.ids.filter(id=>id!==point.paragraph&&!saved.extras.includes(id))};
 const final={point:finalPoint,image:saved.image,description:saved.description};
 await OneNote.run(async ctx=>{
   const state=await pageOutlines(ctx);if(state.book.id!==point.notebook||state.page.id!==point.page)throw Error('页面已切换；原内容保留。');
   const o=state.outlines.find(o=>o.id===point.outline),rows=o?.paragraphs.items;
   if(!rows||rows.map(q=>q.id).join('|')!==saved.ids.join('|'))throw Error('公式周围内容发生变化；保留两份内容。');
   const p=rows.find(q=>q.id===point.paragraph),q=rows.find(q=>q.id===saved.paragraph);
   if(!p||p.type!==point.type||q?.type!=='Image')throw Error('公式目标已变化，未删除原文。');
   q.image.load('id,description');const newBinary=q.image.getBase64Image();p.paragraphs.load('items/id');
   const oldBinary=point.type==='Image'?p.image.getBase64Image():null;
   if(point.type==='RichText')p.richText.load('text');else p.image.load('description');
   const blanks=rows.filter(x=>x.type==='RichText'&&saved.extras.includes(x.id));
   for(const blank of blanks){blank.richText.load('text');blank.paragraphs.load('items/id');}
   await ctx.sync();
   const metadata=F.fromDescription(q.image.description);
   if(q.image.description!==saved.description||!metadata||await F.imageDigest(newBinary.value)!==metadata.sha256)throw Error('新公式源码或图片未通过独立核对，原内容保留。');
   if(p.paragraphs.items.length||point.type==='RichText'&&p.richText.text!==point.text||point.type==='Image'&&(p.image.description!==original.description||await F.imageDigest(oldBinary.value)!==original.sha256))throw Error('原内容在写入期间已被编辑，两份内容均保留。');
   if(blanks.some(x=>x.richText.text.trim()||x.paragraphs.items.length))throw Error('新增空段落已被编辑，停止清理。');
   await guard();
   const pending=JSON.parse(localStorage.getItem(key));
   if(!pending?.point)throw Error('公式待办记录已变化，原内容保留。');
   localStorage.setItem(key,JSON.stringify({...pending,final}));
   for(const blank of blanks)blank.delete();
   p.delete();await ctx.sync();
  });

 // Office may acknowledge the delete before the new document state is readable.
 // Keep the pending record until a fresh context sees the complete replacement.
 await verifyReplacement(final);
 try{localStorage.removeItem(key);}catch{}
 return {image:saved.image,tex:png.tex,description:saved.description};
}
async function verifyReplacement(final){
 await OneNote.run(async ctx=>{
  const {paragraph}=await resolve(ctx,final.point);
  if(paragraph.image.id!==final.image||paragraph.image.description!==final.description)
   throw Error('还未核对写入后的公式。请检查正文，避免重复操作。');
 });
}
function readPending(point){
 try{
  const key=pendingKey(point),current=JSON.parse(localStorage.getItem(key)||'null');
  if(current)return {...current,key};
  const legacy=JSON.parse(localStorage.getItem(legacyPending)||'null');
  return sameOutline(legacy?.point,point)?{...legacy,key:legacyPending}:null;
 }
 catch{throw Error('无法读取待完成的公式记录。');}
}
async function resumePending(guard=async()=>{}){
 const pointInView=await OneNote.run(async ctx=>{
  const app=ctx.application,book=app.getActiveNotebook(),page=app.getActivePage(),outline=app.getActiveOutline();
  book.load('id');page.load('id');outline.load('id');await ctx.sync();
  return {notebook:book.id,page:page.id,outline:outline.id};
 });
 const pending=readPending(pointInView);
 if(!pending?.point)throw Error('当前笔记块没有待核对的公式。请先点击公式旁的正文。');
 if(pending.restoring)return finishRestore(pending,guard);
 if(typeof pending.tex!=='string')throw Error('待完成的公式记录无效。');
 if(!/^[a-f0-9]{64}$/.test(pending.expectedSha256||''))throw Error('旧记录缺少公式图片指纹；保留原文，请重新载入源码，不能猜测图片归属。');
 const {point,key}=pending;
 const savedRecord=localStorage.getItem(key);
 if(pending.final&&sameOutline(pending.final.point,point)&&await verifyReplacement(pending.final).then(()=>true,()=>false)){
  await guard();
  if(localStorage.getItem(key)!==savedRecord)throw Error('待完成的公式记录已变化，请重新核对。');
  localStorage.removeItem(key);
  return {image:pending.final.image,tex:pending.tex,description:pending.final.description};
 }
 const original={tex:pending.previous,sha256:point.sha256,description:pending.previousDescription??(point.type==='Image'?F.description(pending.previous,point.sha256):undefined)};
 const png={tex:F.tex(pending.tex),source:pending.source,id:pending.id,expectedSha256:pending.expectedSha256,expectedPixels:pending.expectedPixels};
 // This only locates and finalizes the single existing insertion. Never insert
 // another image, even if the previous write timed out or the page was refreshed.
 const saved=await waitForImage(point,original,png,guard,8000);
 if(!saved){
  // After the host undo, the original IDs, order and contents must be back.
  // A surviving placeholder keeps the record so Apply cannot insert a duplicate.
  const restored=await load(point).catch(()=>null);
  if(restored?.writable&&restored.tex===pending.previous){
   await guard();
   if(localStorage.getItem(key)!==savedRecord)throw Error('待完成的公式记录已变化，请重新核对。');
   localStorage.removeItem(key);
   return {undone:true};
  }
  throw Error('上次图片仍未就绪，原内容保留。若一直卡住，可在 OneNote 撤销插图后再点此按钮核对。');
 }
 try{return await finish(point,original,png,saved,guard,key);}catch(e){e.wrote=true;throw e;}
}
async function restore(description,guard){
 if(!F.fromDescription(description))throw Error('请先点击要还原的 NoteMark 公式。');
 const matches=(await scan()).filter(row=>row.description===description);
 if(matches.length!==1)throw Error('无法唯一定位该公式，未修改正文。');
 const point=matches[0],data=await load(point);
 if(!data.writable)throw Error('公式图片尚未加载或已经变化。可从侧栏读取源码。');
 const pending=readPending(point);
 if(pending?.restoring&&pending.point.paragraph===point.paragraph&&pending.point.description===description)return finishRestore(pending,guard);
 if(pending)throw Error('当前笔记块还有待核对的公式操作。请先在公式面板核对。');
 const source=data.source??'$$ '+data.tex+' $$';
 if(/[\r\n]/.test(source))throw Error('旧公式包含换行，请从侧栏复制 LaTeX 源码。');
 const escaped=source.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 let wrote=false;
 try{
  await OneNote.run(async ctx=>{
   const {paragraph}=await resolve(ctx,point);
   if(paragraph.image.description!==description)throw Error('公式图片已变化，未修改正文。');
   await guard();
   if(readPending(point))throw Error('当前笔记块另有公式操作，已取消。');
   localStorage.setItem(pendingKey(point),JSON.stringify({point,restoring:source}));
   wrote=true;paragraph.insertRichTextAsSibling('Before',escaped);await ctx.sync();
  });
  return await finishRestore(readPending(point),guard);
 }catch(error){error.wrote=wrote;throw error;}
}
async function finishRestore(pending,guard){
 const {point,restoring:source,key}=pending;
 const description=point.description,data=F.fromDescription(description);
 if(!data||source!==(data.source??'$$ '+data.tex+' $$'))throw Error('待恢复的源码无法核对，图片已保留。');
 const record=localStorage.getItem(key);
 function requireCurrentRecord(){
  if(localStorage.getItem(key)!==record)throw Error('待恢复的公式记录已变化，请重新核对。');
 }
 async function verifySource(id){
  const ids=point.ids.map(originalId=>originalId===point.paragraph?id:originalId);
  await load({...point,type:'RichText',text:source,ids,paragraph:id});
 }
 if(pending.restoredId){
  try{await verifySource(pending.restoredId);}
  catch{
   const original=await load(point).catch(()=>null);
   if(!original?.writable||original.description!==description){
    const error=Error('尚未确认公式图片已删除且源码完整，请检查原位置。');
    error.wrote=true;throw error;
   }
   await guard();requireCurrentRecord();localStorage.removeItem(key);
   return {undone:true};
  }
  await guard();requireCurrentRecord();localStorage.removeItem(key);
  return {text:source};
 }
 let verifiedId,receipt;
 try{
  await OneNote.run(async ctx=>{
   const {book,page,outlines}=await pageOutlines(ctx);
   if(book.id!==point.notebook||page.id!==point.page)throw Error('页面已变化，保留图片及源码。');
   const rows=outlines.find(o=>o.id===point.outline)?.paragraphs.items;
   const added=rows?.filter(p=>!point.ids.includes(p.id));
   if(added?.length!==1||added[0].type!=='RichText'||rows.filter(p=>p!==added[0]).some((p,i)=>p.id!==point.ids[i])||rows.length!==point.ids.length+1)throw Error('恢复的公式源码无法唯一定位，图片已保留。');
   const inserted=added[0],image=rows[rows.indexOf(inserted)+1];
   if(image?.id!==point.paragraph||image.type!=='Image')throw Error('公式位置已变化，图片已保留。');
   image.image.load('description');image.paragraphs.load('items/id');const binary=image.image.getBase64Image();
   inserted.richText.load('text');inserted.paragraphs.load('items/id');await ctx.sync();
   if(inserted.richText.text!==source||inserted.paragraphs.items.length||image.paragraphs.items.length||image.image.description!==description||await F.imageDigest(binary.value)!==data.sha256)throw Error('恢复的源码或图片未通过核对，图片已保留。');
   await guard();
   requireCurrentRecord();
   receipt=JSON.stringify({...JSON.parse(record),restoredId:inserted.id});
   localStorage.setItem(key,receipt);
   verifiedId=inserted.id;image.delete();await ctx.sync();
  });
  await verifySource(verifiedId);
  if(localStorage.getItem(key)===receipt)localStorage.removeItem(key);
  return {text:source};
 }catch(error){
  // Only allow a fresh attempt after the host has returned to the exact original
  // structure (e.g. after a failed write or undo). Never reinsert within this call.
  if(!verifiedId){
   const original=await load(point).catch(()=>null);
   if(original?.writable&&original.description===description&&localStorage.getItem(key)===record)localStorage.removeItem(key);
  }
  error.wrote=true;throw error;
 }
}
root.NoteMarkFormulaOffice={scan,load,replace,restore,resumePending};
})(typeof window!=='undefined'?window:globalThis);
