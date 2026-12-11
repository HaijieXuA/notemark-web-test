(() => {
 'use strict';
 const sample=String.raw`\hat{x}=\frac{x}{\sqrt{\frac{1}{n}\sum_{i=1}^{n}x_i^2+\epsilon}}`;
 Office.onReady(async info => {
  if(info.host!=='OneNote')return;
  const testPage=await OneNote.run(async context=>{
   const page=context.application.getActivePage();
   page.load('id,title');await context.sync();
   return page.title.trim()==='NoteMark Web Test'?page.id:null;
  }).catch(()=>null);
  if(!testPage)return;
  const section=document.getElementById('log').parentElement;
  const button=document.createElement('button');
  button.textContent='在空白测试段落对照 Image 写入';
  section.append(button);
  button.onclick=async()=>{
   button.disabled=true;
   const started=performance.now();
   try{
    const before=await snapshot('',false);
    if(before.page!==testPage||before.text||C.stripEnd(await read()))throw Error('请选择独立测试页中一个空白段落。');
    const picture=await NoteMarkFormula.png(sample);
    const target=await snapshot('',false);
    if(before.notebook!==target.notebook||before.page!==target.page||before.paragraph!==target.paragraph||target.text||C.stripEnd(await read()))throw Error('选定的测试空段已变化。');
    await new Promise((resolve,reject)=>Office.context.document.setSelectedDataAsync(picture.base64,{coercionType:Office.CoercionType.Image,imageWidth:picture.width*.75,imageHeight:picture.height*.75},result=>result.status===Office.AsyncResultStatus.Succeeded?resolve():reject(result.error)));
    report({probe:'Image',result:'接口返回，需观察正文是否显示图片',ms:Math.round(performance.now()-started)});
   }catch(error){report({probe:'Image',error:error.message,code:error.code});}
  };
 });
})();