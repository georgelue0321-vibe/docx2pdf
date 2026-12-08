'use strict';
// Encodes the rendered preview as an image-based PDF for direct download.
const LocalPDF=(()=>{
 const encoder=new TextEncoder();
 const bytes=s=>encoder.encode(s);
 const blobData=b=>new Promise((resolve,reject)=>{const r=new FileReader();r.onload=()=>resolve(r.result);r.onerror=reject;r.readAsDataURL(b)});
 async function inlinePage(page){
  const clone=page.cloneNode(true);
  const elements=[page,...page.querySelectorAll('*')],copies=[clone,...clone.querySelectorAll('*')];
  for(let i=0;i<elements.length;i++){
   const from=elements[i],to=copies[i],st=getComputedStyle(from);
   // Computed properties reproduce box geometry, fonts, paragraph and table layout.
   for(const name of st){const value=st.getPropertyValue(name);if(!value||name.startsWith('--')||name==='zoom'||name==='content'||name==='animation'||name==='transition')continue;to.style.setProperty(name,value)}
   to.removeAttribute('id');
   if(to.tagName.toLowerCase()==='img'){
    const source=from.currentSrc||from.src;
    if(source.startsWith('data:'))to.setAttribute('src',source);
    else if(source){const img=await fetch(source);if(!img.ok)throw Error('图片读取失败');to.setAttribute('src',await blobData(await img.blob()))}
   }
  }
  clone.style.setProperty('margin','0','important');clone.style.setProperty('box-shadow','none','important');
  clone.style.setProperty('zoom','1','important');clone.style.setProperty('width',page.offsetWidth+'px','important');
  clone.style.setProperty('height',page.offsetHeight+'px','important');
  clone.style.setProperty('overflow','visible','important');
  const wrapper=document.createElementNS('http://www.w3.org/1999/xhtml','div');
  wrapper.setAttribute('xmlns','http://www.w3.org/1999/xhtml');
  wrapper.style.cssText='margin:0;padding:0;background:white;';wrapper.append(clone);
  // CSS local font aliases are retained in the self-contained SVG.
  const fontStyle=document.createElementNS('http://www.w3.org/1999/xhtml','style');
  fontStyle.textContent=[...document.querySelectorAll('#docstyles style')].map(s=>s.textContent).join('\n');
  wrapper.prepend(fontStyle);
  return new XMLSerializer().serializeToString(wrapper);
 }
 async function imageFor(page){
  const w=Math.max(page.offsetWidth,page.scrollWidth);
  const h=Math.max(page.offsetHeight,page.scrollHeight);
  if(!w||!h)throw Error('页面尺寸不可用');
  const paperW=readSize(page.style.width)||w,paperH=readSize(page.style.minHeight)||h;
  const html=await inlinePage(page), svg='<svg xmlns="http://www.w3.org/2000/svg" width="'+w+'" height="'+h+'"><foreignObject width="100%" height="100%">'+html+'</foreignObject></svg>';
  const url=await blobData(new Blob([svg],{type:'image/svg+xml;charset=utf-8'}));
  const image=new Image();image.src=url;await image.decode();
  // 144–192 DPI, capped per page to keep large documents practical.
  const scale=Math.min(2,Math.sqrt(6500000/(w*h)));
  const canvas=document.createElement('canvas');canvas.width=Math.round(w*scale);canvas.height=Math.round(h*scale);
  const ctx=canvas.getContext('2d');ctx.fillStyle='white';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(image,0,0,canvas.width,canvas.height);
  const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',.94));if(!blob)throw Error('页面图像生成失败');
  return {width:canvas.width,height:canvas.height,pw:paperW*72/96,ph:paperH*72/96,data:new Uint8Array(await blob.arrayBuffer())};
 }
 function pdf(pages){
  // Minimal, standards-compliant PDF 1.4 with one JPEG image per page.
  const count=2+pages.length*3,parts=[],offsets=[0];let offset=0;
  const add=x=>{let b=typeof x==='string'?bytes(x):x;parts.push(b);offset+=b.byteLength};
  function obj(n,body){offsets[n]=offset;add(n+' 0 obj\n');for(const part of body)add(part);add('\nendobj\n')}
  add('%PDF-1.4\n%');add(new Uint8Array([0xe2,0xe3,0xcf,0xd3]));add('\n');
  obj(1,['<< /Type /Catalog /Pages 2 0 R >>']);
  obj(2,['<< /Type /Pages /Count '+pages.length+' /Kids ['+pages.map((_,i)=>(3+i*3)+' 0 R').join(' ')+'] >>']);
  for(let i=0;i<pages.length;i++){
   const p=pages[i],n=3+i*3,w=p.pw.toFixed(3),h=p.ph.toFixed(3);
   // A block that cannot be split across pages may exceed the paper. Keep the
   // original paper size and fit the complete image without distorting it.
   const fit=Math.min(p.pw/p.width,p.ph/p.height);
   const imageWidth=p.width*fit,imageHeight=p.height*fit;
   const x=(p.pw-imageWidth)/2,y=p.ph-imageHeight;
   const matrix=[imageWidth,0,0,imageHeight,x,y].map(value=>value.toFixed(3)).join(' ');
   const stream=bytes('q\n'+matrix+' cm\n/Im Do\nQ\n');
   obj(n,['<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+w+' '+h+'] /Resources << /XObject << /Im '+(n+1)+' 0 R >> >> /Contents '+(n+2)+' 0 R >>']);
   obj(n+1,['<< /Type /XObject /Subtype /Image /Width '+p.width+' /Height '+p.height+' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length '+p.data.byteLength+' >>\nstream\n',p.data,'\nendstream']);
   obj(n+2,['<< /Length '+stream.length+' >>\nstream\n',stream,'endstream']);
  }
  const xref=offset;add('xref\n0 '+(count+1)+'\n0000000000 65535 f \n');
  for(let i=1;i<=count;i++)add(String(offsets[i]).padStart(10,'0')+' 00000 n \n');
  add('trailer\n<< /Size '+(count+1)+' /Root 1 0 R >>\nstartxref\n'+xref+'\n%%EOF\n');
  return new Blob(parts,{type:'application/pdf'});
 }
 async function convert(pages,onProgress){let images=[];for(let i=0;i<pages.length;i++){onProgress?.(i+1,pages.length);images.push(await imageFor(pages[i]))}return pdf(images)}
 return {convert}
})();
