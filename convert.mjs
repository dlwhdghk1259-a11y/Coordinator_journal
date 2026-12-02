// Browser-local HWP/HWPX -> SVG -> high-resolution PDF. No document upload.
let runtime;
const base64=bytes=>{let text='';for(let i=0;i<bytes.length;i+=32768)text+=String.fromCharCode(...bytes.subarray(i,i+32768));return btoa(text);};
async function engine(){
  if(!runtime)runtime=(async()=>{
    const mod=await import('./vendor/rhwp/rhwp.js');
    const read=async path=>{const r=await fetch(new URL(path,import.meta.url));if(!r.ok)throw Error('PDF 변환 파일을 불러오지 못했습니다.');return new Uint8Array(await r.arrayBuffer());};
    const [wasm,regular,bold]=await Promise.all([read('./vendor/rhwp/rhwp_bg.wasm'),read('./vendor/fonts/NanumGothic-Regular.ttf'),read('./vendor/fonts/NanumGothic-Bold.ttf')]);
    await mod.default({module_or_path:wasm});
    return {mod,css:`@font-face{font-family:CoordinatorKorean;src:url(data:font/ttf;base64,${base64(regular)});font-weight:400}@font-face{font-family:CoordinatorKorean;src:url(data:font/ttf;base64,${base64(bold)});font-weight:700}text{font-family:CoordinatorKorean,sans-serif!important}`};
  })().catch(e=>{runtime=null;throw e;});return runtime;
}
export async function convertJournal(file,onProgress=()=>{}){
  const {mod,css}=await engine();const doc=new mod.HwpDocument(new Uint8Array(await file.arrayBuffer()));
  try{
    const count=doc.pageCount();if(!count||count>100)throw Error('PDF 변환 페이지 수를 확인해주세요.');
    const pdf=await globalThis.PDFLib.PDFDocument.create();
    for(let i=0;i<count;i++){
      onProgress(i+1,count);await new Promise(r=>setTimeout(r,0));
      const source=doc.renderPageSvg(i);const parsed=new DOMParser().parseFromString(source,'image/svg+xml');
      if(parsed.querySelector('parsererror'))throw Error('일지 페이지를 그리지 못했습니다.');
      const svg=parsed.documentElement;const view=(svg.getAttribute('viewBox')||'').split(/[ ,]+/).map(Number);
      const width=parseFloat(svg.getAttribute('width'))||view[2],height=parseFloat(svg.getAttribute('height'))||view[3];
      if(!(width>0&&height>0))throw Error('일지 페이지 크기를 읽지 못했습니다.');
      const style=parsed.createElementNS('http://www.w3.org/2000/svg','style');style.textContent=css;svg.prepend(style);
      const url=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(parsed)],{type:'image/svg+xml'}));
      const image=new Image();try{
        await new Promise((resolve,reject)=>{image.onload=resolve;image.onerror=()=>reject(Error('PDF 페이지 이미지 변환 실패'));image.src=url;});
        const scale=Math.min(3,5000/Math.max(width,height));const canvas=document.createElement('canvas');canvas.width=Math.ceil(width*scale);canvas.height=Math.ceil(height*scale);
        const ctx=canvas.getContext('2d');ctx.fillStyle='white';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(image,0,0,canvas.width,canvas.height);
        const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',.95));if(!blob)throw Error('PDF 페이지 저장 실패');
        const jpg=await pdf.embedJpg(await blob.arrayBuffer());const page=pdf.addPage([width*.75,height*.75]);page.drawImage(jpg,{x:0,y:0,width:width*.75,height:height*.75});canvas.width=canvas.height=1;
      }finally{URL.revokeObjectURL(url);}
    }
    return await pdf.save();
  }finally{doc.free();}
}
