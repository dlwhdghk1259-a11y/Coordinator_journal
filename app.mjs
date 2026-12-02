import {convertJournal} from './convert.mjs?v=20261203-pdf';
import {participantNames,HEADERS,ALLOWED,ext,escapeXML,parseJournalText,hwpText,excelRecords,identifyFile,review,finalData,clipboardValues,xlsxBodyXML} from './core.mjs?v=20261203-row';
import * as pdfjs from './vendor/pdfjs/pdf.mjs';
pdfjs.GlobalWorkerOptions.workerSrc=new URL('./vendor/pdfjs/pdf.worker.mjs',import.meta.url).href;
const $=id=>document.getElementById(id);
const freshMonth=()=>{const d=new Date();d.setDate(1);d.setMonth(d.getMonth()-1);return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;};
let saved={};try{saved=JSON.parse(localStorage.getItem('mentoring-coordinator-v1')||'{}');}catch{}
let mentors=Array.isArray(saved.mentors)?[...new Set(saved.mentors.filter(n=>typeof n==='string'&&n.trim()))]:[];
let files=[],step=0,busy=false,report=null,output=null,outputError='',pendingWarnings=[];
$('coordinator').value=typeof saved.coordinator==='string'?saved.coordinator:'';
$('month').value=/^\d{4}-\d{2}$/.test(saved.month??'')?saved.month:freshMonth();
const participants=()=>participantNames(mentors,$('coordinator').value);
function persist(){try{localStorage.setItem('mentoring-coordinator-v1',JSON.stringify({mentors,coordinator:$('coordinator').value,month:$('month').value}));notice('saved-settings','이 브라우저에 자동 저장되었습니다. 다음에 열면 코디 이름과 멘토 목록을 불러옵니다.');}catch{notice('saved-settings','브라우저 저장을 사용할 수 없습니다. 다음 접속에는 다시 입력해야 합니다.',true);}}
function node(tag,text,cls){const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;}
function notice(id,text,error=false){$(id).textContent=text;$(id).classList.toggle('error',error);}
function setBusy(value){busy=value;document.body.classList.toggle('busy',value);$('next').disabled=value||!participants().length;$('back').disabled=value;$('choose-files').disabled=value;$('mentor-form').querySelector('button').disabled=value;$('mentor-input').disabled=value;for(const id of ['pdf-download','excel-download','copy-fees'])$(id).disabled=value;for(const b of document.querySelectorAll('.file-row button,.file-row select'))b.disabled=value;}
function renderMentors(){const grid=$('mentor-grid');grid.replaceChildren();if(!participants().length)grid.append(node('p','이름을 입력해 담당 멘토를 추가하세요.','empty'));
  for(const name of participants()){const isCoordinator=name===$('coordinator').value.trim();const card=node('div',undefined,'mentor-card');card.append(node('span',name));if(isCoordinator){card.append(node('small','코디','coordinator-badge'));grid.append(card);continue;}const remove=node('button','×','remove');remove.type='button';remove.setAttribute('aria-label',`${name} 멘토 삭제`);remove.onclick=()=>{mentors=mentors.filter(n=>n!==name);persist();refreshInfo();renderMentors();renderFiles();};card.append(remove);grid.append(card);}
  $('mentor-count').textContent=`담당 멘토 ${mentors.filter(n=>n!==$('coordinator').value.trim()).length}명 · 코디 ${$('coordinator').value.trim()?1:0}명 자동 포함`;$('next').disabled=!participants().length||busy;
}
$('mentor-form').onsubmit=e=>{e.preventDefault();const input=$('mentor-input');const names=input.value.split(/[,，\s]+/).map(n=>n.trim()).filter(Boolean);if(!names.length){notice('mentor-error','멘토 이름을 입력하세요.');return;}
  const duplicates=names.filter(n=>mentors.includes(n));mentors=[...new Set([...mentors,...names])];persist();refreshInfo();renderMentors();renderFiles();input.value='';notice('mentor-error',duplicates.length?`이미 등록된 이름: ${[...new Set(duplicates)].join(', ')}`:'');input.focus();};
$('coordinator').addEventListener('input',()=>{persist();refreshInfo();renderMentors();renderFiles();});$('month').addEventListener('change',persist);
function refreshInfo(){for(const f of files)f.info=identifyFile(f.file.name,participants(),(f.records||[]).map(r=>r.date),f.override||'');}
function renderFiles(){const list=$('file-list');list.replaceChildren();if(!files.length)list.append(node('p','아직 넣은 파일이 없습니다.','empty'));
  for(const f of files){const row=node('div',undefined,'file-row');const meta=node('div',undefined,'file-meta');const title=node('span',f.info.canonical,'file-name');title.title=`원본: ${f.file.name}`;meta.append(title);
    const problems=[...f.info.issues,...(f.error?[f.error]:[])];const status=problems.length?problems.join(' · '):`${f.info.kind==='excel'?'엑셀':'한글·PDF'} · ${f.records.length}건${f.info.canonical!==f.file.name?' · 이름 정리됨':''}`;
    meta.append(node('span',status,'file-tag'+(problems.length?' problem':'')));row.append(meta);
    if(!f.info.person){const select=node('select',undefined,'file-assign');select.setAttribute('aria-label',`${f.file.name} 담당 멘토`);const option=node('option','멘토 선택');option.value='';select.append(option);for(const person of participants()){const o=node('option',person);o.value=person;select.append(o);}select.onchange=()=>{f.override=select.value;refreshInfo();renderFiles();};row.append(select);}
    const remove=node('button','×','remove');remove.setAttribute('aria-label',`${f.file.name} 파일 빼기`);remove.onclick=()=>{files=files.filter(item=>item!==f);renderFiles();};row.append(remove);list.append(row);
  }$('file-count').textContent=`한글·PDF ${files.filter(f=>f.info.kind==='journal').length}개    엑셀 ${files.filter(f=>f.info.kind==='excel').length}개`;
}
function xml(text){const d=new DOMParser().parseFromString(text,'application/xml');if(d.getElementsByTagName('parsererror').length)throw Error('문서 XML을 읽지 못했습니다.');return d;}
const elements=(doc,name)=>[...doc.getElementsByTagNameNS('*',name)];
async function journalText(file,bytes){
  if(ext(file.name)==='hwp')return hwpText(bytes,globalThis.CFB,globalThis.pako);
  if(ext(file.name)==='hwpx'){
    const zip=await JSZip.loadAsync(bytes);const sections=Object.keys(zip.files).filter(n=>/^Contents\/section\d+\.xml$/.test(n)).sort((a,b)=>+a.match(/\d+/)[0]- +b.match(/\d+/)[0]);
    if(!sections.length)throw Error('HWPX 본문을 찾지 못했습니다.');const parts=[];for(const section of sections){const doc=xml(await zip.file(section).async('string'));parts.push(elements(doc,'t').map(t=>t.textContent).join(' '));}return parts.join('\n');
  }
  const directory=new URL('./vendor/pdfjs/',import.meta.url);const task=pdfjs.getDocument({data:bytes.slice(),cMapUrl:new URL('cmaps/',directory).href,cMapPacked:true,standardFontDataUrl:new URL('standard_fonts/',directory).href,wasmUrl:new URL('wasm/',directory).href,isEvalSupported:false});
  let pdf;try{pdf=await task.promise;const parts=[];for(let i=1;i<=pdf.numPages;i++){const p=await pdf.getPage(i);const content=await p.getTextContent();parts.push(content.items.map(t=>`${t.str??''}${t.hasEOL?'\n':' '}`).join(''));p.cleanup();}const text=parts.join('\n');if(!text.trim())throw Error('텍스트가 없는 PDF입니다. 문자 인식(OCR) 후 넣어주세요.');return text;}finally{await task.destroy();}
}
async function addFiles(selected){if(busy)return;setBusy(true);const rejected=[];
  try{let count=0;for(const file of selected){if(!ALLOWED.includes(ext(file.name))){rejected.push(file.name);continue;}if(files.some(f=>f.file.name===file.name&&f.file.size===file.size&&f.file.lastModified===file.lastModified))continue;
      count++;notice('upload-status',`${file.name} 분석 중…`);const f={file,records:[],text:'',error:'',override:''};
      try{const bytes=new Uint8Array(await file.arrayBuffer());if(['xls','xlsx'].includes(ext(file.name)))f.records=excelRecords(bytes,globalThis.XLSX);else {f.text=await journalText(file,bytes);f.records=parseJournalText(f.text);}}
      catch(error){f.error=error.message||String(error);}
      f.info=identifyFile(file.name,participants(),f.records.map(r=>r.date));files.push(f);renderFiles();await new Promise(resolve=>setTimeout(resolve,0));
    }notice('upload-status',`${count}개 파일을 추가했습니다.${rejected.length?' 지원하지 않는 파일: '+rejected.join(', '):''}`,!!rejected.length);
  }catch(error){notice('upload-status',error.message,true);}finally{setBusy(false);}
}
$('choose-files').onclick=e=>{e.stopPropagation();$('files').click();};$('files').onchange=e=>{addFiles([...e.target.files]);e.target.value='';};
$('dropzone').onclick=()=>$('files').click();$('dropzone').onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();$('files').click();}};
for(const event of ['dragenter','dragover'])$('dropzone').addEventListener(event,e=>{e.preventDefault();$('dropzone').classList.add('dragging');});
for(const event of ['dragleave','drop'])$('dropzone').addEventListener(event,e=>{e.preventDefault();$('dropzone').classList.remove('dragging');if(event==='drop')addFiles([...e.dataTransfer.files]);});
// Dropping outside the target must not navigate away and discard the session.
window.addEventListener('dragover',e=>e.preventDefault());window.addEventListener('drop',e=>e.preventDefault());
function showDetails(issues,title='수정할 사항을 확인하세요'){$('detail-title').textContent=title;const body=$('detail-body');body.replaceChildren();const grouped=new Map();for(const issue of issues){if(!grouped.has(issue.person))grouped.set(issue.person,new Set());grouped.get(issue.person).add(issue.text);}
  for(const [person,notes] of grouped){body.append(node('h3',person));const ul=node('ul');for(const text of notes)ul.append(node('li',text));body.append(ul);}if(!issues.length)body.append(node('p','확인할 사항이 없습니다.'));$('detail-dialog').showModal();
}
$('detail-close').onclick=()=>$('detail-dialog').close();$('review-back').onclick=()=>$('warning-dialog').close();$('review-details').onclick=()=>showDetails(pendingWarnings);$('review-continue').onclick=()=>{$('warning-dialog').close();go(3);};
function renderReport(){refreshInfo();report=review(files,participants(),$('month').value);const rows=$('submission-rows');rows.replaceChildren();
  for(const r of report.status){const tr=node('tr');tr.append(node('td',r.person+(r.person===$('coordinator').value.trim()?' (코디)':'')));for(const value of [r.journal,r.excel])tr.append(node('td',value?'O':'X',value?'yes':'no'));rows.append(tr);}
  const panel=$('issue-categories');panel.replaceChildren();const categories=[...new Set(report.issues.map(i=>i.category))];
  for(const category of categories){const items=report.issues.filter(i=>i.category===category),people=[...new Set(items.map(i=>i.person))];const card=node('div',undefined,'category');card.append(node('h3',`${category} · ${people.length}명`));const group=node('div',undefined,'people');for(const person of people){const button=node('button',person,'person');button.onclick=()=>showDetails(items.filter(i=>i.person===person),category);group.append(button);}card.append(group);panel.append(card);}if(!categories.length)panel.append(node('p','확인할 특이사항이 없습니다.','muted'));
}
function prepareOutput(){try{output=finalData(files,participants(),$('coordinator').value.trim(),$('month').value);outputError='';}catch(error){output=null;outputError=error.message;}}
function renderFees(){const rows=$('fee-rows');rows.replaceChildren();for(const fee of output?.fees??[]){const tr=node('tr',undefined,fee.excluded.length?'needs-review':'');const name=node('td');if(fee.excluded.length){const openDetails=()=>showDetails(fee.excluded.map(text=>({person:fee.person,text})),'활동비 확인사항');tr.onclick=openDetails;const b=node('button',fee.person,'name-button');b.onclick=e=>{e.stopPropagation();openDetails();};name.append(b);}else name.textContent=fee.person;tr.append(name,node('td',`${fee.amount.toLocaleString('ko-KR')}원`),node('td',fee.excluded.length?'확인 필요':''));rows.append(tr);}notice('download-status',outputError,!!outputError);$('excel-download').disabled=!output;$('copy-fees').disabled=!output;}
function go(index){step=index;for(let i=0;i<4;i++){$(`step-${i}`).hidden=i!==index;const el=$('steps').children[i];el.classList.toggle('active',i===index);el.classList.toggle('done',i<index);if(i===index)el.setAttribute('aria-current','step');else el.removeAttribute('aria-current');}
  $('back').hidden=index===0;$('next').hidden=index===3;$('next').textContent=index===1?'제출 현황 보기':index===2?'최종 다운로드':'다음';
  if(index===1){refreshInfo();renderFiles();}if(index===2)renderReport();if(index===3)renderFees();window.scrollTo(0,0);
}
$('back').onclick=()=>{if(!busy)go(step-1);};$('next').onclick=()=>{if(busy)return;if(step===0){if(!$('coordinator').value.trim()){notice('mentor-error','코디 이름을 입력해주세요.');$('coordinator').focus();return;}if(!$('month').value){notice('mentor-error','제출 연월을 선택해주세요.');return;}if(!participants().length)return;persist();}
  if(step===2){prepareOutput();pendingWarnings=[...report.issues,...(output?.warnings??[])];if(outputError)pendingWarnings.push({person:'실적 파일 확인',text:outputError});if(pendingWarnings.length){$('warning-dialog').showModal();return;}}
  go(step+1);
};
function saveBlob(blob,name){const url=URL.createObjectURL(blob);const a=node('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);}
async function downloadPDF(){if(busy)return;try{const coordinator=$('coordinator').value.trim(),target=$('month').value;if(!coordinator)throw Error('코디 이름을 입력해주세요.');const selected=[];
    for(const person of participants()){const own=files.filter(f=>f.info.person===person&&f.info.kind==='journal');if(!own.length)continue;const pdfs=own.filter(f=>f.info.extension==='pdf');const sources=pdfs.length?pdfs:own;if(sources.length!==1)throw Error(`${person}: 최종 일지를 한 개만 남겨주세요.`);const f=sources[0];if(f.error||f.info.issues.length||f.records.some(r=>!r.date.startsWith(target+'-')))throw Error(`${person}: 일지 분석 오류·활동 월을 확인해주세요.`);selected.push(f);}
    if(!selected.length)throw Error('묶을 일지를 넣어주세요.');setBusy(true);notice('download-status','PDF 파일을 묶고 있습니다…');const zip=new JSZip();for(const f of selected){const data=f.info.extension==='pdf'?await f.file.arrayBuffer():await convertJournal(f.file,(page,total)=>notice('download-status',`${f.info.person} · PDF 변환 ${page}/${total}쪽…`));zip.file(`${f.info.person}(${$('month').value.slice(5).replace(/^0/,'')}월).pdf`,data);}const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE'});saveBlob(blob,`${coordinator}(${+target.slice(5)}월)_활동일지.zip`);notice('download-status',`PDF ${selected.length}개를 ZIP으로 저장했습니다.`);
  }catch(error){notice('download-status',error.message,true);}finally{setBusy(false);$('excel-download').disabled=!output;$('copy-fees').disabled=!output;}}
$('pdf-download').onclick=downloadPDF;
async function downloadExcel(){if(!output||busy)return;setBusy(true);try{notice('download-status','통합 실적 엑셀을 만들고 있습니다…');const response=await fetch(new URL('./assets/performance-template.xlsx',import.meta.url));if(!response.ok)throw Error('실적 양식을 불러오지 못했습니다.');const zip=await JSZip.loadAsync(await response.arrayBuffer());const path='xl/worksheets/sheet2.xml';const original=await zip.file(path).async('string');const first=original.match(/<(?:\w+:)?row\b[^>]*\br="1"[^>]*>[\s\S]*?<\/(?:\w+:)?row>/)?.[0];if(!first)throw Error('양식의 첫 행을 찾지 못했습니다.');
    const styleDoc=xml(await zip.file('xl/styles.xml').async('string'));const ns=styleDoc.documentElement.namespaceURI;let numFmts=elements(styleDoc,'numFmts')[0];if(!numFmts){numFmts=styleDoc.createElementNS(ns,'numFmts');numFmts.setAttribute('count','0');styleDoc.documentElement.insertBefore(numFmts,styleDoc.documentElement.firstChild);}const xfs=elements(styleDoc,'cellXfs')[0];const styleCache=new Map();let nextId=Math.max(163,...elements(styleDoc,'numFmt').map(n=>+n.getAttribute('numFmtId')))+1;
    const rows=output.rows.map(r=>r?{...r,cells:r.cells.map(c=>{if(c.t!=='n'||!c.z||c.z==='General')return c;if(!styleCache.has(c.z)){const nf=styleDoc.createElementNS(ns,'numFmt');nf.setAttribute('numFmtId',nextId);nf.setAttribute('formatCode',c.z);numFmts.append(nf);const xf=xfs.children[0].cloneNode(true);xf.setAttribute('numFmtId',nextId++);xf.setAttribute('applyNumberFormat','1');styleCache.set(c.z,xfs.children.length);xfs.append(xf);}return {...c,style:styleCache.get(c.z)};})}:null);
    let body=xlsxBodyXML(rows);rows.forEach((r,i)=>r?.cells.forEach((c,j)=>{if(c.style!==undefined){const ref=`${String.fromCharCode(65+j)}${i+2}`;body=body.replace(`<c r="${ref}"`, `<c r="${ref}" s="${c.style}"`);}}));numFmts.setAttribute('count',numFmts.children.length);xfs.setAttribute('count',xfs.children.length);
    zip.file('xl/styles.xml',new XMLSerializer().serializeToString(styleDoc));zip.file(path,original.replace(/<sheetData>[\s\S]*?<\/sheetData>/,`<sheetData>${first}${body}</sheetData>`).replace(/<dimension\b[^>]*\/>/,`<dimension ref="A1:J${rows.length+1}"/>`));const blob=await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',compression:'DEFLATE'});saveBlob(blob,`${$('coordinator').value.trim()}(${+$('month').value.slice(5)}월)_실적파일.xlsx`);notice('download-status','통합 실적 엑셀을 저장했습니다. 양식의 첫 행과 업로드한 값을 유지했습니다.');
  }catch(error){notice('download-status',error.message,true);}finally{setBusy(false);$('excel-download').disabled=!output;$('copy-fees').disabled=!output;}}
$('excel-download').onclick=downloadExcel;
$('copy-fees').onclick=async()=>{if(!output)return;const values=clipboardValues(output.fees);try{if(navigator.clipboard?.write&&window.ClipboardItem){await navigator.clipboard.write([new ClipboardItem({'text/plain':new Blob([values.text],{type:'text/plain'}),'text/html':new Blob([values.html],{type:'text/html'})})]);}else{let copied=false;const handler=e=>{e.clipboardData.setData('text/plain',values.text);e.clipboardData.setData('text/html',values.html);e.preventDefault();copied=true;};document.addEventListener('copy',handler);try{document.execCommand('copy');}finally{document.removeEventListener('copy',handler);}if(!copied)throw Error('클립보드에 접근하지 못했습니다. 브라우저의 복사 권한을 확인해주세요.');}notice('download-status','금액 숫자만 복사했습니다. 엑셀에서 Ctrl+V로 붙여넣으세요.');}catch(error){notice('download-status',error.message,true);}};
window.addEventListener('beforeunload',e=>{if(busy){e.preventDefault();e.returnValue='';}});
notice('saved-settings','코디 이름과 멘토 목록은 이 브라우저에 자동 저장됩니다. 브라우저 데이터를 삭제하거나 다른 기기·브라우저를 쓰면 다시 입력해야 합니다.');
renderMentors();renderFiles();go(0);
