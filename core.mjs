export const participantNames=(mentors,coordinator='')=>[...new Set([coordinator,...mentors].map(n=>String(n).trim()).filter(Boolean))];
export const HEADERS=['봉사자명','주민번호','1365포털 ID','봉사코드','활동내용','활동일자','시작시간','활동시간','수요처(자)ID','소속'];
export const ALLOWED=['hwp','hwpx','pdf','xls','xlsx'];
export const norm=s=>String(s??'').normalize('NFKC').replace(/[\s_()\[\].-]/g,'');
export const ext=name=>name.split('.').at(-1).toLowerCase();
export const escapeXML=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
const pad=n=>String(n).padStart(2,'0');
export function validDate(y,m,d){const a=new Date(Date.UTC(+y,+m-1,+d));if(a.getUTCFullYear()!=+y||a.getUTCMonth()+1!=+m||a.getUTCDate()!=+d)throw Error('활동 날짜가 유효하지 않습니다.');return `${y}-${pad(m)}-${pad(d)}`;}
export function activityDate(v){
  if(v instanceof Date)return validDate(v.getFullYear(),v.getMonth()+1,v.getDate());
  const s=String(v??'').trim().replace(/^'/,'');const m=s.match(/^(\d{4})(\d{2})(\d{2})(?:\.0)?$/)||s.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/);
  if(!m)throw Error(`활동일자를 확인하세요: ${s||'빈 값'}`);return validDate(...m.slice(1));
}
export function clock(v,duration=false){
  if(v instanceof Date){if(duration)throw Error('활동시간은 시간 길이로 입력해주세요.');return `${pad(v.getHours())}:${pad(v.getMinutes())}`;}
  let s=String(v??'').trim().replace(/^'/,'');
  if(!s)throw Error('활동 시간 값이 비어 있습니다.');
  if(typeof v==='number'&&v>0&&v<1){const n=Math.round(v*1440);s=`${pad(Math.floor(n/60))}${pad(n%60)}`;}
  let m=s.match(/^(\d{1,2})\s*:\s*(\d{2})$/);
  if(!m){s=s.replace(/\.0$/,'').padStart(4,'0');m=s.match(/^(\d{2})(\d{2})$/);}
  if(!m||+m[2]>59||(!duration&&+m[1]>23)||(duration&&+m[1]*60+ +m[2]<=0))throw Error('활동 시간 표기를 확인하세요.');
  return `${pad(+m[1])}:${pad(+m[2])}`;
}
const minutes=s=>+s.slice(0,2)*60+ +s.slice(3);
export function parseJournalText(original){
  const text=original.normalize('NFKC');
  const re=/(\d{4})\s*\.\s*(\d{1,2})\s*\.\s*(\d{1,2})\s*\.*\s*\(\s*(\d{1,2})\s*:\s*(\d{2})\s*[~\-–—〜]\s*(\d{1,2})\s*:\s*(\d{2})\s*\)/g;
  const matches=[...text.matchAll(re)];
  if(!matches.length)throw Error('활동 날짜·시간을 읽지 못했습니다. 스캔 PDF는 문자 인식(OCR) 후 넣어주세요.');
  return matches.map((m,i)=>({date:validDate(m[1],m[2],m[3]),start:clock(`${m[4]}:${m[5]}`),end:clock(`${m[6]}:${m[7]}`),content:text.slice(m.index+m[0].length,matches[i+1]?.index??text.length).trim()}));
}
export function hwpText(bytes,CFB,pako){
  const cfb=CFB.read(bytes,{type:'array'});const stream=path=>{const f=CFB.find(cfb,path);if(!f)throw Error('HWP 본문 스트림을 찾지 못했습니다.');return new Uint8Array(f.content);};
  const header=stream('FileHeader');if(header.length<40||!new TextDecoder().decode(header.slice(0,17)).startsWith('HWP Document File'))throw Error('HWP 5 문서가 아닙니다.');
  const flags=new DataView(header.buffer,header.byteOffset,header.byteLength).getUint32(36,true);
  if(flags&22)throw Error('암호·보안·배포용 HWP입니다. 일반 사본을 넣어주세요.');
  const paths=cfb.FullPaths.filter(s=>/BodyText\/Section\d+$/.test(s)).sort((a,b)=>+a.match(/\d+$/)[0]- +b.match(/\d+$/)[0]);
  const paragraphs=[];const decoder=new TextDecoder('utf-16le');
  for(const path of paths){let b=stream(path);if(flags&1)b=pako.inflateRaw(b);const view=new DataView(b.buffer,b.byteOffset,b.byteLength);let pos=0;
    while(pos<b.length){if(pos+4>b.length)throw Error('HWP 레코드 손상');const h=view.getUint32(pos,true);pos+=4;let length=h>>>20;if(length===4095){if(pos+4>b.length)throw Error('HWP 길이 오류');length=view.getUint32(pos,true);pos+=4;}if(pos+length>b.length)throw Error('HWP 본문 길이 오류');
      if((h&1023)===67){const p=b.subarray(pos,pos+length);const v=new DataView(p.buffer,p.byteOffset,p.byteLength);let parts=[],offset=0;
        while(offset+2<=p.length){const c=v.getUint16(offset,true);if((c>=1&&c<=9)||c===11||c===12||(c>=14&&c<=23)){parts.push(' ');offset+=16;}else if(c<32){parts.push(' ');offset+=2;}else{let end=offset+2;while(end+2<=p.length&&v.getUint16(end,true)>=32)end+=2;parts.push(decoder.decode(p.subarray(offset,end)));offset=end;}}
        paragraphs.push(parts.join(''));
      }pos+=length;
    }
  }if(!paragraphs.length)throw Error('HWP에서 본문을 읽지 못했습니다.');return paragraphs.join('\n');
}
export function excelRecords(bytes,XLSX){
  // Keep numeric cells raw: cell format is stored separately, and identifiers
  // originally stored as strings keep their leading zeroes and whitespace.
  const wb=XLSX.read(bytes,{type:'array',cellDates:false,cellNF:true});const records=[];
  for(const name of wb.SheetNames){const sheet=wb.Sheets[name];if(!sheet['!ref'])continue;
    const matrix=XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:true,defval:null});
    const headerIndex=matrix.findIndex(r=>HEADERS.every(h=>r.map(norm).includes(norm(h))));if(headerIndex<0)continue;
    const columns=HEADERS.map(h=>matrix[headerIndex].map(norm).indexOf(norm(h)));
    for(let r=headerIndex+1;r<matrix.length;r++){
      const cells=columns.map(c=>{const a=sheet[XLSX.utils.encode_cell({r,c})];return {v:a?.v??null,t:a?.t??'z',z:a?.z??null,formula:!!a?.f};});
      const values=cells.map(c=>c.v);if(values.every(v=>v===null||String(v).trim()===''))continue;
      if(/^[※＊*]/.test(String(values[0]??'').trim()))continue;
      if(!values[0]&&!values[5])continue;
      if(cells.some(c=>c.formula&&c.v===null))throw Error(`${r+1}행: 계산 결과가 없는 수식이 있습니다. 엑셀에서 저장 후 넣어주세요.`);
      let day;if(typeof values[5]==='number'&&values[5]<100000){const d=XLSX.SSF.parse_date_code(values[5],{date1904:!!wb.Workbook?.WBProps?.date1904});if(!d)throw Error(`${r+1}행: 활동일자 확인 필요`);day=validDate(d.y,d.m,d.d);}else day=activityDate(values[5]);
      const start=clock(values[6]);const duration=clock(values[7],true);const endMinutes=minutes(start)+minutes(duration);
      if(endMinutes>=1440)throw Error(`${r+1}행: 자정을 넘는 활동 시간을 확인해주세요.`);
      const person=String(values[0]??'').trim();if(!person)throw Error(`${r+1}행: 봉사자명이 없습니다.`);
      records.push({person,date:day,start,end:`${pad(Math.floor(endMinutes/60))}:${pad(endMinutes%60)}`,activity:String(values[4]??''),values,cells});
    }
  }if(!records.length)throw Error('실적 양식의 활동 기록을 찾지 못했습니다.');return records;
}
export function identifyFile(name,mentors,dates=[],override=''){
  const extension=ext(name),stem=name.normalize('NFKC').replace(/\.[^.]+$/,'');
  const candidates=mentors.filter(n=>norm(stem).includes(norm(n)));const person=(mentors.includes(override)?override:'')||(candidates.length===1?candidates[0]:'');
  const raw=[...stem.matchAll(/(?<!\d)(\d{1,2})\s*월/g)].map(m=>+m[1]);
  if(!raw.length)raw.push(...[...stem.matchAll(/[\[(]\s*(\d{1,2})\s*[\])]/g)].map(m=>+m[1]));
  if(!raw.length)raw.push(...[...stem.matchAll(/\d{4}[-._](\d{1,2})(?!\d)/g)].map(m=>+m[1]));
  const named=[...new Set(raw.filter(n=>n>=1&&n<=12))];const actual=[...new Set(dates.map(d=>+d.slice(5,7)))];
  let month=named.length===1?named[0]:actual.length===1?actual[0]:null;const issues=[];
  if(!person)issues.push('담당 멘토를 선택해주세요.');if(!month)issues.push('활동 월을 확인해주세요.');
  if(month&&actual.some(m=>m!==month))issues.push(`파일명 ${month}월 / 내용 ${actual.join('·')}월: 월 확인 필요`);
  return {person,month,kind:['xls','xlsx'].includes(extension)?'excel':'journal',extension,canonical:person&&month?`${person}(${month}월).${extension}`:name,issues};
}
export function review(files,mentors,target){
  const issues=[];const add=(person,category,text)=>issues.push({person:person||'파일 확인',category,text});
  const active=f=>f.date===target||f.date?.startsWith(target+'-');
  for(const f of files){for(const text of f.info.issues)add(f.info.person,'파일명 확인 필요',`${f.file.name}: ${text}`);if(f.error)add(f.info.person,'분석 오류',`${f.file.name}: ${f.error}`);if(f.info.month&&f.info.month!==+target.slice(5,7))add(f.info.person,'파일명 확인 필요',`${f.file.name}: 제출 월과 다릅니다.`);if(f.records?.some(r=>!active(r)))add(f.info.person,'활동 확인 필요',`${f.file.name}: 다른 연도·월의 활동이 포함돼 있습니다.`);}
  const status=mentors.map(person=>{
    const own=files.filter(f=>f.info.person===person);const journals=own.filter(f=>f.info.kind==='journal'),excels=own.filter(f=>f.info.kind==='excel');
    if(!journals.length)add(person,'미제출','한글·PDF 일지 미제출');if(!excels.length)add(person,'미제출','엑셀일지 미제출');
    for(const [label,list] of [['한글·PDF',journals],['엑셀',excels]])if(list.length>1)add(person,'중복 제출',`${label} 파일 ${list.length}개입니다. 최종본을 확인해주세요.`);
    if(journals.length===1&&excels.length===1&&!journals[0].error&&!excels[0].error){
      const h=journals[0].records.filter(active),e=excels[0].records.filter(active);const dates=[...new Set([...h,...e].map(r=>r.date))].sort();
      for(const day of dates){const a=h.filter(r=>r.date===day),b=e.filter(r=>r.date===day);
        if(a.length>1||b.length>1){add(person,'활동 확인 필요',`${day}: 같은 날짜의 활동이 여러 건입니다.`);continue;}
        if(!a.length||!b.length){add(person,'활동 확인 필요',`${day}: ${a.length?'엑셀':'일지'}에 활동 기록이 없습니다.`);continue;}
        if(a[0].start!==b[0].start||a[0].end!==b[0].end)add(person,'활동 확인 필요',`${day}: 시간 불일치 — 일지 ${a[0].start}~${a[0].end} / 엑셀 ${b[0].start}~${b[0].end}${minutes(a[0].start)<720&&minutes(b[0].start)>=720?' (일지의 오전·오후 확인 필요)':''}`);
        if(minutes(a[0].end)<=minutes(a[0].start))add(person,'활동 확인 필요',`${day}: 종료 시간이 시작 시간보다 이르거나 같습니다.`);
        if(b[0].activity.includes('체험')&&norm(a[0].content).includes('멘티집')&&/영어|수학|단어/.test(a[0].content))add(person,'활동 확인 필요',`${day}: 엑셀의 ‘${b[0].activity.trim()}’과 일지의 학습 내용을 확인해주세요.`);
      }
      if(journals[0].text?.includes('익월 멘티는'))add(person,'문장 검토','월간 평가의 ‘익월’ 표현을 확인해주세요.');
    }
    return {person,journal:!!journals.length,excel:!!excels.length};
  });return {status,issues};
}
export function finalData(files,mentors,coordinator,target){
  if(!coordinator.trim())throw Error('1단계에서 코디 이름을 입력해주세요.');if(/[<>:"/\\|?*]/.test(coordinator))throw Error('코디 이름에 파일명으로 사용할 수 없는 문자가 있습니다.');
  mentors=participantNames(mentors,coordinator);
  const groups=new Map(),seen=new Set(),warnings=[];
  for(const f of files.filter(f=>f.info.kind==='excel')){
    if(f.error)throw Error(`${f.file.name}: ${f.error}`);if(f.info.issues.length)throw Error(`${f.file.name}: 파일명 확인이 필요합니다.`);
    for(const r of f.records){if(!mentors.includes(r.person))throw Error(`${r.person}: 담당 멘토 목록에 없습니다.`);if(!r.date.startsWith(target+'-'))throw Error(`${f.file.name}: 대상 월과 다른 활동이 있습니다.`);
      const key=JSON.stringify(r.values);if(seen.has(key))throw Error(`${r.person} ${r.date}: 동일 실적이 중복됐습니다.`);seen.add(key);
      if(!groups.has(r.person))groups.set(r.person,[]);groups.get(r.person).push(r);
    }
  }if(!groups.size)throw Error('활동비와 실적을 확인하려면 엑셀일지를 넣어주세요.');
  const order=[...groups.keys()].sort((a,b)=>a===coordinator?-1:b===coordinator?1:a.localeCompare(b,'ko'));
  const rows=[],fees=[];
  if(!groups.has(coordinator))warnings.push({person:coordinator,category:'실적 확인',text:'코디 본인의 실적이 업로드되지 않아 통합 파일에 포함되지 않습니다.'});
  for(const person of order){if(rows.length)rows.push(null);const records=groups.get(person);rows.push(...records);let accepted=0;const excluded=[];
    for(const r of records){if(['멘토링 활동','멘토링활동'].includes(r.activity.trim()))accepted++;else {const text=`${+r.date.slice(5,7)}월 ${+r.date.slice(8,10)}일 ‘${r.activity.trim()||'활동내용 없음'}’ 활동은 활동비 미포함 · 추가 확인 필요`;excluded.push(text);warnings.push({person,category:'활동비 확인 필요',text});}}
    fees.push({person,amount:accepted*14000,excluded});
  }return {rows,fees,warnings};
}
export function clipboardValues(fees){const amounts=fees.map(r=>r.amount);return {text:amounts.join('\n'),html:'<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body><!--StartFragment--><table>'+amounts.map(n=>`<tr><td align="center" x:num="${n}" style="text-align:center;vertical-align:middle;mso-number-format:0">${n}</td></tr>`).join('')+'</table><!--EndFragment--></body></html>'};}
export function xlsxBodyXML(rows){
  return rows.map((record,i)=>{const number=i+2;if(!record)return `<row r="${number}"/>`;
    const cells=record.cells.map((c,j)=>{const ref=`${String.fromCharCode(65+j)}${number}`;if(c.v===null)return `<c r="${ref}"/>`;if(c.t==='n'&&typeof c.v==='number')return `<c r="${ref}" t="n"><v>${c.v}</v></c>`;if(c.t==='b')return `<c r="${ref}" t="b"><v>${c.v?1:0}</v></c>`;return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXML(c.v)}</t></is></c>`;}).join('');return `<row r="${number}" ht="20.1" customHeight="1">${cells}</row>`;
  }).join('');
}
