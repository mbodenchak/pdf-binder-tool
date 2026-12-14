// Compare numbered index rows to the actual current content order, not to a
// proposed fuzzy assignment. No workbook or browser dependencies are needed.
import {normalizeEmailMetadata} from './email-metadata.js';
import {isCalendarYear} from './manifest-engine.js';
const text = value => String(value ?? '').trim();
export function descriptionKey(value) {
  return text(value).normalize('NFKC').toLowerCase()
    .replace(/[\u2010-\u2015\u2212]/g, '-').replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201c\u201d]/g, '"').replace(/\s+/g, ' ')
    .replace(/\s*([/:,;()\[\]-])\s*/g, '$1');
}
export function indexDateKey(value) {
  const s = text(value).replace(/[\u2010-\u2015\u2212]/g, '-');
  if (/^\[?undated\]?$/i.test(s)) return 'undated';
  if (isCalendarYear(s)) return `year:${s}`;
  let m, y, mo, d;
  if ((m=s.match(/^(\d{1,2})\s*\/\s*(\d{1,2})\s*\/\s*(\d{2}|\d{4})$/))) {
    [mo,d,y]=m.slice(1).map(Number); if(y<100)y+=2000;
  } else if ((m=s.match(/^(\d{4})[-.](\d{1,2})[-.](\d{1,2})$/))) {
    [y,mo,d]=m.slice(1).map(Number);
  } else if ((m=s.match(/^(\d{1,2})\s*\/\s*(\d{4})$/))) {
    [mo,y]=m.slice(1).map(Number); return mo>=1&&mo<=12?`month:${y}-${mo}`:'';
  } else if ((m=s.match(/^(\d{4})\s*-\s*(\d{4})$/))) {
    const [a,b]=m.slice(1).map(Number); return b>a?`range:${a}-${b}`:'';
  } else return '';
  const date=new Date(Date.UTC(y,mo-1,d));
  return date.getUTCFullYear()===y&&date.getUTCMonth()+1===mo&&date.getUTCDate()===d?`day:${y}-${mo}-${d}`:'';
}
export function metadataKeys(record) {
  const n=normalizeEmailMetadata(record?.description,record?.date);
  return {description:descriptionKey(n.description),date:indexDateKey(n.date),issue:n.issue||record?.parseIssue||record?.metadataIssue||'',time:n.time};
}
export function compareContentIndex(entries, rows) {
  const issues=[]; const rowChecks=new Map();
  const issue=(check,position,expected,actual,severity='error')=>issues.push({scope:'content-index',severity,check,position,expected,actual});
  const byNumber=new Map();
  for(const row of rows) { if(!byNumber.has(row.number))byNumber.set(row.number,[]); byNumber.get(row.number).push(row); }
  const sequential=rows.length===entries.length&&entries.length>0&&entries.every((_,i)=>byNumber.get(i+1)?.length===1);
  if(!sequential)issue('Index/content structure','',`One numbered row per PDF (1–${entries.length})`,`${rows.length} rows; missing, extra, duplicate or unnumbered positions require review`);
  const identities=new Map();
  entries.forEach((entry,i)=>{
    const kx=metadataKeys(entry), dk=kx.description, dt=kx.date;
    if(dk&&dt){const k=JSON.stringify([dk,dt]);identities.set(k,(identities.get(k)||0)+1);}
  });
  entries.forEach((entry,i)=>{
    const position=i+1; const candidates=byNumber.get(position)||[];
    if(candidates.length!==1){rowChecks.set(position,'review');return;}
    const row=candidates[0]; const start=issues.length;
    const ek=metadataKeys(entry),rk=metadataKeys(row);
    const ed=ek.description,rd=rk.description,et=ek.date,rt=rk.date;
    if(ek.issue||rk.issue)issue('Index/content metadata review',position,'Unambiguous row metadata',ek.issue||rk.issue,'warning');
    if(!ed||!rd)issue('Index/content description review',position,row.description||'(missing)',entry.description||'(missing)','warning');
    else if(ed!==rd)issue('Index/content description',position,row.description,entry.description);
    if(!et||!rt)issue('Index/content date review',position,row.date||'(missing)',entry.date||'(unknown — edit display date)','warning');
    else if(et!==rt)issue('Index/content date',position,row.date,entry.date);
    if(ed&&et&&ed===rd&&et===rt&&identities.get(JSON.stringify([ed,et]))>1)issue('Index/content identity review',position,row.description+' — '+row.date,'Multiple PDFs share this description/date; verify the source manually.','warning');
    const found=issues.slice(start);
    rowChecks.set(position,found.some(x=>x.severity==='error')?'mismatch':found.length?'review':'match');
  });
  return {ok:issues.length===0,issues,rowChecks,sequential};
}
// Tie an explicit override to the actual inputs, not merely the number of issues.
export function reconciliationSignature({revision,entries,prep,rows,manual,issues}) {
  return JSON.stringify([revision,entries.map(e=>[e.id,e.file?.name,e.description,e.date]),prep||null,rows,manual||null,issues]);
}
