import test from 'node:test';
import assert from 'node:assert/strict';
import {parsePrepFilename,createBinderManifest,readPrepWorkbook,buildPrepWorkbook} from '../src/manifest-engine.js';
// Small SheetJS-shaped adapter for testing formula construction and cached values
// without a browser or installed dependencies. A real XLSX round-trip is optional.
const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;};
const fake={utils:{book_new:()=>({Sheets:{},SheetNames:[]}),book_append_sheet:(w,s,n)=>{w.Sheets[n]=s;w.SheetNames.push(n);},aoa_to_sheet:rows=>Object.fromEntries(rows.flatMap((row,i)=>row.map((v,j)=>[`${col(j)}${i+1}`,{v}]))),json_to_sheet:rows=>({rows}),sheet_to_json:(sheet)=>{if(Array.isArray(sheet))return sheet;const end=sheet['!ref'].split(':')[1].match(/([A-Z]+)(\d+)/);let width=0;for(const c of end[1])width=width*26+c.charCodeAt(0)-64;return Array.from({length:+end[2]},(_,i)=>Array.from({length:width},(_,j)=>sheet[`${col(j)}${i+1}`]?.v??''));}}};
test('filename parsing, leap dates and school-year boundary',()=>{
  assert.equal(parsePrepFilename('26.11.18 Email at 8^36pm - A_B.pdf').description,'Email at 8:36pm - A/B');
  assert.equal(parsePrepFilename('24.02.29 MDR.pdf').type,'Exact');
  assert.equal(parsePrepFilename('25.02.29 MDR.pdf').type,'Review');
  assert.equal(parsePrepFilename('26.00.00 Report.pdf').type,'Review');
  const p=x=>parsePrepFilename(x+' Test.pdf').anchor;
  assert.ok(p('23.12.31')<p('23-24')&&p('23-24')<p('24.01')&&p('24.01')<p('24.01.01'));
  assert.ok(p('[undated]')>p('26.00.00'));
});
test('explicit order, chronological rank, metadata and stable IDs survive reimport',()=>{
  const entries=[{filename:'26.04.15 IEP (Reeval).pdf',documentId:'a'},{filename:'26.04.15 MDR.pdf',documentId:'b'},{filename:'26.04.15 IEP NOM  for 5_12.pdf',documentId:'c'}];
  const m=createBinderManifest(entries);assert.deepEqual(m.sections.map(r=>r.order),[1,2,3]);assert.deepEqual(m.sections.map(r=>r.chronologicalRank),[3,1,2]);
  const w=buildPrepWorkbook(fake,m);const again=readPrepWorkbook(fake,w);
  assert.deepEqual(again.sections.map(r=>[r.filename,r.documentId]),entries.map(r=>[r.filename,r.documentId]));
  assert.equal(w.Sheets.Prep.W5.v,1);assert.equal(w.Sheets.Prep.R5.v,3);assert.equal(w.Sheets['Index Output'].B4.v,'IEP (Reeval)');
  const changed=createBinderManifest([entries[2],entries[0],entries[1]],again.sections);assert.equal(changed.sections[0].documentId,'c');assert.equal(changed.changes.length,3);
});
test('v2 title row and exact filename recovery, manual override retention',()=>{
  const w={Sheets:{'Binder Manifest':[['Title'],['Order','Filename','Description','Date','Status'],[1,'26.00.00 My File.pdf','My File','11/30/2025','OVERRIDE DATE']],Prep:[['Title'],[],[],['Raw Path / Filename','Filename','Description','Display Date','Manual Sort Date','Manual Display Override','Manual Tie Priority','Status'],['"C:\\Folder\\26.00.00 My  File.pdf"','26.00.00 My File.pdf','My File','11/30/2025',45991,'11/30/2025',12,'OVERRIDE DATE']]}};
  const p=readPrepWorkbook(fake,w);assert.equal(p.sections[0].filename,'26.00.00 My  File.pdf');assert.equal(p.sections[0].manualTie,12);
  const m=createBinderManifest([{filename:p.sections[0].filename,description:'My File',date:'11/30/2025'}],p.sections);assert.equal(m.sections[0].manualSort,45991);assert.equal(m.sections[0].status,'OVERRIDE DATE');
});
test('reject stale final order and duplicate filenames',()=>{
  const m=createBinderManifest([{filename:'26.01.01 A.pdf'},{filename:'26.01.01 B.pdf'}]);const w=buildPrepWorkbook(fake,m);w.Sheets.Prep.T5.v=2;assert.throws(()=>readPrepWorkbook(fake,w),/Final position/);
  const bad=createBinderManifest([{filename:'26.01.01 A.pdf'},{filename:'26.01.01 A.pdf'}]);assert.throws(()=>readPrepWorkbook(fake,buildPrepWorkbook(fake,bad)),/Duplicate/);
});
test('formula parentheses balanced and no missing cache values',()=>{
  const w=buildPrepWorkbook(fake,createBinderManifest([{filename:'26.01.01 A.pdf'}]));for(const sheet of Object.values(w.Sheets))for(const cell of Object.values(sheet)){if(!cell?.f)continue;let level=0,quoted=false;for(const c of cell.f){if(c==='"')quoted=!quoted;if(!quoted){if(c==='(')level++;if(c===')')level--;assert.ok(level>=0,cell.f);}}assert.equal(level,0,cell.f);assert.notEqual(cell.v,undefined);}
});
test('partition workbook caches and source-row formulas preserve volume and physical tab metadata',()=>{
 const m=createBinderManifest([{filename:'26.01.01 A.pdf',documentId:'a',tabFilename:'TAB 26.pdf'},{filename:'26.01.02 B.pdf',documentId:'b',tabFilename:'TAB 27.pdf'}]);
 Object.assign(m.sections[0],{originalTabNumber:26,originalPosition:26,volume:2,volumePosition:1,sourceStartPage:53,startPage:3,endPage:4,pageCount:2,filenameProvenance:'Renamed on extraction',originalFilename:'Old.pdf',volumeFilename:'Volume 2.pdf'});
 const w=buildPrepWorkbook(fake,m),r=readPrepWorkbook(fake,w).sections[0];assert.equal(r.originalTabNumber,26);assert.equal(r.volume,2);assert.equal(r.volumePosition,1);assert.equal(r.sourceStartPage,53);assert.equal(r.startPage,3);assert.equal(r.originalFilename,'Old.pdf');assert.equal(r.filenameProvenance,'Renamed on extraction');assert.equal(r.volumeFilename,'Volume 2.pdf');assert.match(w.Sheets['Binder Manifest'].J3.f,/INDEX\(Prep!/);assert.match(w.Sheets['Binder Manifest'].H3.f,/INDEX\(Prep!/);
});
test('calendar-year prefix has a distinct chronological slot and survives workbook export',()=>{
  const names=['26.01.01 IEP (Review).pdf','26.01 Monthly Report.pdf','25-26 Report Cards.pdf','2026 IEE Service Logs.pdf','25.12.31 Parent Email.pdf','26.01.01 MDR.pdf','[undated] Note.pdf'];
  const m=createBinderManifest(names.map(filename=>({filename})));const yr=m.sections[3];
  assert.equal(yr.dateType,'Year');assert.equal(yr.description,'IEE Service Logs');assert.equal(yr.date,'2026');assert.equal(yr.status,'OK');
  assert.deepEqual([...m.sections].sort((a,b)=>a.chronologicalRank-b.chronologicalRank).map(r=>r.filename),[names[4],names[2],names[3],names[1],names[5],names[0],names[6]]);
  for(const name of ['2e03 Bad.pdf','1900 Report.pdf','2100 Report.pdf','202A Report.pdf'])assert.equal(parsePrepFilename(name).type,'Review');
  const w=buildPrepWorkbook(fake,m);assert.equal(w.Sheets.Prep.E8.v,'Year');assert.match(w.Sheets.Prep.E8.f,/"Year"/);assert.match(w.Sheets.Prep.M8.f,/-0\.375/);assert.equal(readPrepWorkbook(fake,w).sections[3].date,'2026');
  w.Sheets['Binder Manifest'].D6.v=2026;w.Sheets.Prep.F8.v=2026;assert.equal(readPrepWorkbook(fake,w).sections[3].date,'2026');
});

test('flexible filename prefixes preserve exact names, normalized metadata and workbook caches',()=>{
  const cases=[['26.4.08','Exact','04/08/2026','26.04.08'],['26.4.8','Exact','04/08/2026','26.04.08'],['26.04.8','Exact','04/08/2026','26.04.08'],['26.4','Month','04/2026','26.04'],['2026-2027','School Year','2026-2027','26-27'],['2099-2100','School Year','2099-2100','99-00'],['24.2.29','Exact','02/29/2024','24.02.29']];
  const names=cases.map(([prefix],i)=>`${prefix} Record ${i}.pdf`);
  const manifest=createBinderManifest(names.map(filename=>({filename})));
  const w=buildPrepWorkbook(fake,manifest);const imported=readPrepWorkbook(fake,w).sections;
  cases.forEach(([prefix,type,display,canonical],i)=>{
    const p=parsePrepFilename(names[i]);assert.equal(p.type,type);assert.equal(p.display,display);assert.equal(p.prefix,prefix);assert.equal(p.description,`Record ${i}`);assert.equal(p.anchor,parsePrepFilename(`${canonical} Test.pdf`).anchor);
    assert.equal(w.Sheets.Prep[`K${i+5}`].v,prefix);assert.equal(w.Sheets.Prep[`E${i+5}`].v,type);assert.equal(w.Sheets.Prep[`L${i+5}`].v,display);assert.equal(w.Sheets.Prep[`M${i+5}`].v,p.anchor);assert.equal(imported[i].filename,names[i]);assert.equal(imported[i].date,display);assert.equal(imported[i].status,'OK');
  });
  for(const prefix of ['26.0.8','26.13.8','26.4.31','25.2.29','26.4.0','26.004.8','26.4.008','26.4e0.8','26.4.8.1','26.13','2026-2028','2026-2025','2026-27','1999-2000','2100-2101'])assert.equal(parsePrepFilename(`${prefix} Test.pdf`).type,'Review',prefix);
});
test('email metadata and original index cells survive workbook export and reimport',()=>{
 const m=createBinderManifest([{filename:'25.08.15 Email @ 3^26pm - RE Attendance.pdf',description:'Email RE Attendance',date:'08/15/2025 @ 3:26 p.m.',documentId:'a'}]);
 const w=buildPrepWorkbook(fake,m),r=readPrepWorkbook(fake,w).sections[0];assert.equal(r.description,'Email @ 3:26pm - RE Attendance');assert.equal(r.date,'08/15/2025');assert.equal(r.originalIndexDescription,'Email RE Attendance');assert.equal(r.originalIndexDate,'08/15/2025 @ 3:26 p.m.');assert.equal(r.emailTime,'15:26');assert.equal(r.documentId,'a');
});

test('punctuation-aware document classification and same-day chronological priority agree with workbook caches',()=>{
 const cases=[['IEP- Initial','IEP'],['IEP– Plan Review','IEP'],['IEP(Annual)','IEP'],['IEP Amendment- Transition','IEP'],['IEP NOM- Initial','IEP NOM'],['IEP NOM— 11/13/23','IEP NOM'],['IEP NOM 2/5/24','IEP NOM'],['AP- Initial','AP'],['Email RE Test','Email'],['IEPsome','Other'],['APPLICANT','Other'],['MDR','Other']];
 const m=createBinderManifest(cases.map(([d])=>({filename:`26.01.01 ${d.replaceAll('/','_')}.pdf`})));
 const w=buildPrepWorkbook(fake,m);cases.forEach(([_,type],i)=>{const r=m.sections[i];assert.equal(r.documentType,type);assert.equal(r.tiePriority,type==='IEP'?90:0);assert.equal(w.Sheets.Prep[`D${i+5}`].v,type);assert.equal(w.Sheets.Prep[`O${i+5}`].v,type==='IEP'?90:0);assert.match(w.Sheets.Prep[`D${i+5}`].f,/ -–—:/);});
 const sorted=[...m.sections].sort((a,b)=>a.chronologicalRank-b.chronologicalRank);assert.ok(sorted.slice(-4).every(r=>r.documentType==='IEP'));
});

test('redundant meridiem notice, original cells and full description survive cached prepIndex round trip',()=>{
 const date='12/03/2026 @ 13:09 pm',description='Email RE Test [long contextual annotation]';
 const m=createBinderManifest([{filename:'26.12.03 Email @ 1^09pm - RE Test.pdf',description,date}]);const w=buildPrepWorkbook(fake,m),r=readPrepWorkbook(fake,w).sections[0];assert.equal(r.date,'12/03/2026');assert.equal(r.emailTime,'13:09');assert.equal(r.originalIndexDate,date);assert.equal(r.originalIndexDescription,description);assert.match(r.normalizationNotice,/13:09 pm → 1:09pm/);assert.match(r.description,/long contextual annotation/);assert.equal(r.status,'OK');
});
