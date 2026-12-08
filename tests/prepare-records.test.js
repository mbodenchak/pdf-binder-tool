import test from 'node:test';
import assert from 'node:assert/strict';
import {preparedRecord,addPreparedInputs,importPreparedRecords,prepareDate,preparedManifest,sortPreparedRecords,movePreparedRecord,preparedClipboard} from '../src/prepare-records.js';
import {createBinderManifest,buildPrepWorkbook,readPrepWorkbook} from '../src/manifest-engine.js';
const f=name=>({name,size:123});
const records=(...names)=>addPreparedInputs([],names.map(f)).records;
test('prepare accepts quoted Windows paths and exact PDF attachment, rejects duplicates/case conflicts',()=>{
 const p=addPreparedInputs([],['"C:\\User Name\\Docs\\26.02.24 IEP NOM  for 4_15.pdf"','not a PDF.txt']);
 assert.equal(p.records[0].filename,'26.02.24 IEP NOM  for 4_15.pdf');assert.equal(p.skipped.length,1);
 const id=p.records[0].documentId;
 const a=addPreparedInputs(p.records,[f('26.02.24 IEP NOM  for 4_15.PDF'),f(p.records[0].filename),f(p.records[0].filename)]);
 assert.equal(a.attached,1);assert.equal(a.skipped.length,2);assert.equal(a.records[0].documentId,id);assert.equal(a.records.length,1);
});
test('chronological sort uses year, month, IEP last and stable same-day order',()=>{
 const names=['24.01.01 IEP (Initial).pdf','24.01.01 IEP NOM for 1_1.pdf','24.01.01 MDR.pdf','23-24 Report Card.pdf','[undated] Letter.pdf','24.01 Monthly Report.pdf','23.12.31 Email at 8^30.pdf'];
 const r=records(...names),s=sortPreparedRecords(r);
 assert.deepEqual(s.map(x=>x.filename),[names[6],names[3],names[5],names[1],names[2],names[0],names[4]]);
 assert.deepEqual(preparedManifest(s).manifest.sections.map(x=>x.chronologicalRank),[1,2,3,4,5,6,7]);
});
test('corrected exact date on both valid and malformed prefixes updates chronology and preserves manual sort',()=>{
 const r=records('26.11.01 A.pdf','26.00.00 B.pdf','26.01.01 C.pdf');
 assert.equal(preparedManifest(r).ready,false);
 r[0].date='1/1/2025';r[1].date='2025-02-01';r[1].description='B';
 const sorted=sortPreparedRecords(r),a=preparedManifest(sorted);assert.equal(a.ready,true);
 assert.deepEqual(a.manifest.sections.map(s=>s.date),['01/01/2025','02/01/2025','01/01/2026']);
 assert.ok(a.manifest.sections[0].manualSort<a.manifest.sections[1].manualSort);
 const captured=createBinderManifest(a.manifest.sections,a.manifest.sections);assert.deepEqual(captured.sections.map(s=>[s.date,s.manualSort,s.documentId]),a.manifest.sections.map(s=>[s.date,s.manualSort,s.documentId]));
});
test('invalid metadata blocks output, corrected partial dates require explicit sort anchor',()=>{
 const r=records('26.01.01 A.pdf');r[0].date='02/30/2026';assert.equal(preparedManifest(r).ready,false);
 r[0].date='05/2026';assert.equal(preparedManifest(r).ready,false);r[0].manualSort='05/01/2026';assert.equal(preparedManifest(r).ready,true);
 r[0].manualTie='1000';assert.equal(preparedManifest(r).ready,false);r[0].manualTie='-10';assert.equal(preparedManifest(r).ready,true);
 r[0].description=' ';assert.equal(preparedManifest(r).ready,false);r[0].description='A\nB';assert.equal(preparedManifest(r).ready,false);
 assert.equal(prepareDate('02/29/2024').display,'02/29/2024');assert.equal(prepareDate('02/29/2025'),null);
});
test('import workbook preserves IDs, overrides, file references, and extras',()=>{
 const r=records('26.01.01 A.pdf','26.01.02 B.pdf');
 const imported=importPreparedRecords([{order:1,filename:r[1].filename,description:'New B',date:'01/02/2026',manualTie:7,documentId:'persisted'},{order:2,filename:'26.01.03 C.pdf',description:'C',date:'01/03/2026'}],r);
 assert.equal(imported[0].documentId,'persisted');assert.equal(imported[0].manualTie,'7');assert.equal(imported[0].file,r[1].file);assert.equal(imported[2],r[0]);
 const a=preparedManifest(imported);assert.deepEqual(a.missingFiles,['26.01.03 C.pdf']);assert.equal(a.ready,true);
});
test('manual position is independent from chronological rank; Word clipboard escapes HTML and preserves punctuation',()=>{
 const r=records('26.01.01 A.pdf','26.01.02 B.pdf');r[1].description='Email <A & B> at 8:30';
 const a=preparedManifest(movePreparedRecord(r,1,1));assert.equal(a.manifest.sections[0].chronologicalRank,2);assert.equal(a.manifest.sections[0].order,1);
 const p=preparedClipboard(a.manifest.sections);assert.equal(p.plain,'Email <A & B> at 8:30\t01/02/2026\r\nA\t01/01/2026');assert.match(p.html,/&lt;A &amp; B&gt;/);
 assert.match(preparedClipboard(a.manifest.sections,true).plain,/^1\tEmail/);
});
// Cached workbook round trip using the same SheetJS-shaped test adapter as the existing suite.
const col=i=>{let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;};
const fake={utils:{book_new:()=>({Sheets:{},SheetNames:[]}),book_append_sheet:(w,s,n)=>{w.Sheets[n]=s;w.SheetNames.push(n);},aoa_to_sheet:rows=>Object.fromEntries(rows.flatMap((row,i)=>row.map((v,j)=>[`${col(j)}${i+1}`,{v}]))),json_to_sheet:rows=>({rows}),sheet_to_json:(sheet)=>{const end=sheet['!ref'].split(':')[1].match(/([A-Z]+)(\d+)/);let width=0;for(const c of end[1])width=width*26+c.charCodeAt(0)-64;return Array.from({length:+end[2]},(_,i)=>Array.from({length:width},(_,j)=>sheet[`${col(j)}${i+1}`]?.v??''));}}};
test('prepared draft round-trips cached workbook order, manual corrected dates, IDs and priority',()=>{
 const r=records('26.00.00 A  B.pdf','26.01.02 IEP (Reeval).pdf');r[0].description='A B';r[0].date='01/02/2026';r[0].manualTie='100';
 const a=preparedManifest(r);assert.equal(a.ready,true);const m=readPrepWorkbook(fake,buildPrepWorkbook(fake,a.manifest));
 assert.equal(m.sections[0].filename,r[0].filename);assert.equal(m.sections[0].manualTie,100);assert.equal(m.sections[0].documentId,r[0].documentId);
 const again=preparedManifest(importPreparedRecords(m.sections,r));assert.deepEqual(again.manifest.sections.map(s=>[s.order,s.date,s.manualSort,s.tiePriority,s.documentId]),a.manifest.sections.map(s=>[s.order,s.date,s.manualSort,s.tiePriority,s.documentId]));
});
test('year-only preparation, chronological sort, Word clipboard and override review',()=>{
 const r=records('26.01.01 MDR.pdf','2026 IEE Service Logs.pdf','25-26 Grades.pdf','26.01 Monthly.pdf');
 const a=preparedManifest(sortPreparedRecords(r));assert.equal(a.ready,true);assert.deepEqual(a.manifest.sections.map(s=>s.date),['2025-2026','2026','01/2026','01/01/2026']);assert.match(preparedClipboard(a.manifest.sections).plain,/IEE Service Logs\t2026/);
 r[1].date='2025';assert.equal(preparedManifest(r).ready,false);r[1].manualSort='01/01/2025';assert.equal(preparedManifest(r).ready,true);
});
