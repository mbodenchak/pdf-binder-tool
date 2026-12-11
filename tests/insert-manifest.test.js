import test from 'node:test';
import assert from 'node:assert/strict';
import {parsePrepFilename,createBinderManifest} from '../src/manifest-engine.js';
import {recoverInsertRecord,compareInsertIndex,createInsertRevision,proposeChronologicalInsert,planInsertOperations} from '../src/insert-manifest.js';
const base=(names)=>createBinderManifest(names.map((filename,i)=>({filename,documentId:`old-${i+1}`}))).sections.map(r=>({kind:'existing',record:r,description:r.description,originalPosition:r.order}));
const op=(filename,id,position=1,action='insert')=>({file:{name:filename},id,position,action,description:parsePrepFilename(filename).description,date:parsePrepFilename(filename).display,manualSort:''});
const filenames=plan=>plan.items.map(i=>i.kind==='existing'?i.record.filename:i.operation.file.name);
test('chronological proposal inserts multiple PDFs in final positions including same-day IEP last',()=>{
  const b=base(['25.12.31 Report.pdf','25-26 Grades.pdf','26.01.01 MDR.pdf','26.01.01 IEP (Review).pdf','[undated] Note.pdf']);
  const ops=[op('26.01.01 AP (Review).pdf','a'),op('26.01 Email.pdf','b'),op('26.01.02 Report.pdf','c')];
  const p=proposeChronologicalInsert(b,ops);for(const x of p)ops.find(o=>o.id===x.id).position=x.position;
  const plan=planInsertOperations(b,ops);assert.deepEqual(plan.issues,[]);
  assert.deepEqual(filenames(plan),['25.12.31 Report.pdf','25-26 Grades.pdf','26.01 Email.pdf','26.01.01 MDR.pdf','26.01.01 AP (Review).pdf','26.01.01 IEP (Review).pdf','26.01.02 Report.pdf','[undated] Note.pdf']);
  assert.deepEqual(plan.items.filter(i=>i.kind==='existing').map(i=>i.record.documentId),b.map(i=>i.record.documentId));
});
test('manual insert and replace positions are final and unique',()=>{
  const b=base(['26.01.01 A.pdf','26.01.02 B.pdf','26.01.03 C.pdf']);
  const plan=planInsertOperations(b,[op('26.01.01 New.pdf','n',2),op('26.01.04 Replacement.pdf','r',3,'replace')]);
  assert.deepEqual(plan.issues,[]);assert.deepEqual(filenames(plan),['26.01.01 A.pdf','26.01.01 New.pdf','26.01.04 Replacement.pdf','26.01.03 C.pdf']);
  assert.equal(plan.items[2].replaced.record.documentId,'old-2');
  assert.ok(planInsertOperations(b,[op('26.01.01 N.pdf','n',2),op('26.01.04 R.pdf','r',2,'replace')]).issues.length);
  assert.ok(planInsertOperations(b,[op('26.01.01 N.pdf','n',1.5)]).issues.length);
});
test('same-filename replacement gets a fresh identity and does not inherit old overrides',()=>{
  const b=base(['26.01.01 A.pdf','26.01.02 B.pdf']);b[0].record.manualSort=50000;b[0].record.manualTie=77;
  const p=planInsertOperations(b,[op('26.01.01 A.pdf','new-a',1,'replace')]);const r=createInsertRevision(p.items,b.map(i=>i.record));
  assert.equal(r.sections[0].documentId,'new-a');assert.equal(r.sections[0].manualTie,'');assert.equal(r.sections[0].manualSort,'');assert.equal(r.sections[1].documentId,'old-2');
  assert.ok(r.changes.some(c=>c.operation==='Replaced'&&c.previousDocumentId==='old-1'));
});
test('chronological insertion rejects existing nonchronological order, replacements and invalid dates',()=>{
  assert.throws(()=>proposeChronologicalInsert(base(['26.02.01 A.pdf','26.01.01 B.pdf']),[op('26.01.02 C.pdf','c')]),/not in chronological order/);
  assert.throws(()=>proposeChronologicalInsert(base(['26.01.01 A.pdf']),[op('26.01.02 B.pdf','b',1,'replace')]),/replacement positions manually/);
  assert.throws(()=>proposeChronologicalInsert(base(['26.01.01 A.pdf']),[op('26.00.00 B.pdf','b')]),/review statuses/);
});
test('recovered original names are conspicuous and metadata remains available',()=>{
  const section={originalPosition:3,documentId:'recover-3'};
  const r=recoverInsertRecord(section,{date:'2024-2025',description:'Grades'});assert.equal(r.filename,'24-25 [Recovered TAB 3].pdf');assert.equal(r.description,'Grades');assert.equal(r.recovered,true);
  const missing=recoverInsertRecord(section,null);assert.equal(missing.date,'REVIEW');
});
test('same row count does not conceal changed descriptions or dates',()=>{
  const records=base(['26.01.01 A.pdf','26.01.02 B.pdf']).map(i=>i.record);
  const rows=records.map(r=>({number:r.order,description:r.description,date:r.date}));const key=s=>String(s||'').trim().toLowerCase();
  assert.deepEqual(compareInsertIndex(records,rows,key,key),[]);
  const wrong=[{...rows[0],description:'B'},{...rows[1],date:'01/01/2026'}];assert.deepEqual(compareInsertIndex(records,wrong,key,key).map(i=>i.check),['Index description','Index date']);
  assert.equal(compareInsertIndex(records,[rows[0],rows[0]],key,key)[0].check,'Index structure');
});
test('year-only source recovery and chronological insertion retain partial dates',()=>{
 const recovered=recoverInsertRecord({originalPosition:3,documentId:'recovered'},{date:'2026',description:'IEE Service Logs'});
 assert.equal(recovered.filename,'2026 [Recovered TAB 3].pdf');assert.equal(recovered.date,'2026');
 const b=base(['25.12.31 Report.pdf','25-26 Grades.pdf','26.01 Monthly.pdf','26.01.01 MDR.pdf']);const ops=[op('2026 IEE Service Logs.pdf','year')];
 const proposal=proposeChronologicalInsert(b,ops);assert.equal(proposal[0].position,3);
 ops[0].position=proposal[0].position;assert.deepEqual(filenames(planInsertOperations(b,ops)),['25.12.31 Report.pdf','25-26 Grades.pdf','2026 IEE Service Logs.pdf','26.01 Monthly.pdf','26.01.01 MDR.pdf']);
});

test('reported flexible filename examples insert chronologically rather than append',()=>{
  const b=base(['25.12.01 A.pdf','26.03.01 B.pdf','26.04.10 C.pdf','26.10.20 IEP (Annual).pdf','27.01.01 D.pdf']);
  const ops=[op('26.4.08 Communication Record.pdf','c',6),op('2026-2027 Period Attendance.pdf','p',7),op('25.12.02 IEP Meeting Notes.pdf','i',8)];
  for(const p of proposeChronologicalInsert(b,ops))ops.find(o=>o.id===p.id).position=p.position;
  assert.deepEqual(filenames(planInsertOperations(b,ops)),['25.12.01 A.pdf','25.12.02 IEP Meeting Notes.pdf','26.03.01 B.pdf','26.4.08 Communication Record.pdf','26.04.10 C.pdf','26.10.20 IEP (Annual).pdf','2026-2027 Period Attendance.pdf','27.01.01 D.pdf']);
});
test('chronological blockers identify all affected source tabs and new PDFs without changing positions',()=>{
  const b=base(['26.00.00 Original.pdf','26.01.01 Existing.pdf']);const ops=[op('26.4.31 Bad April.pdf','a',3),op('2026-2028 Bad range.pdf','b',4),op('26.04.08 Valid.pdf','c',5)];
  const before=ops.map(o=>o.position);
  assert.throws(()=>proposeChronologicalInsert(b,ops),error=>{assert.match(error.message,/3 record\(s\)/);assert.match(error.message,/Original TAB 1/);assert.match(error.message,/New PDF 26\.4\.31 Bad April\.pdf/);assert.match(error.message,/New PDF 2026-2028 Bad range\.pdf/);assert.doesNotMatch(error.message,/Valid\.pdf/);return true;});
  assert.deepEqual(ops.map(o=>o.position),before);
  assert.throws(()=>proposeChronologicalInsert(base(['26.02.01 A.pdf','26.01.01 B.pdf']),[op('26.01.02 C.pdf','c')]),/original TAB 1.*TAB 2/);
});
