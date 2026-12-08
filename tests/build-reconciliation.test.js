import test from 'node:test';
import assert from 'node:assert/strict';
import {compareContentIndex,indexDateKey,reconciliationSignature} from '../src/build-reconciliation.js';
import {parsePrepFilename,createBinderManifest} from '../src/manifest-engine.js';
const entry=(name,id=name)=>{const p=parsePrepFilename(name);return {id,file:{name},description:p.description,date:p.type==='Review'?'':p.display};};
const rows=entries=>entries.map((e,i)=>({number:i+1,description:e.description,date:e.date}));
const sample=()=>['24-25 Grade 4 CAASPP Score Report.pdf','24-25 Report Cards - Grade 4.pdf','25.03.31 Annual Goals and Objectives Progress Report.pdf'].map(n=>entry(n));
test('screenshot regression: swapped rows fail without prepIndex; correct reload passes',()=>{
 const e=sample(), correct=rows(e), bad=rows([e[0],e[2],e[1]]);
 const check=compareContentIndex(e,bad);assert.equal(check.ok,false);assert.equal(check.sequential,true);
 assert.deepEqual([...check.rowChecks],[[1,'match'],[2,'mismatch'],[3,'mismatch']]);
 assert.deepEqual([...new Set(check.issues.map(x=>x.position))],[2,3]);
 assert.equal(compareContentIndex(e,correct).ok,true);
 assert.equal(compareContentIndex([e[0],e[2],e[1]],bad).ok,true);
});
test('same description with different date is not a match',()=>{
 const e=['26.01.01 MDR.pdf','26.02.01 MDR.pdf'].map(n=>entry(n));
 const r=compareContentIndex(e,rows([...e].reverse()));assert.equal(r.ok,false);assert.equal(r.issues.length,2);assert.ok(r.issues.every(i=>i.check==='Index/content date'));
});
test('unknown date and malformed prefix require review, can resolve through editable metadata',()=>{
 const e=[entry('26.00.00 Variations Psychology - W9.pdf')];const r=[{number:1,description:'Variations Psychology - W9',date:'11/30/2025'}];
 assert.equal(compareContentIndex(e,r).ok,false);assert.ok(compareContentIndex(e,r).issues.some(i=>i.severity==='warning'));
 e[0].description=r[0].description;e[0].date=r[0].date;assert.equal(compareContentIndex(e,r).ok,true);
 const m=createBinderManifest(e.map(x=>({filename:x.file.name,description:x.description,date:x.date})));assert.equal(m.sections[0].date,'11/30/2025');assert.equal(m.sections[0].status,'OVERRIDE DATE');
});
test('school-year, month-only, exact and undated values remain distinct; normalize harmless typography',()=>{
 assert.equal(indexDateKey('2024–2025'),indexDateKey('2024-2025'));assert.equal(indexDateKey('5/2026'),indexDateKey('05/2026'));assert.notEqual(indexDateKey('05/2026'),indexDateKey('05/01/2026'));assert.equal(indexDateKey('02/30/2026'),'');assert.equal(indexDateKey('Undated'),'undated');
 const e=[entry('26.11.18 Email at 8^36pm - Record Request.pdf')];assert.equal(compareContentIndex(e,[{number:1,description:'Email at 8:36pm – Record   Request',date:'11/18/26'}]).ok,true);
});
test('missing, duplicate or extra rows never pass',()=>{
 const e=sample(), r=rows(e);for(const bad of [r.slice(1),[r[0],r[0],r[2]],[...r,{number:4,description:'Extra',date:'Undated'}],[]])assert.equal(compareContentIndex(e,bad).ok,false);
});
test('indistinguishable description/date pairs require review',()=>{
 const e=[entry('26.04.15 MDR.pdf','a'),entry('26.04.15 MDR.pdf','b')];const r=compareContentIndex(e,rows(e));assert.equal(r.ok,false);assert.equal(r.rowChecks.get(1),'review');
});
test('override signature changes after new index, reordering, metadata edit, or manual mapping change',()=>{
 const e=sample(),r=rows(e),base={revision:1,entries:e,rows:r,issues:[]};const sig=reconciliationSignature(base);
 for(const changed of [{revision:2},{entries:[...e].reverse()},{entries:[{...e[0],date:'Undated'},...e.slice(1)]},{manual:[{destinationPosition:2}]}])assert.notEqual(reconciliationSignature({...base,...changed}),sig);
 assert.equal(reconciliationSignature(base),sig);
});
test('year-only index date matches itself, not a month, exact date or school-year range',()=>{
 const e=[entry('2026 IEE Service Logs.pdf')];assert.equal(indexDateKey('2026'),'year:2026');assert.equal(compareContentIndex(e,rows(e)).ok,true);
 for(const date of ['01/2026','01/01/2026','2025-2026','2025'])assert.equal(compareContentIndex(e,[{...rows(e)[0],date}]).ok,false);
});
