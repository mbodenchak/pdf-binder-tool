import test from 'node:test';
import assert from 'node:assert/strict';
import {recoverSourceRecords,makeEditManifest,newSourceRecord,checkEditRevision,exactSyncAssignments,syncIdentityIssues} from '../src/edit-manifest.js';
import {readPrepWorkbook} from '../src/manifest-engine.js';
const sections=[1,2,3].map(n=>({originalPosition:n,documentId:`old-${n}`,pageIndexes:[n*2]}));
const rows=[{number:1,description:'MDR',date:'04/15/2026'},{number:2,description:'IEP (Reeval)',date:'04/15/2026'},{number:3,description:'MDR',date:'05/15/2026'}];
const workbook=[{order:1,filename:'26.04.15 MDR.pdf',description:'MDR',date:'04/15/2026',documentId:'a',manualTie:4},{order:2,filename:'26.04.15 IEP (Reeval).pdf',description:'IEP (Reeval)',date:'04/15/2026',documentId:'b'},{order:3,filename:'26.05.15 MDR.pdf',description:'MDR',date:'05/15/2026',documentId:'c'}];
test('partial workbook renumbered in Excel matches original metadata, not shortened positions',()=>{
 const s=recoverSourceRecords(sections,rows,[{...workbook[2],order:1}]);assert.deepEqual(s.hard,[]);assert.equal(s.matched,1);assert.equal(s.records[2].documentId,'c');assert.equal(s.records[0].documentId,'old-1');assert.match(s.records[1].filename,/Recovered TAB 2/);assert.equal(s.issues[0].check,'Partial prepIndex recovery');
});
test('ambiguous or wrong partial source is blocked, full source mismatches blocked',()=>{
 const duplicate=[...rows.slice(0,2),{...rows[0],number:3}];assert.ok(recoverSourceRecords(sections,duplicate,[workbook[0]]).hard.length);assert.ok(recoverSourceRecords(sections,rows,[{...workbook[0],date:'01/01/2026'}]).hard.length);assert.ok(recoverSourceRecords(sections,rows,[{...workbook[0],date:'01/01/2026'},...workbook.slice(1)]).hard.length);
});
test('full manifest without old index requires explicit review, recovered filenames clearly labeled',()=>{
 const s=recoverSourceRecords(sections,[],workbook);assert.deepEqual(s.hard,[]);assert.ok(s.issues.some(i=>i.check==='Original index unverified'));const recovered=recoverSourceRecords(sections,rows);assert.equal(recovered.recovered,3);assert.equal(recovered.records[0].description,'MDR');
});
test('reorder preserves IDs, overrides and final position; stale index fails and replacement passes',()=>{
 const s=recoverSourceRecords(sections,rows,workbook);const entries=[s.records[1],s.records[0],s.records[2]].map(r=>({...r,originalPosition:r.order}));const m=makeEditManifest(entries,s.records,{operation:'Reorder'});assert.deepEqual(m.sections.map(r=>r.documentId),['b','a','c']);assert.equal(m.sections[1].manualTie,4);assert.equal(m.sections[0].originalPosition,2);assert.equal(m.sections[0].chronologicalRank,2);assert.equal(checkEditRevision(m,rows,true).indexMatches,false);const revised=[rows[1],rows[0],rows[2]].map((r,i)=>({...r,number:i+1}));assert.equal(checkEditRevision(m,revised,true).indexMatches,true);assert.equal(m.changes.filter(c=>c.operation==='Moved').length,2);
});
test('sync matches exact description AND date even when old order differs',()=>{
 const s=recoverSourceRecords(sections,rows,workbook);const sources=s.records.map(r=>({...r,sourceKey:`old:${r.order}`,sourceType:'old',sourceId:r.order}));sources.push({...newSourceRecord({file:{name:'26.04.16 AP.pdf'},id:'new-a'}),sourceKey:'new:new-a',sourceType:'new',sourceId:'new-a'});const target=[{...rows[2],number:1},{number:2,description:'AP',date:'04/16/2026'},{...rows[0],number:3}];const a=exactSyncAssignments(sources,target);assert.deepEqual([...a.values()].map(x=>x.sourceKey),['old:3','new:new-a','old:1']);const final=target.map(r=>sources.find(s=>s.sourceKey===a.get(r.number).sourceKey));const m=makeEditManifest(final,s.records,{operation:'Sync'});assert.deepEqual(m.sections.map(r=>r.documentId),['c','new-a','a']);assert.equal(checkEditRevision(m,target,true).indexMatches,true);assert.ok(m.changes.some(c=>c.operation==='Removed'&&c.documentId==='b'));
});
test('identical possible sources must not be auto-accepted',()=>{
 const sources=[{...rows[0],sourceKey:'old:1',sourceId:1,sourceType:'old'},{...rows[0],sourceKey:'new:1',sourceId:'1',sourceType:'new'}];assert.equal(exactSyncAssignments(sources,[rows[0]]).size,0);const a=new Map([[1,{sourceKey:'old:1',score:1,manual:false}]]);assert.equal(syncIdentityIssues(sources,[rows[0]],a)[0].check,'Ambiguous sync identity');a.get(1).manual=true;assert.equal(syncIdentityIssues(sources,[rows[0]],a).length,0);
});
test('manifest-only workbook with original position gaps allowed only in explicit partial mode',()=>{
 const fake={utils:{sheet_to_json:x=>x}};const w={Sheets:{'Binder Manifest':[['Order','Filename','Description','Date'],[3,workbook[2].filename,workbook[2].description,workbook[2].date]]}};assert.throws(()=>readPrepWorkbook(fake,w));assert.equal(readPrepWorkbook(fake,w,{allowPartial:true}).sections[0].order,3);
});
