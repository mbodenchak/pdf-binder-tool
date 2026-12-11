import test from 'node:test';
import assert from 'node:assert/strict';
import { populatedSourceSections, trailingSplitTabCount, remainingTabAssets, capacityMetadata, appendUnusedTabs } from '../src/tab-capacity.js';
import { recoverSourceRecords } from '../src/edit-manifest.js';
import { planInsertOperations, proposeChronologicalInsert, createInsertRevision } from '../src/insert-manifest.js';
import { partitionRecords, checkVolumeIndex } from '../src/split-manifest.js';

function fixture(n=60, spare=5) {
  let page=1;const tabs=[],sections=[],rows=[];
  for(let i=0;i<n+spare;i++) {
    const position=i+1, pageIndex=page++;
    tabs.push({position,pageIndex,label:`TAB ${position}`,detectedNumber:position,originalTabNumber:position});
    const populated=i<n;
    sections.push({originalPosition:position,originalTabNumber:position,tabPageIndex:pageIndex,documentId:`old-${position}`,pageIndexes:populated?[page++]:[]});
    if(populated)rows.push({number:position,description:`Report ${position}`,date:`01/${String(Math.floor(i/2)+1).padStart(2,'0')}/2026`});
  }
  return {tabs,sections,rows};
}
test('60 populated documents plus 5 trailing placeholders: only document rows recovered',()=>{
  const {tabs,sections,rows}=fixture();const docs=populatedSourceSections(sections);
  assert.equal(docs.length,60);assert.equal(tabs.length,65);assert.equal(docs.at(-1).originalPosition,60);
  const recovered=recoverSourceRecords(docs,rows);
  assert.equal(recovered.records.length,60);assert.equal(recovered.hard.length,0);assert.equal(recovered.issues.length,0);
  assert.equal(recovered.records.at(-1).description,'Report 60');
});
test('interior empty sections and all-empty sources are rejected without renumbering',()=>{
  const {sections}=fixture(4,2);sections[1].pageIndexes=[];
  assert.throws(()=>populatedSourceSections(sections),/Interior empty TAB 2/);
  assert.throws(()=>populatedSourceSections(fixture(0,5).sections),/No populated/);
  assert.throws(()=>populatedSourceSections([]),/No populated/);
});
test('split metadata recovery accepts only trailing empty dividers',()=>{
  const {tabs,sections}=fixture(3,2);
  const split=sections.slice(0,3).map(s=>({tabIndex:s.tabPageIndex}));
  assert.equal(trailingSplitTabCount(split,new Set(tabs.map(t=>t.pageIndex))),2);
  assert.throws(()=>trailingSplitTabCount([split[0],split[2]],new Set(tabs.map(t=>t.pageIndex))),/interior empty tab/);
});
test('chronological insertion ignores placeholders and reuses physical tab capacity',()=>{
  const {tabs,sections,rows}=fixture();const docs=populatedSourceSections(sections);
  const recovery=recoverSourceRecords(docs,rows);
  const base=docs.map((s,i)=>({kind:'existing',originalPosition:s.originalPosition,sourceSection:s,record:recovery.records[i],description:recovery.records[i].description}));
  const ops=[{id:'new1',file:{name:'25.12.31 New report.pdf'},description:'New report',date:'12/31/2025',action:'insert',position:61},{id:'new2',file:{name:'26.01.15 New assessment.pdf'},description:'New assessment',date:'01/15/2026',action:'insert',position:62},{id:'new3',file:{name:'26.02.01 New record.pdf'},description:'New record',date:'02/01/2026',action:'insert',position:63}];
  const proposal=proposeChronologicalInsert(base,ops);
  assert.equal(proposal[0].position,1);
  for(const p of proposal)ops.find(o=>o.id===p.id).position=p.position;
  const plan=planInsertOperations(base,ops);
  assert.deepEqual(plan.issues,[]);assert.equal(plan.items.length,63);
  const manifest=createInsertRevision(plan.items,recovery.records);
  assert.equal(manifest.sections.length,63);
  const c=capacityMetadata(tabs,60,63,true);
  assert.equal(c.outputPhysicalTabCount,65);assert.deepEqual(c.placeholders.map(t=>t.position),[64,65]);
  assert.equal(remainingTabAssets(tabs,66).length,0);
  assert.equal(capacityMetadata(tabs,60,63,false).outputPhysicalTabCount,63);
});
test('unused tab copying preserves page order, bookmark targets, and manifest page references',async()=>{
  const {tabs}=fixture();let count=130;const copied=[],bookmarks=[];
  const capacity=capacityMetadata(tabs,60,63,true);
  const n=await appendUnusedTabs({tabs,finalCount:63,preserve:true,append:async i=>{copied.push(i);count++;},pageCount:()=>count,bookmarks,createBookmarks:true,capacity});
  assert.equal(n,2);assert.deepEqual(copied,tabs.slice(63).map(t=>t.pageIndex));
  assert.deepEqual(bookmarks,[{title:'TAB 64',pageIndex:130},{title:'TAB 65',pageIndex:131}]);
  assert.deepEqual(capacity.placeholders.map(t=>t.outputTabPage),[131,132]);
  await appendUnusedTabs({tabs,finalCount:63,preserve:false,append:()=>assert.fail('must not copy'),pageCount:()=>count,bookmarks,createBookmarks:true});
  assert.equal(count,132);
});
test('volume partitions contain populated records only and accept original/local numbering',()=>{
  const {tabs,sections,rows}=fixture();const docs=populatedSourceSections(sections);
  const records=recoverSourceRecords(docs,rows).records.map((r,i)=>({...r,originalTabNumber:i+1}));
  const second=partitionRecords(records,30).filter(r=>r.volume===2);
  assert.equal(second.length,30);
  assert.equal(checkVolumeIndex(second,rows.slice(30),second.map(r=>r.originalTabNumber)).ok,true);
  assert.equal(checkVolumeIndex(second,rows.slice(30).map((r,i)=>({...r,number:i+1})),second.map(r=>r.originalTabNumber)).ok,true);
  assert.equal(capacityMetadata(tabs.slice(30),30,30,true).unusedPlaceholderCount,5);
});
test('approved Sync omissions may free additional physical positions, without creating fake records',()=>{
  const {tabs}=fixture();const c=capacityMetadata(tabs,60,58,true);
  assert.equal(c.finalDocumentCount,58);assert.equal(c.originalPlaceholderCount,5);assert.equal(c.unusedPlaceholderCount,7);
  assert.equal(c.placeholders[0].position,59);
});
