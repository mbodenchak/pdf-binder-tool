import test from 'node:test';import assert from 'node:assert/strict';
import {renderRecordFilename, RECORD_FILENAME_TEMPLATE} from "../src/filename-template.js";
import {parsePrepFilename} from "../src/manifest-engine.js";
import {compareContentIndex} from "../src/build-reconciliation.js";
import {physicalTabNumbers,mapVolumeRows,recoverPartitionRecords,createPartitionManifest,checkVolumeIndex,partitionRecords} from '../src/split-manifest.js';
const sections=[26,27,28,29].map((n,i)=>({originalPosition:i+1,originalTabNumber:n,documentId:`id-${n}`,pageIndexes:[2*i+2]}));
const rows=sections.map((s,i)=>({number:s.originalTabNumber,description:`Report ${i+1}`,date:`04/${15+i}/2026`,rect:[1,2,3,4]}));
const workbook=rows.map((r,i)=>({order:i+1,filename:`26.04.${15+i} ${r.description}.pdf`,description:r.description,date:r.date,documentId:`doc-${r.number}`,manualTie:4}));
test('physical labels preserve offsets only for reliable complete sequence',()=>{assert.deepEqual(physicalTabNumbers([26,27,28].map(detectedNumber=>({detectedNumber}))),{numbers:[26,27,28],reliable:true});assert.deepEqual(physicalTabNumbers([26,2,28].map(detectedNumber=>({detectedNumber}))),{numbers:[1,2,3],reliable:false});});
test('global and local index numbering normalize, duplicate or mixed numbering rejected',()=>{assert.deepEqual(mapVolumeRows(rows,[26,27,28,29]).rows.map(r=>r.number),[1,2,3,4]);assert.equal(mapVolumeRows(rows.map((r,i)=>({...r,number:i+1})),[26,27,28,29]).mode,'local');assert.equal(mapVolumeRows([{...rows[0],number:1},...rows.slice(1)],[26,27,28,29]).ok,false);assert.equal(mapVolumeRows([rows[0],rows[0]],[26,27]).ok,false);});
test('complete and partial prepIndex map to original tab identities rather than shortened positions',()=>{let r=recoverPartitionRecords(sections,rows,workbook);assert.deepEqual(r.hard,[]);assert.equal(r.records[2].documentId,'doc-28');assert.equal(r.records[2].originalTabNumber,28);r=recoverPartitionRecords(sections,rows,[{...workbook[2],order:1}]);assert.deepEqual(r.hard,[]);assert.equal(r.records[2].documentId,'doc-28');assert.equal(r.recovered,3);assert.match(r.records[0].filename,/Recovered TAB/);});
test('stale replacement index blocks links even when count and numbering match',()=>{const r=recoverPartitionRecords(sections,rows,workbook).records.slice(2);let check=checkVolumeIndex(r,rows.slice(2),[28,29]);assert.equal(check.ok,true);assert.equal(check.links.length,2);check=checkVolumeIndex(r,[{...rows[3],number:28},{...rows[2],number:29}],[28,29]);assert.equal(check.ok,false);assert.equal(check.links.length,0);assert.equal(checkVolumeIndex(r,[{...rows[2],date:'04/01/2026'},rows[3]],[28,29]).ok,false);});
test('partition keeps IDs, local order, original printed numbers and overrides',()=>{const r=recoverPartitionRecords(sections,rows,workbook).records;const p=partitionRecords(r,2);const m=createPartitionManifest(p.slice(2),r,{operation:'Split into Volumes'});assert.deepEqual(m.sections.map(x=>[x.order,x.originalTabNumber,x.volume,x.volumePosition,x.documentId,x.manualTie]),[[1,28,2,1,'doc-28',4],[2,29,2,2,'doc-29',4]]);assert.throws(()=>partitionRecords(r,4));});
test('renamed extracted file keeps identity and tie override, and audit records original name',()=>{const r=recoverPartitionRecords(sections,rows,workbook).records;const m=createPartitionManifest([{...r[0],filename:'26.04.15 New name.pdf',sourceStartPage:3,startPage:1,pageCount:1}],r,{operation:'Split PDF'});assert.equal(m.sections[0].documentId,'doc-26');assert.equal(m.sections[0].manualTie,4);assert.ok(m.changes.some(c=>c.previousFilename===r[0].filename&&c.operation==='Renamed on extraction'));});

test('recovered index filenames can round-trip into Build metadata with matching identities',()=>{
  const sourceRows=[{number:26,description:'Email at 8:36pm - Re: AP/IEP',date:'04/15/2026'},{number:27,description:'IEE Service Logs',date:'2026'}];
  const recovered=recoverPartitionRecords(sections.slice(0,2),sourceRows,null);
  assert.equal(recovered.recovered,2);
  const entries=recovered.records.map(r=>({...r,filename:renderRecordFilename(RECORD_FILENAME_TEMPLATE,r),filenameProvenance:'Reconstructed — original unknown'}));
  const m=createPartitionManifest(entries,recovered.records,{operation:'Split PDF'});
  assert.deepEqual(m.sections.map(r=>r.filename),['26.04.15 Email at 8^36pm - Re^ AP_IEP.pdf','2026 IEE Service Logs.pdf']);
  assert.deepEqual(m.sections.map(r=>r.documentId),recovered.records.map(r=>r.documentId));
  assert.ok(m.sections.every(r=>r.status==='OK'&&r.filenameProvenance==='Reconstructed — original unknown'));
  const inferred=m.sections.map(r=>{const p=parsePrepFilename(r.filename);return {description:p.description,date:p.display};});
  assert.equal(compareContentIndex(inferred,sourceRows.map((r,i)=>({...r,number:i+1}))).ok,true);
});
