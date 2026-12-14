import test from 'node:test';
import assert from 'node:assert/strict';
import {normalizeEmailMetadata,normalizeEmailRecord,formatEmailIndexCells} from '../src/email-metadata.js';
import {compareContentIndex,metadataKeys} from '../src/build-reconciliation.js';
import {recoverInsertRecord,compareInsertIndex,proposeChronologicalInsert} from '../src/insert-manifest.js';
import {recoverSourceRecords,exactSyncAssignments} from '../src/edit-manifest.js';
import {renderRecordFilename,RECORD_FILENAME_TEMPLATE} from '../src/filename-template.js';
import {parsePrepFilename,createBinderManifest} from '../src/manifest-engine.js';
import {preparedRecord,sortPreparedRecords,preparedClipboard} from '../src/prepare-records.js';
import {detectIndexRows,indexSourcePages} from '../src/index-parser.js';
const old={number:1,description:'Email RE Attendance [meeting/scheduling]',date:'08/15/2025\n@ 3:26 p.m.'};
const normal={description:'Email @ 3:26pm - RE Attendance [meeting/scheduling]',date:'08/15/2025'};
test('date cell and description cell email times compare identically and preserve source text',()=>{
 const r=normalizeEmailRecord(old);assert.equal(r.description,normal.description);assert.equal(r.date,normal.date);assert.equal(r.emailTime,'15:26');assert.equal(r.originalIndexDate,old.date);assert.equal(r.originalIndexDescription,old.description);
 assert.equal(compareContentIndex([normal],[old]).ok,true);assert.deepEqual(compareInsertIndex([normal],[old],String,String),[]);
 assert.equal(compareContentIndex([{...normal,description:normal.description.replace('@ 3:26pm','at 03:26 p.m.')}],[old]).ok,true);
 assert.equal(normalizeEmailMetadata('Email RE noon','08/15/2025 @ 12:00 p.m.').time,'12:00');assert.equal(normalizeEmailMetadata('Email RE midnight','08/15/2025 @ 12:00 a.m.').time,'00:00');
});
test('missing, conflicting and invalid timestamps cannot silently pass validation',()=>{
 for(const row of [{...old,date:'08/15/2025'},{...old,date:'08/15/2025 @ 3:27 p.m.'},{...old,date:'08/15/2025 @ 13:00 p.m.'},{...old,description:normal.description,date:'08/15/2025 @ 3:27 p.m.'}])assert.equal(compareContentIndex([normal],[row]).ok,false);
 assert.equal(normalizeEmailMetadata('Email RE 3:26 p.m. meeting','08/15/2025').time,'');
 assert.equal(normalizeEmailMetadata('Assessment','08/15/2025 @ 3:26 p.m.').date,'08/15/2025 @ 3:26 p.m.');
});
test('split naming and source recovery round trip, including partial manifest and sync identity',()=>{
 const name=renderRecordFilename(RECORD_FILENAME_TEMPLATE,old);assert.equal(name,'25.08.15 Email @ 3^26pm - RE Attendance [meeting_scheduling].pdf');const p=parsePrepFilename(name);assert.equal(p.description,normal.description);assert.equal(p.display,normal.date);
 const sections=[{originalPosition:1,documentId:'a'},{originalPosition:2,documentId:'b'}];const row2={number:2,description:'MDR',date:'08/16/2025'};
 const recovered=recoverInsertRecord(sections[0],old);assert.equal(recovered.filename,'25.08.15 [Recovered TAB 1].pdf');assert.equal(recovered.description,normal.description);assert.equal(recovered.date,normal.date);
 const match=recoverSourceRecords(sections,[old,row2],[{...normal,filename:name,order:1,documentId:'a'}]);assert.equal(match.hard.length,0);assert.equal(match.matched,1);
 const assignments=exactSyncAssignments([{...normal,sourceKey:'old:1',sourceType:'old',sourceId:1}],[old]);assert.equal(assignments.get(1).sourceKey,'old:1');
 const manifest=createBinderManifest([{filename:name,...old}]);assert.equal(manifest.sections[0].status,'OK');assert.equal(manifest.sections[0].emailTime,'15:26');
});
test('optional timed sort preserves untimed slots and IEP priority',()=>{
 const names=['25.08.15 Email @ 3^26pm - B.pdf','25.08.15 MDR.pdf','25.08.15 Email @ 9^02am - A.pdf','25.08.15 IEP (Annual).pdf','25.08.15 Email RE No time.pdf'];
 const records=names.map(n=>preparedRecord(n));const ordered=sortPreparedRecords(records,{emailTime:true});assert.deepEqual(ordered.map(r=>r.filename),[names[2],names[1],names[0],names[4],names[3]]);
 assert.equal(sortPreparedRecords(records)[0].filename,names[0]);
});
test('clipboard supports both styles without adding a new row for the timestamp',()=>{
 const r={...normal,order:1};assert.deepEqual(formatEmailIndexCells(r,'date'),['Email RE Attendance [meeting/scheduling]','08/15/2025\n@ 3:26pm']);
 const plain=preparedClipboard([r],true,'date');assert.equal(plain.plain,'1\tEmail RE Attendance [meeting/scheduling]\t08/15/2025 @ 3:26pm');assert.match(plain.html,/08\/15\/2025<br>@ 3:26pm/);
 assert.match(preparedClipboard([r]).plain,/Email @ 3:26pm/);
});
const t=(str,x,y,width=30,height=11)=>({str,transform:[height,0,0,height,x,y],width,height});
const pg=(items)=>({view:[0,0,612,792],getTextContent:async()=>({items}),getAnnotations:async()=>[]});
const doc=(pages)=>({getPage:async i=>pg(pages[i-1])});
const n=(num,y)=>t(`${num}.`,70,y,15), d=(str,y)=>t(str,105,y,Math.min(360,str.length*5)), a=(str,y)=>t(str,495,y,55);
test('top aligned multiline dates and descriptions remain associated, including cross-page row',async()=>{
 const p1=[n(1,170),d('Email RE First',166),a('08/15/2025',170),t('@ 3:26 p.m.',490,156,65),n(2,141),d('Email RE Second [with',141),d('a multiline subject]',127),a('08/15/2025',138),t('@ 4:02 p.m.',489,124,65),n(3,99),d('Long assessment [first part,',96),a('08/16/2025',96)];
 const p2=[d('continued on the next page]',722),n(4,702),d('MDR',702),a('08/17/2025',699),n(5,681),d('IEP (Annual)',681),a('08/17/2025',678)];
 const rows=await detectIndexRows(doc([p1,p2]),[0,1]);assert.equal(rows.length,5);assert.equal(rows[0].emailTime,'15:26');assert.equal(rows[1].description,'Email @ 4:02pm - RE Second [with a multiline subject]');assert.equal(rows[2].description,'Long assessment [first part, continued on the next page]');assert.deepEqual(rows[2].continuationPageIndexes,[1]);assert.deepEqual(indexSourcePages([rows[2]]),[0,1]);assert.equal(rows[3].description,'MDR');
});
test('centered numbered rows with wrapped descriptions choose valid centered geometry',async()=>{
 const p=[n(1,700),d('Report',700),a('08/15/2025',700),n(2,670),d('Long assessment [first',681),d('second line]',661),a('08/16/2025',678),n(3,640),d('MDR',640),a('08/17/2025',640)];
 const rows=await detectIndexRows(doc([p]),[0]);assert.equal(rows.length,3);assert.equal(rows[1].description,'Long assessment [first second line]');assert.equal(rows[1].date,'08/16/2025');
});
test('ambiguous cross-page continuation is flagged, not silently attached',async()=>{
 const rows=await detectIndexRows(doc([[n(1,90),d('Report',90),a('08/15/2025',90)],[d('Unassigned text',730),n(2,702),d('MDR',702),a('08/16/2025',702),n(3,681),d('IEP',681),a('08/16/2025',681)]]),[0,1]);
 assert.ok(rows[0].parseIssue);assert.equal(rows[0].description,'Report');assert.equal(compareContentIndex(rows.map(r=>({description:r.description,date:r.date})),rows).ok,false);
});
