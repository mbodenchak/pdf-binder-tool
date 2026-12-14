import test from 'node:test';
import assert from 'node:assert/strict';
import { filenameDatePrefix, renderFilenameTemplateRaw, renderRecordFilename, sanitizeRecordFilename, sanitizePdfFilename, splitRecoveryFilenameFields, RECORD_FILENAME_TEMPLATE } from '../src/filename-template.js';
import { parsePrepFilename } from '../src/manifest-engine.js';

test('date template formats exact dates from the reported split workflow', () => {
  const cases = [['01/10/2023','23.01.10'],['01/30/2023','23.01.30'],['01/31/2023','23.01.31'],['06/09/2023','23.06.09'],['01/22/2025','25.01.22'],['1/2/2026','26.01.02'],['02/29/2024','24.02.29'],['2026-01-02','26.01.02'],['01-02-2026','26.01.02']];
  for (const [display, prefix] of cases) assert.equal(filenameDatePrefix(display),prefix,display);
  const record={date:'01/31/2023',description:'FBA',order:3};
  assert.equal(renderFilenameTemplateRaw('{date} {description}.pdf',record),'23.01.31 FBA.pdf');
  assert.equal(record.date,'01/31/2023');
});

test('date template preserves precision and round-trips through prepIndex', () => {
  const cases=[['01/2026','26.01','Month'],['2025-2026','25-26','School Year'],['2025–2026','25-26','School Year'],['2026','2026','Year'],['Undated','[undated]','Undated'],['[undated]','[undated]','Undated'],['26.01.01','26.01.01','Exact'],['26.01','26.01','Month'],['25-26','25-26','School Year'],['2099-2100','99-00','School Year']];
  for (const [display,prefix,type] of cases) {
    const filename=renderFilenameTemplateRaw('{date} {description}',{date:display,description:'Test'});
    assert.equal(filename,`${prefix} Test.pdf`);
    const parsed=parsePrepFilename(filename);assert.equal(parsed.type,type);assert.equal(parsed.description,'Test');
  }
});

test('invalid or unsupported dates are not silently converted, blank dates stay blank', () => {
  for (const date of ['02/29/2025','13/01/2026','26.00.00','2023-2025','01/10/1999','01/1999','1999-2000','Not dated']) {
    assert.equal(filenameDatePrefix(date),null,date);
    assert.equal(renderFilenameTemplateRaw('{date} {description}',{date,description:'Test'}),`${date} Test.pdf`);
  }
  assert.equal(renderFilenameTemplateRaw('{date} {description}',{date:'',description:'Test'}),'Test.pdf');
});

test('existing template tokens, zero padding and default behavior stay intact', () => {
  const record={order:3,label:'TAB 3',description:'FBA',date:'01/31/2023',startPage:7,endPage:12,original:'Binder'};
  assert.equal(renderFilenameTemplateRaw('',record),'03 - FBA.pdf');
  assert.equal(renderFilenameTemplateRaw('{order:02} {label} {description} {startPage}-{endPage} {original}',record),'03 TAB 3 FBA 7-12 Binder.pdf');
  assert.equal(renderFilenameTemplateRaw('{date} {description}.PDF',record),'23.01.31 FBA.PDF');
});

test('record filename encoding preserves slash and colon semantics on reimport', () => {
  const records = [
    {date:'01/10/2023',description:'IEP (Plan Review/Reeval) - signed w consent 1/15',filename:'23.01.10 IEP (Plan Review_Reeval) - signed w consent 1_15.pdf'},
    {date:'11/18/2026',description:'Email at 8:36pm - Re: Record Request',filename:'26.11.18 Email at 8^36pm - Re^ Record Request.pdf'},
    {date:'2026',description:'IEE Service Logs',filename:'2026 IEE Service Logs.pdf'},
    {date:'05/2026',description:'Speech/Language Report',filename:'26.05 Speech_Language Report.pdf'},
    {date:'2025-2026',description:'Report Cards',filename:'25-26 Report Cards.pdf'},
    {date:'Undated',description:'Parent Input: Part 1',filename:'[undated] Parent Input^ Part 1.pdf'},
  ];
  for(const record of records){
    const name=renderRecordFilename(RECORD_FILENAME_TEMPLATE,record);
    assert.equal(name,record.filename);
    const parsed=parsePrepFilename(name);
    assert.equal(parsed.description,record.description);
    assert.equal(parsed.display,record.date);
  }
});

test('index recovery generates unlocked record names, original prepIndex names stay locked', () => {
  assert.deepEqual(splitRecoveryFilenameFields({filename:'26.01.01 [Recovered TAB 1].pdf',recovered:true}),{filename:undefined,filenameLocked:false});
  assert.deepEqual(splitRecoveryFilenameFields({filename:'26.01.01 Original  Name.pdf',recovered:false}),{filename:'26.01.01 Original  Name.pdf',filenameLocked:true});
  const record={date:'01/10/2023',description:'IEP NOM for 2/15'};
  assert.equal(renderRecordFilename(RECORD_FILENAME_TEMPLATE,record),'23.01.10 IEP NOM for 2_15.pdf');
  assert.equal(renderRecordFilename(RECORD_FILENAME_TEMPLATE,{...record,date:'01/11/2023'}),'23.01.11 IEP NOM for 2_15.pdf');
});

test('record-specific punctuation encoding does not change generic binder filename rules', () => {
  assert.equal(sanitizeRecordFilename('Email at 8:36 - RE: AP/IEP.pdf'),'Email at 8^36 - RE^ AP_IEP.pdf');
  assert.equal(sanitizePdfFilename('Email at 8:36 - RE: AP/IEP.pdf'),'Email at 8-36 - RE - AP - IEP.pdf');
  assert.equal(sanitizeRecordFilename('CON.pdf'),'_CON.pdf');
  const long=renderRecordFilename(RECORD_FILENAME_TEMPLATE,{date:'01/10/2023',description:'A'.repeat(200)});
  assert.equal(long.length,120);
  assert.ok(long.startsWith('23.01.10 '));
  assert.ok(long.endsWith('.pdf'));
  assert.equal(filenameDatePrefix('02/29/2025'),null);
  assert.equal(parsePrepFilename(renderRecordFilename(RECORD_FILENAME_TEMPLATE,{date:'',description:'Report'})).type,'Review');
});

test('flexible input prefixes are standardized when generating new filenames',()=>{
  for(const [input,expected] of [['26.4.08','26.04.08'],['26.4.8','26.04.08'],['26.04.8','26.04.08'],['26.4','26.04'],['2026-2027','26-27'],['2099-2100','99-00']]){
    assert.equal(filenameDatePrefix(input),expected);
    assert.equal(renderRecordFilename(RECORD_FILENAME_TEMPLATE,{date:input,description:'AP/IEP: Notes'}),`${expected} AP_IEP^ Notes.pdf`);
  }
});

test('configurable automatic filename length retains full description and reports true truncation',async()=>{
 const {renderRecordFilenameDetails,recordFilenameLimit}=await import('../src/filename-template.js');
 const record={date:'12/01/2026',description:'Email @ 11:13pm - RE 11/30/26 Schedule ['+'a long contextual annotation '.repeat(3).trim()+']'};
 const original=JSON.stringify(record);const small=renderRecordFilenameDetails(RECORD_FILENAME_TEMPLATE,record,120),medium=renderRecordFilenameDetails(RECORD_FILENAME_TEMPLATE,record,160),large=renderRecordFilenameDetails(RECORD_FILENAME_TEMPLATE,record,200);
 assert.equal(small.truncated,true);assert.ok(small.filename.length<=120);assert.equal(medium.truncated,false);assert.equal(medium.filename,large.filename);assert.equal(parsePrepFilename(large.filename).description,record.description);assert.equal(JSON.stringify(record),original);assert.equal(recordFilenameLimit('160'),160);assert.equal(recordFilenameLimit('999'),120);
 assert.equal(renderRecordFilenameDetails(RECORD_FILENAME_TEMPLATE,{date:'12/01/2026',description:'A'.repeat(300)},200).filename.length,200);
 assert.equal(renderRecordFilenameDetails(RECORD_FILENAME_TEMPLATE,{date:'12/01/2026',description:'?'.repeat(300)+'Report'},120).truncated,false);
});
