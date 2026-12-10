import test from 'node:test';
import assert from 'node:assert/strict';
import { filenameDatePrefix, renderFilenameTemplateRaw } from '../src/filename-template.js';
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
