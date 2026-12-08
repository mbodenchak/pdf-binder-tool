import {recoverSourceRecords,makeEditManifest} from './edit-manifest.js';
import {compareContentIndex} from './build-reconciliation.js';

// Keep local positions distinct from physical printed labels. Only accept a
// global offset if every detected label agrees with the same sequence.
export function physicalTabNumbers(tabs){
  const numbers=tabs.map(t=>t.detectedNumber);
  const reliable=numbers.length>0&&Number.isInteger(numbers[0])&&numbers[0]>0&&numbers.every((n,i)=>n===numbers[0]+i);
  return {numbers:reliable?numbers:tabs.map((_,i)=>i+1),reliable};
}
export function mapVolumeRows(rows, numbers){
  const local=numbers.map((_,i)=>i+1), actual=rows.map(r=>r.number).sort((a,b)=>a-b);
  const same=a=>a.length===actual.length&&a.every((n,i)=>n===actual[i]);
  const mode=same(numbers)?'original':same(local)?'local':null;
  if(!mode)return {ok:false,mode:null,rows:[],reason:`Expected one row per document, numbered ${numbers[0]}–${numbers.at(-1)} or 1–${numbers.length}.`};
  return {ok:true,mode,rows:rows.map(r=>({...r,printedNumber:r.number,number:mode==='original'?numbers.indexOf(r.number)+1:r.number}))};
}
export function recoverPartitionRecords(sections,rows,imported){
  const numbers=sections.map((s,i)=>s.originalTabNumber??i+1);
  const mapping=mapVolumeRows(rows,numbers);
  // A partial index is not sufficient to identify an offset. For a local
  // sequence we can still recover individual uniquely numbered rows.
  const usable=mapping.ok?mapping.rows:numbers.every((n,i)=>n===i+1)?rows:[];
  const result=recoverSourceRecords(sections,usable,imported);
  result.records=result.records.map((r,i)=>({...r,originalPosition:i+1,originalTabNumber:numbers[i],tabFilename:`TAB ${numbers[i]}.pdf`}));
  return result;
}
export function createPartitionManifest(records,prior,options={}){
  // Preserve manual overrides for an extracted/renamed file by identity, not
  // by its new output filename. Keep original filenames in the audit trail.
  const originalById=new Map(prior.filter(r=>r.documentId).map(r=>[r.documentId,r]));
  const mappedPrior=prior.map(r=>{const updated=records.find(e=>e.documentId&&e.documentId===r.documentId);return updated?{...r,filename:updated.filename}:r;});
  const m=makeEditManifest(records,mappedPrior,options);
  m.sections.forEach(r=>{const old=originalById.get(r.documentId);if(old&&old.filename!==r.filename)m.changes.push({at:m.createdAt,operation:'Renamed on extraction',filename:r.filename,documentId:r.documentId,previousFilename:old.filename,previousPosition:old.order,newPosition:r.order});});
  m.sections.forEach((r,i)=>{
    const e=records[i];
    for(const k of ['originalTabNumber','originalPosition','volume','volumePosition','sourceStartPage','sourceEndPage','sourceTabPage','originalFilename','volumeFilename','filenameProvenance','startPage','endPage','pageCount','tabPage','tabStartPage','tabEndPage'])if(e[k]!=null)r[k]=e[k];
    if(!r.filenameProvenance)r.filenameProvenance=e.recovered?'Reconstructed — original unknown':'Source filename';
  });
  return m;
}
export function checkVolumeIndex(records,rows,numbers){
  const mapped=mapVolumeRows(rows,numbers);
  if(!mapped.ok)return {...mapped,links:[],issues:[{check:'Volume index structure',expected:mapped.reason,actual:`${rows.length} detected rows`}]};
  const check=compareContentIndex(records,mapped.rows);
  return {...mapped,ok:check.ok,issues:check.issues,links:check.ok?mapped.rows:[],reason:check.issues.map(i=>`Row ${i.position||'—'}: ${i.check} (expected ${i.expected}; actual ${i.actual})`).join('; ')};
}
export function partitionRecords(records,splitAfter){
  if(!Number.isInteger(splitAfter)||splitAfter<1||splitAfter>=records.length)throw new Error('Choose a split between two documents.');
  return records.map((r,i)=>({...r,originalPosition:i+1,volume:i<splitAfter?1:2,volumePosition:i<splitAfter?i+1:i-splitAfter+1}));
}
