import {createBinderManifest, parsePrepFilename} from './manifest-engine.js';
import {recoverInsertRecord} from './insert-manifest.js';
import {descriptionKey,indexDateKey,compareContentIndex,metadataKeys} from './build-reconciliation.js';
const signature = r => {const k=metadataKeys(r);return !k.issue&&k.description&&k.date?JSON.stringify([k.description,k.date]):'';};
const issue=(check,position,expected,actual)=>({check,position,expected,actual});
// A partial workbook may have been renumbered by Excel. Never use its row
// number as a source position unless it represents a complete binder.
export function recoverSourceRecords(sections, indexRows, imported=null) {
  const hard=[],issues=[], rows=new Map(), claimed=new Map();
  for(const r of indexRows){if(!rows.has(r.number))rows.set(r.number,[]);rows.get(r.number).push(r);}
  const rowFor=n=>rows.get(n)?.length===1?rows.get(n)[0]:null;
  const complete=sections.length>0&&indexRows.length===sections.length&&sections.every(s=>rowFor(s.originalPosition));
  if(imported){
    if(imported.length>sections.length)hard.push('Source prepIndex has more records than the original binder.');
    else if(imported.length===sections.length){
      for(const s of sections){const r=imported.find(x=>x.order===s.originalPosition);const row=rowFor(s.originalPosition);
        if(!r){hard.push(`Original position ${s.originalPosition} is missing from the full workbook.`);continue;}
        if(row&&signature(row)&&signature(r)!==signature(row))hard.push(`Original TAB ${s.originalPosition}: workbook description/date differs from the original index.`);
        claimed.set(s.originalPosition,r);
      }
      if(!complete||sections.some(s=>!signature(rowFor(s.originalPosition))))issues.push(issue('Original index unverified','','Verify original workbook belongs to binder','Original index incomplete or unreadable; positional metadata requires review.'));
    }else{
      for(const r of imported){const k=signature(r);const candidates=k?sections.filter(s=>signature(rowFor(s.originalPosition))===k):[];
        if(candidates.length!==1||claimed.has(candidates[0]?.originalPosition)){hard.push(`Partial workbook record cannot be uniquely matched: ${r.filename}`);continue;}
        claimed.set(candidates[0].originalPosition,r);
      }
      issues.push(issue('Partial prepIndex recovery','',`${sections.length} original records`,`${claimed.size} uniquely matched; ${sections.length-claimed.size} recovered from original index. Review source metadata.`));
    }
  }
  if(!imported&&(!complete||sections.some(s=>!signature(rowFor(s.originalPosition))))&&sections.length)issues.push(issue('Original metadata incomplete','','Complete original index or workbook','Review reconstructed source records; original index is incomplete.'));
  for(const row of indexRows){const k=metadataKeys(row);if(k.issue)issues.push(issue('Original index row review',row.number,'Unambiguous original metadata',k.issue));}
  const usedNames=new Set([...claimed.values()].map(r=>r.filename.toLowerCase()));
  const records=sections.map(s=>{
    const r=claimed.get(s.originalPosition);
    if(r)return {...r,order:s.originalPosition,documentId:r.documentId||s.documentId,recovered:/\[Recovered TAB \d+\]\.pdf$/i.test(r.filename)};
    const recovered=recoverInsertRecord(s,rowFor(s.originalPosition));
    let n=1; const base=recovered.filename;
    while(usedNames.has(recovered.filename.toLowerCase()))recovered.filename=base.replace('[Recovered TAB ',`(source ${n++}) [Recovered TAB `);
    usedNames.add(recovered.filename.toLowerCase());return recovered;
  });
  return {records,issues,hard,matched:claimed.size,recovered:records.filter(r=>r.recovered).length};
}
export function makeEditManifest(entries, prior, options={}) {
  const m=createBinderManifest(entries,prior,options);
  // Same filename can legitimately identify a fresh replacement, but not two
  // simultaneous documents in the exported exact-name workbook.
  m.sections.forEach((r,i)=>{r.sourceKind=entries[i].freshIdentity?'new':entries[i].recovered?'recovered':'existing';if(entries[i].originalPosition!=null)r.originalPosition=entries[i].originalPosition;});
  return m;
}
export function newSourceRecord(entry){const p=parsePrepFilename(entry.file.name);return {filename:entry.file.name,description:entry.description??p.description,date:entry.date??p.display,documentId:entry.id,freshIdentity:true};}
export function checkEditRevision(manifest, rows, indexPresent, sourceIssues=[]){
  const issues=[...sourceIssues];
  for(const r of manifest.sections){if(/^REVIEW/i.test(r.status))issues.push(issue('prepIndex review',r.order,'Resolved metadata',`${r.status} — ${r.filename}`));if(!indexDateKey(r.date))issues.push(issue('Display date review',r.order,'Recognized display date',r.date||'(missing)'));}
  const index=indexPresent?compareContentIndex(manifest.sections,rows):{ok:false,issues:[],rowChecks:new Map()};
  issues.push(...index.issues);
  return {issues,index,indexPresent,indexChecked:indexPresent,indexMatches:indexPresent?index.ok:null};
}
export function exactSyncAssignments(sources, rows, initial=new Map()){
  const assignments=new Map(initial), used=new Set([...initial.values()].map(a=>a.sourceKey));
  for(const row of rows){if(assignments.has(row.number))continue;const k=signature(row);if(!k)continue;
    const candidates=sources.filter(s=>signature(s)===k);
    if(candidates.length!==1||rows.filter(r=>signature(r)===k).length!==1||used.has(candidates[0].sourceKey))continue;
    const {sourceKey,sourceType,sourceId}=candidates[0];assignments.set(row.number,{sourceKey,sourceType,sourceId,score:1,manual:false,reason:'unique description/date match'});used.add(sourceKey);
  }
  return assignments;
}
export function syncIdentityIssues(sources,rows,assignments){
  const issues=[];
  for(const r of rows){const a=assignments.get(r.number);if(!a||a.manual)continue;const k=signature(r);const candidates=k?sources.filter(s=>signature(s)===k):[];
    if(candidates.length>1)issues.push(issue('Ambiguous sync identity',r.number,'Select source manually','Multiple available sources have identical description/date.'));
    else if(a.score<0.72)issues.push(issue('Uncertain sync assignment',r.number,'Review selected source',`Proposed match score ${Math.round(a.score*100)}%`));
  }return issues;
}
