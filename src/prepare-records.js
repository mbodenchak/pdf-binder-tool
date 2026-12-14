import {normalizeEmailRecord,formatEmailIndexCells} from './email-metadata.js';
// Shared data model for the browser-based preparation workspace. Files stay in memory.
import {basename, parsePrepFilename, createBinderManifest} from './manifest-engine.js';
import {indexDateKey} from './build-reconciliation.js';
const DAY=86400000, epoch=Date.UTC(1899,11,30), pad=n=>String(n).padStart(2,'0');
const text=v=>String(v??'');
const serial=(y,m,d)=>(Date.UTC(y,m-1,d)-epoch)/DAY;
const newId=()=>globalThis.crypto?.randomUUID?.()||`prepared-${Date.now()}-${Math.random().toString(36).slice(2)}`;
export function prepareDate(value){
 const k=indexDateKey(value); if(!k)return null;
 if(k==='undated')return {display:'Undated',anchor:serial(9999,12,31),kind:'Undated'};
 const [kind,parts]=k.split(':');const [y,m,d]=parts.split('-').map(Number);
 if(y<1900||y>9999)return null;
 if(kind==='day')return {display:`${pad(m)}/${pad(d)}/${y}`,anchor:serial(y,m,d),kind:'Exact'};
 if(kind==='year')return {display:String(y),anchor:serial(y,1,1)-.375,kind:'Year'};
 if(kind==='month')return {display:`${pad(m)}/${y}`,anchor:serial(y,m,1)-.25,kind:'Month'};
 if(kind==='range'&&m<=9999)return {display:`${y}-${m}`,anchor:serial(y,12,31)+.5,kind:'Range'};
 return null;
}
export function sortOverrideText(value){
 if(typeof value==='number'&&Number.isInteger(value)&&value>=61&&value<=2958465){const d=new Date(epoch+value*DAY);return `${pad(d.getUTCMonth()+1)}/${pad(d.getUTCDate())}/${d.getUTCFullYear()}`;}
 return text(value);
}
export function preparedRecord(filename,file=null,prior=null){
 const p=parsePrepFilename(filename);
 return {filename,file,documentId:prior?.documentId||newId(),description:prior?.description??p.description,
 date:prior?.date??(p.type==='Review'?'':p.display),manualSort:sortOverrideText(prior?.manualSort),manualTie:text(prior?.manualTie),
 filenameProvenance:prior?.filenameProvenance,originalFilename:prior?.originalFilename,originalIndexDescription:prior?.originalIndexDescription,originalIndexDate:prior?.originalIndexDate};
}
// Exact names only. Never silently replace a selected file or attach a similar name.
export function addPreparedInputs(records,inputs){
 const next=[...records],byName=new Map(next.map(r=>[r.filename.toLowerCase(),r]));let added=0,attached=0;const skipped=[];
 for(const input of inputs){
  const file=typeof input==='string'?null:input;
  const filename=file?file.name:basename(input);
  if(!/\.pdf$/i.test(filename)||!filename.trim()||/[\\/\r\n\t"]/.test(filename)||filename!==filename.trim()){skipped.push(filename||'(empty)');continue;}
  const found=byName.get(filename.toLowerCase());
  if(found){if(file&&!found.file&&found.filename===filename){const updated={...found,file};next[next.indexOf(found)]=updated;byName.set(filename.toLowerCase(),updated);attached++;}else skipped.push(filename);continue;}
  const r=preparedRecord(filename,file);next.push(r);byName.set(filename.toLowerCase(),r);added++;
 }
 return {records:next,added,attached,skipped};
}
export function importPreparedRecords(sections,records){
 const byName=new Map(records.map(r=>[r.filename,r]));
 const imported=sections.map(s=>preparedRecord(s.filename,byName.get(s.filename)?.file??null,s));
 const keys=new Set(imported.map(r=>r.filename.toLowerCase()));
 // Keep extra files as new records; reject case-only conflicts explicitly.
 for(const r of records){if(!keys.has(r.filename.toLowerCase()))imported.push(r);else if(!imported.some(x=>x.filename===r.filename))throw new Error(`Case-only filename conflict: ${r.filename}. Use identical filenames.`);}
 const ids=new Set();for(const r of imported){if(ids.has(r.documentId))throw new Error('Duplicate document identity across imported and retained records. Remove the conflicting record before importing.');ids.add(r.documentId);}
 return imported;
}
export function assessPreparedRecord(raw){
 const r=normalizeEmailRecord(raw);
 const parsed=parsePrepFilename(r.filename),description=text(r.description).trim(),date=prepareDate(r.date),manual=text(r.manualSort).trim(),manualDate=manual?prepareDate(manual):null;
 const problems=[];if(r.metadataIssue)problems.push(r.metadataIssue);if(!/\.pdf$/i.test(r.filename)||/[\\/\r\n\t"]/.test(r.filename)||r.filename!==r.filename.trim())problems.push('Invalid source PDF filename');if(!description||/[\r\n\t]/.test(description))problems.push('Enter a single-line description');
 if(!date)problems.push('Enter a valid display date');
 if(manual&&(!manualDate||manualDate.kind!=='Exact'||manualDate.anchor<61))problems.push('Sort override must be a real date (MM/DD/YYYY, 1900-03-01 or later)');
 let override=manualDate?.kind==='Exact'?manualDate.anchor:'';
 const changed=date&&date.display!==parsed.display;
 if(!manual&&changed){
  if(date.kind==='Exact'||date.kind==='Undated'){override=date.anchor;if(override<61)problems.push('Date must be March 1900 or later');}
  else problems.push('Changed month/year or range needs an explicit sort date');
 }
 const tie=text(r.manualTie).trim();if(tie&&(!/^[+-]?\d+$/.test(tie)||Math.abs(Number(tie))>999))problems.push('Priority must be an integer −999 to 999');
 const effectiveDate=date?.display||text(r.date);
 const seed={filename:r.filename,documentId:r.documentId,manualDisplay:changed?effectiveDate:'',manualSort:override,manualTie:tie?Number(tie):'',filenameProvenance:r.filenameProvenance,originalFilename:r.originalFilename,originalIndexDescription:r.originalIndexDescription,originalIndexDate:r.originalIndexDate};
 const entry={filename:r.filename,documentId:r.documentId,description,date:effectiveDate,originalIndexDescription:r.originalIndexDescription,originalIndexDate:r.originalIndexDate,normalizationNotice:r.normalizationNotice};
 return {problems,seed,entry};
}
export function preparedManifest(records,options={}){
 const assessed=records.map(assessPreparedRecord);
 const manifest=createBinderManifest(assessed.map(a=>a.entry),assessed.map((a,i)=>({...a.seed,order:i+1,description:a.entry.description,date:a.entry.date})),{operation:'Prepare Records',state:'draft',...options});
 // Compare changes to the actual imported baseline, not the override seeds.
 const baseline=new Map((options.previous||[]).map(r=>[r.documentId||r.filename,r]));
 const changes=[];const at=manifest.createdAt;
 for(const r of manifest.sections){
  const key=baseline.has(r.documentId)?r.documentId:r.filename,old=baseline.get(key),base={at,filename:r.filename,documentId:r.documentId,previousPosition:old?.order??'',newPosition:r.order};
  if(!old)changes.push({...base,operation:options.previous?'Added':'Prepared'});
  else{if(old.order!==r.order)changes.push({...base,operation:'Moved'});if(old.description!==r.description||old.date!==r.date||text(old.manualSort)!==text(r.manualSort)||text(old.manualTie)!==text(r.manualTie))changes.push({...base,operation:'Metadata edited',previousDescription:old.description,newDescription:r.description,previousDate:old.date,newDate:r.date});baseline.delete(key);}
 }
 for(const old of baseline.values())changes.push({at,operation:'Removed',filename:old.filename,documentId:old.documentId||'',previousPosition:old.order,newPosition:''});
 manifest.changes=changes;
 const issues=[];
 manifest.sections.forEach((s,i)=>{
  const p=[...assessed[i].problems];if(/^REVIEW/i.test(s.status))p.push(s.status.replace(/^REVIEW:\s*/i,''));
  if(p.length){s.status=`REVIEW: ${[...new Set(p)].join('; ')}`;issues.push({check:'Preparation metadata',position:i+1,expected:'Valid description, date and sort metadata',actual:s.status});}
 });
 manifest.validation={issues};
 return {manifest,issues,ready:records.length>0&&!issues.length,missingFiles:records.filter(r=>!r.file).map(r=>r.filename)};
}
export function sortPreparedRecords(records, {emailTime=false}={}){
 const {manifest}=preparedManifest(records);const rank=new Map(manifest.sections.map(s=>[s.documentId,s.chronologicalRank]));
 const ordered=[...records].sort((a,b)=>rank.get(a.documentId)-rank.get(b.documentId));
 if(!emailTime)return ordered;
 // Sort timed emails within their same-day/same-priority slots. Untimed
 // records keep their slots, manual priority takes precedence and IEPs stay last.
 const byId=new Map(manifest.sections.map(s=>[s.documentId,s])), groups=new Map();
 ordered.forEach((r,i)=>{const s=byId.get(r.documentId);if(!s.emailTime||s.dateType!=='Exact'||!Number.isInteger(s.sortAnchor)||/^REVIEW/.test(s.status))return;const k=JSON.stringify([s.date,s.sortAnchor,s.tiePriority]);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(i);});
 for(const slots of groups.values()){const values=slots.map(i=>ordered[i]).sort((a,b)=>byId.get(a.documentId).emailTime.localeCompare(byId.get(b.documentId).emailTime));slots.forEach((i,j)=>ordered[i]=values[j]);}
 return ordered;
}
export function movePreparedRecord(records,index,position){
 if(!Number.isInteger(position)||position<1||position>records.length||!records[index])return records;
 const next=[...records];next.splice(position-1,0,next.splice(index,1)[0]);return next;
}
const htmlEscape=s=>text(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
export function preparedClipboard(sections,numbered=false,style="description"){
 const rows=sections.map(s=>[...(numbered?[s.order]:[]),...formatEmailIndexCells(s,style)]);
 return {plain:rows.map(r=>r.map(v=>text(v).replace(/[\t\r\n]+/g,' ')).join('\t')).join('\r\n'),html:`<html><body><table>${rows.map(r=>`<tr>${r.map(v=>`<td>${htmlEscape(v).replace(/\n/g,"<br>")}</td>`).join('')}</tr>`).join('')}</table></body></html>`};
}
