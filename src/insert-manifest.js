import {normalizeEmailRecord} from './email-metadata.js';
import {metadataKeys} from './build-reconciliation.js';
import {createBinderManifest, parsePrepFilename} from './manifest-engine.js';
import {filenameDatePrefix} from './filename-template.js';

// The existing PDF's physical position, not the replacement index, identifies a record.
export function recoverInsertRecord(section, row) {
  row=row?normalizeEmailRecord(row):null;
  const date = String(row?.date || '').trim();
  const prefix=filenameDatePrefix(date)||'';
  return {order:section.originalPosition, filename:`${prefix ? prefix+' ' : ''}[Recovered TAB ${section.originalPosition}].pdf`,
    description:row?.description || `Existing TAB ${section.originalPosition} content`, date:date || 'REVIEW',
    documentId:section.documentId, tabFilename:'', recovered:true,emailTime:row?.emailTime,normalizationNotice:row?.normalizationNotice,originalIndexDescription:row?.originalIndexDescription,originalIndexDate:row?.originalIndexDate,metadataIssue:row?.metadataIssue||row?.parseIssue};
}

export function compareInsertIndex(records, rows, descriptionKey, dateKey) {
  const issues=[];
  const seen=new Map();
  for(const row of rows) { if(!seen.has(row.number)) seen.set(row.number,[]); seen.get(row.number).push(row); }
  if(rows.length!==records.length || records.some((_,i)=>seen.get(i+1)?.length!==1)) {
    issues.push({check:'Index structure',position:'',expected:`One numbered row per position (1–${records.length})`,actual:`${rows.length} detected rows; missing, extra or duplicate positions`});
    return issues;
  }
  records.forEach((r,i)=>{
    const row=seen.get(i+1)[0];
    const a=metadataKeys(r),b=metadataKeys(row);
    if(a.issue||b.issue)issues.push({check:'Index metadata review',position:i+1,expected:'Unambiguous metadata',actual:a.issue||b.issue});
    if(!a.description || a.description!==b.description) issues.push({check:'Index description',position:i+1,expected:r.description||'(missing)',actual:row.description||'(missing)'});
    if(!a.date || a.date!==b.date) issues.push({check:'Index date',position:i+1,expected:r.date||'(missing)',actual:row.date||'(missing)'});
  });
  return issues;
}

export function createInsertRevision(items, prior, options={}) {
  const entries=items.map((item,i)=>({
    ...(item.kind==='existing'?item.record:{filename:item.operation.file.name,description:item.description,date:item.operation.date,documentId:item.operation.id,manualSort:item.operation.manualSort, freshIdentity:true}),
    tabFilename:options.tabNames?.[i] || '',
  }));
  const manifest=createBinderManifest(entries,prior,{...options,operation:'Insert'});
  items.forEach((item,i)=>{
    const row=manifest.sections[i];
    row.sourceKind=item.kind==='existing'?(item.record.recovered||/\[Recovered TAB \d+\]\.pdf$/i.test(row.filename)?'recovered':'existing'):'new';
    if(item.kind==='existing') row.originalPosition=item.originalPosition;
    if(item.change==='replace') {
      const old=item.replaced?.record;
      manifest.changes.push({at:manifest.createdAt,operation:'Replaced',filename:row.filename,documentId:row.documentId,previousPosition:old?.order??'',newPosition:i+1,previousFilename:old?.filename??'',previousDocumentId:old?.documentId??''});
    }
  });
  return manifest;
}

// Propose positions only. Existing order stays unchanged; replacements remain manual.
export function proposeChronologicalInsert(base, operations) {
  if(!base.length || !operations.length) throw new Error('Open a binder and add documents first.');
  if(operations.some(o=>o.action!=='insert')) throw new Error('Chronological insertion requires all operations to be Insert & shift. Set replacement positions manually.');
  const items=[...base,...operations.map(o=>({kind:'new',operation:o,description:o.description,change:'insert'}))];
  const manifest=createInsertRevision(items,base.map(b=>b.record));
  const records=manifest.sections;
  const blockers=records.flatMap((r,i)=>{
    if(!/^REVIEW/i.test(r.status))return [];
    const item=items[i];
    const label=item.kind==='existing'?`Original TAB ${item.originalPosition} — ${r.description}`:`New PDF ${item.operation.file.name}`;
    return [`${label}: ${r.status.replace(/^REVIEW:\s*/i,'')}`];
  });
  if(blockers.length) throw new Error(`Chronological sorting blocked — ${blockers.length} record(s) with review statuses. Correct their metadata or enter a valid sort-date override where applicable. Positions unchanged.\n${blockers.join('\n')}`);
  const cmp=(a,b)=>a.sortAnchor-b.sortAnchor||a.tiePriority-b.tiePriority;
  for(let i=1;i<base.length;i++) if(cmp(records[i-1],records[i])>0) throw new Error(`Existing binder is not in chronological order: original TAB ${base[i-1].originalPosition} (${records[i-1].description}, ${records[i-1].date}) precedes TAB ${base[i].originalPosition} (${records[i].description}, ${records[i].date}). Use manual positions to preserve its arrangement. Positions unchanged.`);
  const ordered=items.map((item,i)=>({item,record:records[i],index:i})).sort((a,b)=>cmp(a.record,b.record)||a.index-b.index);
  return ordered.flatMap((x,i)=>x.item.kind==='new'?[{id:x.item.operation.id,position:i+1}]:[]);
}

export function planInsertOperations(baseItems, sourceOperations) {

  const issues = [];
  const operations = sourceOperations.map((operation) => ({
    ...operation,
    position: String(operation.position).trim() ? Number(operation.position) : NaN,
  }));
  const inserts = operations.filter((operation) => operation.action === 'insert');
  const replacements = operations.filter((operation) => operation.action === 'replace');
  const finalCount = baseItems.length + inserts.length;

  const targetGroups = new Map();
  operations.forEach((operation) => {
    if (!Number.isInteger(operation.position)) {
      issues.push(`${operation.file.name}: enter a valid final position.`);
      return;
    }
    if (!targetGroups.has(operation.position)) targetGroups.set(operation.position, []);
    targetGroups.get(operation.position).push(operation);
  });
  targetGroups.forEach((group, position) => {
    if (group.length > 1) issues.push(`Final position ${position} is assigned to more than one new PDF.`);
  });

  inserts.forEach((operation) => {
    if (!Number.isInteger(operation.position) || operation.position < 1 || operation.position > finalCount) {
      issues.push(`${operation.file.name}: Insert & shift position must be between 1 and ${Math.max(1, finalCount)}.`);
    }
  });
  replacements.forEach((operation) => {
    if (!Number.isInteger(operation.position) || operation.position < 1 || operation.position > finalCount) {
      issues.push(`${operation.file.name}: Replace position must be between 1 and ${Math.max(1, finalCount)}.`);
    }
  });

  const items = [...baseItems];
  if (!issues.length) {
    [...inserts].sort((a, b) => a.position - b.position).forEach((operation) => {
      items.splice(operation.position - 1, 0, {
        kind: 'new',
        operation,
        description: operation.description || parsePrepFilename(operation.file.name).description,
        change: 'insert',
      });
    });

    [...replacements].sort((a, b) => a.position - b.position).forEach((operation) => {
      const replaced = items[operation.position - 1];
      items[operation.position - 1] = {
        kind: 'new',
        operation,
        description: operation.description || parsePrepFilename(operation.file.name).description,
        change: 'replace',
        replaced,
      };
    });
  }

  return { items, operations, inserts, replacements, finalCount, issues };
}

