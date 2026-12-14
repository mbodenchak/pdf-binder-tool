import {parsePrepFilename} from './manifest-engine.js';
import {addPreparedInputs, importPreparedRecords, preparedManifest, sortPreparedRecords, movePreparedRecord, preparedClipboard} from './prepare-records.js';
export function initPrepareWorkspace({readWorkbook,exportWorkbook,sendToBuild}){
 const el=id=>document.getElementById(`prepare-${id}`), body=el('body');
 let records=[],previous=[],source='',busy=false,copyToken=0;
 const status=(message,type='')=>{el('status').textContent=message;el('status').className=`status ${type}`;};
 const assessment=()=>preparedManifest(records,{source,previous:previous.length?previous:undefined,binderFilename:el('name').value.trim()||'Student Records'});
 function refresh(){
  const a=assessment(); const attached=records.length-a.missingFiles.length;
  el('summary').textContent=`${records.length} records · ${attached} PDFs attached · ${a.issues.length} need review`;
  el('summary').className=`validation-summary ${a.issues.length?'error':records.length?'success':''}`;
  const rank=a.manifest.sections.map(s=>s.chronologicalRank);
  el('order-status').textContent=!records.length?'No records':rank.every((v,i)=>v===i+1)?'Chronological order':'Custom order (current positions will be exported)';
  const filter=el('filter').value;let visible=0;
  for(const [i,tr] of [...body.querySelectorAll('tr[data-record]')].entries()){
   const s=a.manifest.sections[i];if(!s)continue;
   tr.querySelector('.prepare-row-status').textContent=s.status;
   tr.querySelector('.prepare-rank').textContent=s.chronologicalRank;
   const review=/^REVIEW/.test(s.status);
   tr.classList.toggle('row-has-error',review);
   tr.hidden=!tr.contains(document.activeElement)&&(filter==='review'?!review:filter==='missing'?!!records[i].file:false);
   if(!tr.hidden)visible++;
  }
  el('visible-count').textContent=`${visible} of ${records.length} shown`;
  const empty=body.querySelector('.filter-empty');if(empty)empty.remove();
  if(records.length&&!visible){const tr=document.createElement('tr');tr.className='filter-empty';const td=document.createElement('td');td.colSpan=9;td.className='empty-cell';td.textContent='No records match this filter. Select All records to see the complete order.';tr.append(td);body.append(tr);}
  for(const id of ['copy','copy-numbered','export'])el(id).disabled=busy||!a.ready;
  el('send').disabled=busy||!a.ready||a.missingFiles.length>0;
  el('send').title=a.missingFiles.length?'Attach every source PDF by exact filename first.':'Transfer reviewed order and metadata to Build Binder.';
  for(const id of ['sort','clear'])el(id).disabled=busy||!records.length;
  for(const id of ['files','workbook','paste-add'])el(id).disabled=busy;
  return a;
 }
 function invalidateCopy(){copyToken++;el('copy-fallback').hidden=true;el('copy-text').value='';}
 function render(){
  invalidateCopy();body.replaceChildren();
  if(!records.length){const tr=document.createElement('tr'),td=document.createElement('td');td.colSpan=9;td.className='empty-cell';td.textContent='Add source PDFs, paste filenames or import a prepIndex workbook.';tr.append(td);body.append(tr);}
  records.forEach((r,i)=>{
   const tr=document.createElement('tr');tr.dataset.record=r.documentId;
   tr.innerHTML='<td><input class="prepare-position" type="number" min="1" step="1" aria-label="Final position"></td><td class="prepare-file"><strong></strong><small></small></td><td><input data-field="description" aria-label="Description"></td><td><input data-field="date" aria-label="Display date" placeholder="Date / year"></td><td><input data-field="manualSort" aria-label="Manual sort date" placeholder="Auto"></td><td><input data-field="manualTie" aria-label="Manual priority" placeholder="Auto" inputmode="numeric"></td><td class="prepare-rank"></td><td class="prepare-row-status"></td><td><div class="order-buttons"><button type="button" data-act="up" aria-label="Move up">↑</button><button type="button" data-act="down" aria-label="Move down">↓</button><button type="button" data-act="reset" title="Reset description, date and overrides from filename">Reset</button><button type="button" data-act="remove" class="remove-file" aria-label="Remove record">×</button></div></td>';
   const pos=tr.querySelector('.prepare-position');pos.max=records.length;pos.value=i+1;pos.addEventListener('change',()=>{if(busy)return;records=movePreparedRecord(records,i,Number(pos.value));render();status('Current order updated.');});
   pos.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();pos.blur();}});
   tr.querySelector('.prepare-file strong').textContent=r.filename;
   tr.querySelector('.prepare-file small').textContent=r.file?'PDF attached':'Filename only — attach PDF to build';
   tr.querySelectorAll('[data-field]').forEach(input=>{input.value=r[input.dataset.field]??'';input.disabled=busy;input.addEventListener('blur',()=>queueMicrotask(refresh));input.addEventListener('input',()=>{r[input.dataset.field]=input.value;invalidateCopy();refresh();status('Metadata edited. Sort again if you want chronological order.');});});
   const act=(name,fn,disabled=false)=>{const b=tr.querySelector(`[data-act="${name}"]`);b.disabled=busy||disabled;b.addEventListener('click',()=>{if(!busy){fn();render();}});};
   act('up',()=>{records=movePreparedRecord(records,i,i);status('Current order updated.');},i===0);
   act('down',()=>{records=movePreparedRecord(records,i,i+2);status('Current order updated.');},i===records.length-1);
   act('reset',()=>{const p=parsePrepFilename(r.filename);Object.assign(r,{description:p.description,date:p.type==='Review'?'':p.display,manualSort:'',manualTie:''});status('Filename metadata restored.');});
   act('remove',()=>{records.splice(i,1);status('Record removed.');});
   pos.disabled=busy;body.append(tr);
  });
  refresh();
 }
 function add(inputs){if(busy)return;const result=addPreparedInputs(records,inputs);records=result.records;render();status(`${result.added} added; ${result.attached} PDFs attached.${result.skipped.length?` ${result.skipped.length} duplicate, conflicting or invalid entries skipped: ${result.skipped.slice(0,4).join(', ')}${result.skipped.length>4?' …':''}`:''}`,result.skipped.length?'error':'success');}
 el('filter').addEventListener('change',refresh);
 el('email-style').addEventListener('change',invalidateCopy);
 el('files').addEventListener('change',e=>{add([...e.target.files]);e.target.value='';});
 el('paste-add').addEventListener('click',()=>{const v=el('paste').value.split(/\r?\n/).filter(s=>s.trim());if(v.length){add(v);el('paste').value='';}});
 el('workbook').addEventListener('change',async e=>{const f=e.target.files[0];e.target.value='';if(!f||busy)return;
  if(records.length&&!window.confirm('Import this workbook? Matching records will use workbook metadata and order. Unmatched prepared records will be retained at the end.'))return;
  busy=true;render();status('Reading prepIndex…');try{const data=await readWorkbook(f);records=importPreparedRecords(data.sections,records);previous=data.sections;source=f.name;status(`Imported ${data.sections.length} records from ${f.name}. Attach missing PDFs if needed.`,'success');}catch(error){status(`Import failed: ${error.message||error}`,'error');}finally{busy=false;render();}
 });
 el('clear').addEventListener('click',()=>{if(window.confirm('Clear all prepared records and attached PDFs?')){records=[];previous=[];source='';render();status('Preparation cleared.');}});
 el('sort').addEventListener('click',()=>{records=sortPreparedRecords(records,{emailTime:el('email-time-sort').checked});render();status('Chronological order applied'+(el('email-time-sort').checked?', including same-day timed emails':'')+'. Review unresolved dates before export.','success');});
 el('export').addEventListener('click',()=>{const a=assessment();if(!a.ready||busy)return;try{exportWorkbook(a.manifest);status('prepIndex draft exported in the current order.','success');}catch(e){status(`Export failed: ${e.message||e}`,'error');}});
 async function copy(numbered){const a=assessment();if(!a.ready||busy)return;const payload=preparedClipboard(a.manifest.sections,numbered,el('email-style').value),token=++copyToken;
  // Always provide a manual copy path if clipboard access is blocked by browser policy.
  const fallback=()=>{if(token!==copyToken)return;el('copy-text').value=payload.plain;el('copy-fallback').hidden=false;el('copy-text').focus();el('copy-text').select();status('Clipboard access unavailable. Copy the selected rows manually.');};
  try{if(!navigator.clipboard)throw Error('Clipboard unavailable');if(typeof ClipboardItem!=='undefined'&&navigator.clipboard.write){try{await navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([payload.html],{type:'text/html'}),'text/plain':new Blob([payload.plain],{type:'text/plain'})})]);}catch{await navigator.clipboard.writeText(payload.plain);}}else await navigator.clipboard.writeText(payload.plain);if(token===copyToken){el('copy-fallback').hidden=true;status(`${records.length} index rows copied (${numbered?'No. / Description / Date':'Description / Date'}).`,'success');}}catch{fallback();}
 }
 el('copy').addEventListener('click',()=>copy(false));el('copy-numbered').addEventListener('click',()=>copy(true));
 el('close-copy').addEventListener('click',()=>{el('copy-fallback').hidden=true;el('copy-text').value='';});
 el('send').addEventListener('click',()=>{const a=assessment();if(!a.ready||a.missingFiles.length||busy)return;try{if(sendToBuild(records,a.manifest))status('Transferred a reviewed snapshot to Build Binder. Return here to edit and resend if needed.','success');}catch(e){status(`Transfer failed: ${e.message||e}`,'error');}});
 render();
}
