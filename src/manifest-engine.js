// Browser-local binder manifest lifecycle. Positions belong to a revision;
// document IDs belong to the source document. No PDF bytes or paths are exported.
const DAY = 86400000;
const pad = n => String(n).padStart(2, '0');
const text = v => String(v ?? '');
const serial = (y,m,d) => (Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/DAY;
const dateText = n => {
  const d = new Date(Date.UTC(1899,11,30)+Math.floor(n)*DAY);
  return `${pad(d.getUTCMonth()+1)}/${pad(d.getUTCDate())}/${d.getUTCFullYear()}`;
};
const validDate = (y,m,d) => {
  const x = new Date(Date.UTC(y,m-1,d));
  return x.getUTCFullYear()===y && x.getUTCMonth()+1===m && x.getUTCDate()===d;
};
export const isCalendarYear = v => /^(?:19(?:0[1-9]|[1-9]\d)|20\d{2})$/.test(String(v));
const workbookDisplayDate = v => typeof v==='number'?(isCalendarYear(v)?String(v):dateText(v)):text(v);
const nonblank = v => v !== '' && v != null;
export function basename(value) {
  return text(value).trim().replace(/^"|"$/g,'').split(/[\\/]/).pop();
}
export function parsePrepFilename(filename) {
  const stem = basename(filename).replace(/\.pdf$/i,'');
  const prefix = stem.split(' ')[0];
  let type = 'Review', display = 'REVIEW', anchor = serial(9998,12,31), m;
  if (prefix.toLowerCase()==='[undated]') {
    type='Undated'; display='Undated'; anchor=serial(9999,12,31);
  } else if ((m=prefix.match(/^(\d{2})\.(\d{2})\.(\d{2})$/)) && validDate(2000+ +m[1],+m[2],+m[3])) {
    type='Exact'; anchor=serial(2000+ +m[1],+m[2],+m[3]); display=dateText(anchor);
  } else if (isCalendarYear(prefix)) {
    type='Year'; display=prefix; anchor=serial(+prefix,1,1)-0.375;
  } else if ((m=prefix.match(/^(\d{2})\.(\d{2})$/)) && +m[2]>=1 && +m[2]<=12) {
    type='Month'; anchor=serial(2000+ +m[1],+m[2],1)-0.25; display=`${m[2]}/${2000+ +m[1]}`;
  } else if ((m=prefix.match(/^(\d{2})-(\d{2})$/)) && (+m[1]+1)%100===+m[2]) {
    type='School Year'; anchor=serial(2000+ +m[1],12,31)+0.5; display=`${2000+ +m[1]}-${2001+ +m[1]}`;
  }
  // A malformed but recognizable date prefix is not stripped until explicitly corrected.
  const description=(type==='Review'?stem:stem.slice(prefix.length)).trim().replace(/\^/g,':').replace(/_/g,'/').replace(/\s+/g,' ');
  return {prefix,type,display,anchor,description};
}
function docType(s) {
  return /^IEP NOM(?:\s|$)/i.test(s)?'IEP NOM':/^IEP(?:\s|$)/i.test(s)?'IEP':/^AP(?:\s|$)/i.test(s)?'AP':/^Email(?:\s|$)/i.test(s)?'Email':'Other';
}
function sortDate(v) {
  if (typeof v==='number' && Number.isInteger(v) && v>=1 && v<=2958465) return v;
  const m=text(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m && validDate(+m[3],+m[1],+m[2])?serial(+m[3],+m[1],+m[2]):null;
}
const key = s => text(s).toLowerCase().replace(/[^a-z0-9]/g,'');
const id = () => globalThis.crypto?.randomUUID?.() || `doc-${Date.now()}-${Math.random().toString(36).slice(2)}`;
function get(row, names) {
  for (const name of names) if (nonblank(row[key(name)])) return row[key(name)];
  return '';
}
function tabularRows(XLSX,sheet,required) {
  const grid=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,blankrows:true});
  const header=grid.findIndex(row=>required.every(h=>row.some(c=>key(c)===key(h))));
  if(header<0) throw new Error(`Missing spreadsheet headers: ${required.join(', ')}.`);
  const headers=grid[header].map(key);
  return grid.slice(header+1).map(cells=>Object.fromEntries(headers.map((h,i)=>[h,cells[i]??''])));
}
export function readPrepWorkbook(XLSX,workbook,{allowPartial=false}={}) {
  const sheet=workbook.Sheets['Binder Manifest'];
  if(!sheet) throw new Error('Workbook needs a Binder Manifest sheet.');
  const rows=tabularRows(XLSX,sheet,['Order','Filename','Description','Date']);
  const sections=rows.filter(r=>nonblank(r.filename)||nonblank(r.order)).map(r=>({
    order:Number(r.order), filename:text(r.filename), description:text(r.description),
    date:workbookDisplayDate(r.date), status:text(r.status),
    documentId:text(get(r,['Document ID'])), tabFilename:text(get(r,['Tab Filename'])),
    originalTabNumber:get(r,['Original Tab']),originalPosition:get(r,['Original Position']),volume:get(r,['Volume']),volumePosition:get(r,['Volume Position']),sourceStartPage:get(r,['Source Start Page']),sourceEndPage:get(r,['Source End Page']),sourceTabPage:get(r,['Source Tab Page']),startPage:get(r,['Output Start Page']),endPage:get(r,['Output End Page']),tabPage:get(r,['Output Tab Page']),pageCount:get(r,['Page Count']),originalFilename:get(r,['Original Filename']),volumeFilename:get(r,['Volume Filename']),filenameProvenance:get(r,['Filename provenance']),
  })).sort((a,b)=>a.order-b.order);
  if(!sections.length) throw new Error('Binder Manifest is empty. Recalculate and save in Excel.');
  const names=new Set(), ids=new Set();
  sections.forEach((r,i)=>{
    if((allowPartial?(!Number.isInteger(r.order)||r.order<1||(i>0&&sections[i-1].order===r.order)):r.order!==i+1) || !r.filename.trim()) throw new Error('Binder Manifest Order must be consecutive 1–N with a filename in every row.');
    const name=r.filename.toLowerCase();
    if(names.has(name)) throw new Error(`Duplicate manifest filename: ${r.filename}`); names.add(name);
    if(r.documentId && ids.has(r.documentId)) throw new Error(`Duplicate document ID: ${r.documentId}`);
    if(r.documentId) ids.add(r.documentId);
  });
  if(workbook.Sheets.Prep) {
    const prep=tabularRows(XLSX,workbook.Sheets.Prep,['Raw Path / Filename','Filename']);
    const source=new Map(), rawNames=new Set();
    for(const r of prep) {
      if(!nonblank(r.rawpathfilename)) continue;
      const rawName=basename(r.rawpathfilename);
      // Recover exact basename from v2's cached TRIM output only when unambiguous.
      const cachedName=text(r.filename);
      if(rawName!==cachedName && rawName.replace(/ +/g,' ')!==cachedName) throw new Error(`Prep filename cache differs from raw input (${rawName}). Recalculate/save or correct the filename.`);
      if(source.has(cachedName)||rawNames.has(rawName.toLowerCase())) throw new Error(`Ambiguous or duplicate Prep filename: ${rawName}`);
      rawNames.add(rawName.toLowerCase());
      source.set(cachedName,{...r,rawName});
    }
    if(source.size!==sections.length || sections.some(s=>!source.has(s.filename))) throw new Error('Prep and Binder Manifest contain different records. Resolve positions and recalculate/save in Excel.');
    const orderMode=workbook.Sheets.Prep.B3?.v;
    for(const s of sections) {
      const r=source.get(s.filename);
      if(orderMode==='Final' && Number(r.finalposition)!==s.order) throw new Error(`Final position differs from manifest for ${s.filename}. Recalculate and save in Excel.`);
      s.filename=r.rawName;
      if(nonblank(r.effectiveorder) && Number(r.effectiveorder)!==s.order) throw new Error(`Stale manifest order for ${s.filename}. Recalculate and save in Excel.`);
      if(nonblank(r.description) && text(r.description)!==s.description) throw new Error(`Stale manifest description for ${s.filename}. Recalculate and save in Excel.`);
      if(nonblank(r.displaydate) && workbookDisplayDate(r.displaydate)!==s.date) throw new Error(`Stale manifest date for ${s.filename}. Recalculate and save in Excel.`);
      s.manualDisplay=r.manualdisplayoverride??'';
      s.manualSort=r.manualsortdate??'';
      s.manualTie=r.manualtiepriority??'';
      s.manualDescription=r.manualdescription??'';
      if(nonblank(r.status) && (!/^REVIEW/i.test(s.status) || /^REVIEW/i.test(r.status))) s.status=text(r.status); // don't trust a stale green manifest cache
      if(!s.documentId) s.documentId=text(r.documentid);
    }
  }
  return {schema:'pdf-binder-tool/prep-index-v3',sections};
}
export function createBinderManifest(entries,previous=[],options={}) {
  const prior=new Map(previous.map(r=>[r.filename,r]));
  const seen=new Set();
  const counts=new Map();
  for(const e of entries) counts.set(e.filename.toLowerCase(),(counts.get(e.filename.toLowerCase())||0)+1);
  const sections=entries.map((e,i)=>{
    const old=e.freshIdentity?{}:(prior.get(e.filename)||{}), p=parsePrepFilename(e.filename);
    const description=nonblank(e.description)?text(e.description):p.description;
    const date=nonblank(e.date)?text(e.date):p.display;
    const manualDescription=description===p.description?'':description;
    let manualDisplay=nonblank(old.manualDisplay)?old.manualDisplay:'';
    let manualSort=nonblank(e.manualSort)?e.manualSort:nonblank(old.manualSort)?old.manualSort:'';
    const manualTie=nonblank(old.manualTie)?(Number.isFinite(Number(old.manualTie))?Number(old.manualTie):old.manualTie):'';
    if(nonblank(e.date) && date===p.display && p.type!=='Review') manualDisplay='';
    if(date!==p.display && date!=='REVIEW') {
      manualDisplay=date;
      if(!nonblank(manualSort) && p.type==='Review') manualSort=sortDate(date)??'';
    }
    const override=sortDate(manualSort), tie=nonblank(manualTie)?Number(manualTie):docType(description)==='IEP'?90:0;
    const effectiveDate=nonblank(manualDisplay)?workbookDisplayDate(manualDisplay):(p.type==='Review'&&override!=null?dateText(override):p.display);
    let status=counts.get(e.filename.toLowerCase())>1?'REVIEW: DUPLICATE FILENAME':!description?'REVIEW: DESCRIPTION':p.type==='Review'&&override==null?'REVIEW: DATE PREFIX':nonblank(manualSort)&&override==null?'REVIEW: SORT DATE':!Number.isInteger(tie)||Math.abs(tie)>999?'REVIEW: TIE PRIORITY':p.type==='Review'?'OVERRIDE DATE':'OK';
    let documentId=old.documentId||e.documentId||id(); if(seen.has(documentId)) documentId=id(); seen.add(documentId);
    return {order:i+1,filename:e.filename,description,date:effectiveDate,status,documentId,tabFilename:e.tabFilename||'',
      filenameProvenance:e.filenameProvenance||old.filenameProvenance||undefined,originalFilename:e.originalFilename||old.originalFilename||undefined,
      manualDescription,manualDisplay,manualSort:override??manualSort,manualTie, dateType:p.type,prefix:p.prefix,autoDisplay:p.display,autoAnchor:p.anchor,
      sortAnchor:override??p.anchor,documentType:docType(description),tiePriority:Number.isFinite(tie)?tie:0};
  });
  [...sections].sort((a,b)=>a.sortAnchor-b.sortAnchor||a.tiePriority-b.tiePriority||a.order-b.order).forEach((r,i)=>r.chronologicalRank=i+1);
  const changes=[]; const current=new Map(sections.map(r=>[r.filename,r]));
  const at=options.createdAt||new Date().toISOString();
  for(const r of sections) {
    const old=prior.get(r.filename);
    if(!old) changes.push({at,operation:previous.length?'Added':'Built',filename:r.filename,documentId:r.documentId,previousPosition:'',newPosition:r.order});
    else {
      if(old.documentId && old.documentId!==r.documentId) changes.push({at,operation:'Identity changed',filename:r.filename,documentId:r.documentId,previousPosition:old.order,newPosition:r.order});
      if(old.order!==r.order) changes.push({at,operation:'Moved',filename:r.filename,documentId:r.documentId,previousPosition:old.order,newPosition:r.order});
      if(old.description!==r.description||old.date!==r.date) changes.push({at,operation:'Metadata edited',filename:r.filename,documentId:r.documentId,previousPosition:old.order,newPosition:r.order,previousDescription:old.description,newDescription:r.description,previousDate:old.date,newDate:r.date});
    }
  }
  for(const r of previous) if(!current.has(r.filename)) changes.push({at,operation:'Removed',filename:r.filename,documentId:r.documentId||'',previousPosition:r.order,newPosition:''});
  return {schema:'pdf-binder-tool/binder-manifest-v3',createdAt:at,operation:options.operation||'Build',state:options.state||'draft',source:options.source||'',binderFilename:options.binderFilename||'',validation:options.validation||{},sections,changes};
}

const v2Formulas = {"B": "IF(A5=\"\",\"\",TRIM(RIGHT(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A5,CHAR(34),\"\"),\"/\",\"\\\"),\"\\\",REPT(\" \",512)),512)))", "C": "IF(B5=\"\",\"\",SUBSTITUTE(SUBSTITUTE(IF(E5=\"Review\",IF(LOWER(RIGHT(B5,4))=\".pdf\",LEFT(B5,LEN(B5)-4),B5),TRIM(MID(IF(LOWER(RIGHT(B5,4))=\".pdf\",LEFT(B5,LEN(B5)-4),B5),FIND(\" \",IF(LOWER(RIGHT(B5,4))=\".pdf\",LEFT(B5,LEN(B5)-4),B5)&\" \")+1,999))),\"^\",\":\"),\"_\",\"/\"))", "D": "IF(C5=\"\",\"\",IF(LEFT(C5,8)=\"IEP NOM \",\"IEP NOM\",IF(LEFT(C5,4)=\"IEP \",\"IEP\",IF(LEFT(C5,3)=\"AP \",\"AP\",IF(LEFT(C5,6)=\"Email \",\"Email\",\"Other\")))))", "E": "IF(B5=\"\",\"\",IF(LOWER(K5)=\"[undated]\",\"Undated\",IF(IFERROR(AND(LEN(K5)=4,VALUE(K5)>=1901,VALUE(K5)<=2099,TEXT(VALUE(K5),\"0000\")=K5),FALSE),\"Year\",IF(IFERROR(AND(LEN(K5)=8,MID(K5,3,1)=\".\",MID(K5,6,1)=\".\",VALUE(LEFT(K5,2))>=0,VALUE(MID(K5,4,2))>=1,VALUE(MID(K5,4,2))<=12,VALUE(RIGHT(K5,2))>=1,VALUE(RIGHT(K5,2))<=31,MONTH(DATE(2000+VALUE(LEFT(K5,2)),VALUE(MID(K5,4,2)),VALUE(RIGHT(K5,2))))=VALUE(MID(K5,4,2)),DAY(DATE(2000+VALUE(LEFT(K5,2)),VALUE(MID(K5,4,2)),VALUE(RIGHT(K5,2))))=VALUE(RIGHT(K5,2))),FALSE),\"Exact\",IF(IFERROR(AND(LEN(K5)=5,MID(K5,3,1)=\".\",VALUE(LEFT(K5,2))>=0,VALUE(RIGHT(K5,2))>=1,VALUE(RIGHT(K5,2))<=12),FALSE),\"Month\",IF(IFERROR(AND(LEN(K5)=5,MID(K5,3,1)=\"-\",VALUE(LEFT(K5,2))>=0,VALUE(RIGHT(K5,2))>=0,MOD(VALUE(LEFT(K5,2))+1,100)=VALUE(RIGHT(K5,2))),FALSE),\"School Year\",\"Review\"))))))", "F": "IF(B5=\"\",\"\",IF(G5<>\"\",G5,IF(AND(E5=\"Review\",H5<>\"\"),TEXT(H5,\"mm/dd/yyyy\"),L5)))", "J": "IF(B5=\"\",\"\",IF(COUNTIF($B$5:$B$504,B5)>1,\"REVIEW: DUPLICATE FILENAME\",IF(AND(E5=\"Review\",H5=\"\"),\"REVIEW: DATE PREFIX\",IF(AND(E5=\"Review\",H5<>\"\"),\"OVERRIDE DATE\",\"OK\"))))", "K": "IF(B5=\"\",\"\",LEFT(IF(LOWER(RIGHT(B5,4))=\".pdf\",LEFT(B5,LEN(B5)-4),B5),FIND(\" \",IF(LOWER(RIGHT(B5,4))=\".pdf\",LEFT(B5,LEN(B5)-4),B5)&\" \")-1))", "L": "IF(B5=\"\",\"\",IF(E5=\"Year\",K5,IF(E5=\"Exact\",TEXT(DATE(2000+VALUE(LEFT(K5,2)),VALUE(MID(K5,4,2)),VALUE(RIGHT(K5,2))),\"mm/dd/yyyy\"),IF(E5=\"Month\",TEXT(DATE(2000+VALUE(LEFT(K5,2)),VALUE(RIGHT(K5,2)),1),\"mm/yyyy\"),IF(E5=\"School Year\",TEXT(2000+VALUE(LEFT(K5,2)),\"0000\")&\"-\"&TEXT(2000+VALUE(RIGHT(K5,2)),\"0000\"),IF(E5=\"Undated\",\"Undated\",\"REVIEW\"))))))", "M": "IF(B5=\"\",\"\",IF(E5=\"Year\",DATE(VALUE(K5),1,1)-0.375,IF(E5=\"Exact\",DATE(2000+VALUE(LEFT(K5,2)),VALUE(MID(K5,4,2)),VALUE(RIGHT(K5,2))),IF(E5=\"Month\",DATE(2000+VALUE(LEFT(K5,2)),VALUE(RIGHT(K5,2)),1)-0.25,IF(E5=\"School Year\",DATE(2000+VALUE(LEFT(K5,2)),12,31)+0.5,IF(E5=\"Undated\",DATE(9999,12,31),DATE(9998,12,31)))))))", "N": "IF(B5=\"\",\"\",IF(H5<>\"\",H5,M5))", "O": "IF(B5=\"\",\"\",IF(D5=\"IEP\",90,0))", "P": "IF(B5=\"\",\"\",IF(I5<>\"\",I5,O5))", "Q": "IF(B5=\"\",\"\",N5+(P5/100000)+(ROW()/100000000))", "R": "IF(B5=\"\",\"\",SUMPRODUCT(--($B$5:$B$504<>\"\"),--($Q$5:$Q$504<Q5))+1)", "S": "IF(B5=\"\",\"\",ROW()-4)"};
// Write calculated caches as well as ordinary Excel formulas, for immediate reimport.
export function buildPrepWorkbook(XLSX,manifest) {
  const wb=XLSX.utils.book_new(), records=manifest.sections, n=records.length, capacity=Math.max(500,n+100), last=capacity+4;
  const prep=XLSX.utils.aoa_to_sheet([
    ['prepIndex v3 — Student Records Preparation'],
    ['Paste filenames in A. Edit G:I and T:V as needed. Final mode preserves actual positions.'],
    ['Order mode','Final','Change B3 to Chronological to sort by dates. Final mode requires positions 1–N exactly once.'],
    ['Raw Path / Filename','Filename','Description','Document Type','Date Type','Display Date','Manual Display Override','Manual Sort Date','Manual Tie Priority','Status','Date Prefix','Auto Display','Auto Sort Anchor','Effective Sort Anchor','Auto Tie Priority','Effective Tie Priority','Sort Key (date anchor)','Chronological Rank','Original Row','Final Position','Document ID','Manual Description','Effective Order','Clean Path','Filename Stem'],
  ]);
  const partitionFields=[["Original Tab", "originalTabNumber"], ["Original Position", "originalPosition"], ["Volume", "volume"], ["Volume Position", "volumePosition"], ["Source Start Page", "sourceStartPage"], ["Source End Page", "sourceEndPage"], ["Source Tab Page", "sourceTabPage"], ["Output Start Page", "startPage"], ["Output End Page", "endPage"], ["Output Tab Page", "tabPage"], ["Page Count", "pageCount"], ["Original Filename", "originalFilename"], ["Volume Filename", "volumeFilename"], ["Filename provenance", "filenameProvenance"]];
  const hasPartition=records.some(r=>partitionFields.some(([,k])=>nonblank(r[k])));
  const colName=n=>{let s='';for(;n>=0;n=Math.floor(n/26)-1)s=String.fromCharCode(65+n%26)+s;return s;};
  const put=(sheet,addr,v,f,z)=>{if(!f&&!nonblank(v))return;sheet[addr]={t:typeof v==='number'?'n':'s',v:v??'',...(f?{f}:{}),...(z?{z}:{})};};
  const formula=(col,row)=>v2Formulas[col].replace(/\$504/g,`$${last}`).replace(/(?<!\$)([A-Z]+)5\b/g,`$1${row}`);
  for(let i=0;i<capacity;i++) {
    const r=i+5,a=records[i],val=(col,v,f,z)=>put(prep,`${col}${r}`,a?v:'',f,z);
    if(a&&hasPartition){partitionFields.forEach(([,k],j)=>put(prep,`${colName(25+j)}${r}`,a[k]??''));put(prep,`${colName(25+partitionFields.length)}${r}`,a.tabFilename);}
    if(a) for(const [col,v,z] of [['A',a.filename],['G',a.manualDisplay,'@'],['H',a.manualSort,'mm/dd/yyyy'],['I',a.manualTie],['T',a.order],['U',a.documentId],['V',a.manualDescription]]) put(prep,`${col}${r}`,v,null,z);
    val('X',a?.filename,`IF(A${r}="","",SUBSTITUTE(SUBSTITUTE(A${r},CHAR(34),""),"/",CHAR(92)))`);
    val('B',a?.filename,`IF(X${r}="","",IFERROR(MID(X${r},FIND(CHAR(1),SUBSTITUTE(X${r},CHAR(92),CHAR(1),LEN(X${r})-LEN(SUBSTITUTE(X${r},CHAR(92),""))))+1,LEN(X${r})),X${r}))`);
    val('Y',a?.filename.replace(/\.pdf$/i,''),`IF(B${r}="","",IF(LOWER(RIGHT(B${r},4))=".pdf",LEFT(B${r},LEN(B${r})-4),B${r}))`);
    val('K',a?.prefix,`IF(B${r}="","",LEFT(Y${r},FIND(" ",Y${r}&" ")-1))`);
    val('E',a?.dateType,formula('E',r));
    val('C',a?.description,`IF(B${r}="","",IF(V${r}<>"",V${r},SUBSTITUTE(SUBSTITUTE(TRIM(IF(E${r}="Review",Y${r},MID(Y${r},LEN(K${r})+1,32767))),"^",":"),"_","/")))`);
    val('D',a?.documentType,`IF(C${r}="","",IF(OR(C${r}="IEP NOM",LEFT(C${r},8)="IEP NOM "),"IEP NOM",IF(OR(C${r}="IEP",LEFT(C${r},4)="IEP "),"IEP",IF(OR(C${r}="AP",LEFT(C${r},3)="AP "),"AP",IF(OR(C${r}="Email",LEFT(C${r},6)="Email "),"Email","Other")))))`);
    val('L',a?.autoDisplay,formula('L',r).replace(`2000+VALUE(RIGHT(K${r},2))`,`2001+VALUE(LEFT(K${r},2))`));
    val('M',a?.autoAnchor,formula('M',r).replace('-0.5','-0.25'),'0.00');
    val('F',a?.date,`IF(B${r}="","",IF(G${r}<>"",IF(ISNUMBER(G${r}),IF(AND(G${r}>=1901,G${r}<=2099,G${r}=INT(G${r})),TEXT(G${r},"0"),TEXT(G${r},"mm/dd/yyyy")),G${r}),IF(AND(E${r}="Review",ISNUMBER(H${r})),TEXT(H${r},"mm/dd/yyyy"),L${r})))`);
    val('N',a?.sortAnchor,`IF(B${r}="","",IF(ISNUMBER(H${r}),H${r},M${r}))`,'0.00');
    val('O',a?.documentType==='IEP'?90:0,formula('O',r));
    val('P',a?.tiePriority,`IF(B${r}="","",IF(ISNUMBER(I${r}),I${r},O${r}))`);
    val('Q',a?.sortAnchor,`IF(B${r}="","",N${r})`,'0.00');
    const active=`($A$5:$A$${last}<>"")`,anchors=`$N$5:$N$${last}`,ties=`$P$5:$P$${last}`;
    val('R',a?.chronologicalRank,`IF(B${r}="","",1+SUMPRODUCT(--${active},--(${anchors}<N${r}))+SUMPRODUCT(--${active},--(${anchors}=N${r}),--(${ties}<P${r}))+SUMPRODUCT(--${active},--(${anchors}=N${r}),--(${ties}=P${r}),--(ROW(${anchors})<ROW())))`);
    val('S',i+1,`IF(B${r}="","",ROW()-4)`);
    const validPos=`AND(ISNUMBER(T${r}),T${r}=INT(T${r}),T${r}>=1,T${r}<=SUMPRODUCT(--${active}),COUNTIF($T$5:$T$${last},T${r})=1)`;
    val('W',a?.order,`IF(B${r}="","",IF($B$3="Chronological",R${r},IF(IFERROR(${validPos},FALSE),T${r},"")))`);
    const duplicate=`COUNTIF($B$5:$B$${last},SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(B${r},"~","~~"),"*","~*"),"?","~?"))>1`;
    const checks=[[duplicate,'REVIEW: DUPLICATE FILENAME'],[`C${r}=""`,'REVIEW: DESCRIPTION'],[`AND(H${r}<>"",NOT(IFERROR(AND(ISNUMBER(H${r}),H${r}=INT(H${r}),H${r}>=1,H${r}<=2958465),FALSE)))`,'REVIEW: SORT DATE'],[`AND(I${r}<>"",NOT(IFERROR(AND(ISNUMBER(I${r}),I${r}=INT(I${r}),ABS(I${r})<=999),FALSE)))`,'REVIEW: TIE PRIORITY'],[`AND($B$3<>"Chronological",W${r}="")`,'REVIEW: FINAL POSITION'],[`AND(E${r}="Review",NOT(ISNUMBER(H${r})))`,'REVIEW: DATE PREFIX']];
    let status=`IF(E${r}="Review","OVERRIDE DATE","OK")`;
    for(const [cond,msg] of checks.reverse())status=`IF(${cond},"${msg}",${status})`;
    val('J',a?.status,`IF(B${r}="","",${status})`);
  }
  if(hasPartition){partitionFields.forEach(([h],j)=>put(prep,`${colName(25+j)}4`,h));put(prep,`${colName(25+partitionFields.length)}4`,'Source Tab Filename');}
  prep['!ref']=`A1:${hasPartition?colName(25+partitionFields.length):'Y'}${last}`;
  prep['!cols']=[{wch:48},{wch:48},{wch:55},{wch:14},{wch:14},{wch:15},{wch:24},{wch:18},{wch:18},{wch:30},...Array.from({length:7},()=>({wch:17,hidden:true})),{wch:18},{wch:12,hidden:true},{wch:16},{wch:39},{wch:48},{wch:18,hidden:true},{wch:20,hidden:true},{wch:20,hidden:true}];
  if(hasPartition)prep['!cols'].push(...partitionFields.map(()=>({wch:22,hidden:true})),{wch:22,hidden:true});
  prep['!autofilter']={ref:`A4:W${last}`}; XLSX.utils.book_append_sheet(wb,prep,'Prep');
  const idx=XLSX.utils.aoa_to_sheet([['Word-ready Index Output'],['Copy B:C to Word. Resolve REVIEW rows; invalid final positions are omitted until fixed.'],['No.','Description','Date','Filename','Status','Source Row','Document ID','Chronological Rank']]);
  const man=XLSX.utils.aoa_to_sheet([['Binder Manifest — Exact Filename Order'],['Order','Filename','Description','Date','Status','Document ID','Chronological Rank','Tab Filename','Filename provenance']]);
  for(let i=0;i<capacity;i++){
    const r=i+4,m=i+3,a=records[i],order=i+1,match=`MATCH(${order},Prep!$W$5:$W$${last},0)`;
    put(idx,`A${r}`,a?order:'',`IFERROR(IF(ISNUMBER(${match}),${order},""),"")`);
    for(const [col,src,v] of [['B','C',a?.description],['C','F',a?.date],['D','B',a?.filename],['E','J',a?.status],['G','U',a?.documentId],['H','R',a?.chronologicalRank]])put(idx,`${col}${r}`,v??'',`IF(A${r}="","",IF(INDEX(Prep!$${src}$5:$${src}$${last},${match})="","",INDEX(Prep!$${src}$5:$${src}$${last},${match})))`);
    put(idx,`F${r}`,a?i+5:'',`IF(A${r}="","",${match}+4)`);
    for(const [col,src,v] of [['A','A',a?.order],['B','D',a?.filename],['C','B',a?.description],['D','C',a?.date],['E','E',a?.status],['F','G',a?.documentId],['G','H',a?.chronologicalRank]])put(man,`${col}${m}`,v??'',`IF('Index Output'!A${r}="","",'Index Output'!${src}${r})`);
    if(hasPartition){const tabcol=colName(25+partitionFields.length),lookup=`INDEX(Prep!$${tabcol}$5:$${tabcol}$${last},${match})`;put(man,`H${m}`,a?.tabFilename??'',`IF(A${m}="","",IF(${lookup}="","",${lookup}))`);}else if(a)put(man,`H${m}`,a.tabFilename);
    if(hasPartition)partitionFields.slice(0,-1).forEach(([,k],j)=>{const src=colName(25+j),col=colName(9+j);put(man,`${col}${m}`,a?.[k]??'',`IF(A${m}="","",IF(INDEX(Prep!$${src}$5:$${src}$${last},${match})="","",INDEX(Prep!$${src}$5:$${src}$${last},${match})))`);});
    const provenanceFallback=`IF(ISNUMBER(SEARCH("[Recovered TAB ",B${m})),"Reconstructed — original unknown","Source filename")`;
    const provenanceSrc=colName(25+partitionFields.length-1);
    const provenanceLookup=`INDEX(Prep!$${provenanceSrc}$5:$${provenanceSrc}$${last},${match})`;
    put(man,`I${m}`,a?(a.filenameProvenance||(/\[Recovered TAB \d+\]\.pdf$/i.test(a.filename)?'Reconstructed — original unknown':'Source filename')):'',`IF(B${m}="","",${hasPartition?`IF(${provenanceLookup}="",${provenanceFallback},${provenanceLookup})`:provenanceFallback})`);
  }
  idx['!ref']=`A1:K${capacity+3}`;
  if(hasPartition)partitionFields.slice(0,-1).forEach(([h],j)=>put(man,`${colName(9+j)}2`,h));
  man['!ref']=`A1:${hasPartition?colName(9+partitionFields.length-2):'I'}${capacity+2}`;
  idx['!cols']=[{wch:8},{wch:60},{wch:16},{wch:50},{wch:30},{wch:12},{wch:39},{wch:18},{wch:4},{wch:15},{wch:16}];man['!cols']=[{wch:8},{wch:50},{wch:60},{wch:16},{wch:30},{wch:39},{wch:18},{wch:30},{wch:36}];
  if(hasPartition)man['!cols'].push(...partitionFields.slice(0,-1).map(([h])=>({wch:h.includes('Filename')?48:18})));
  put(idx,'J1','Records');put(idx,'K1','Needs Review');put(idx,'J2',n,`SUMPRODUCT(--(Prep!$A$5:$A$${last}<>""))`);put(idx,'K2',records.filter(a=>/^REVIEW/.test(a.status)).length,`COUNTIF(Prep!$J$5:$J$${last},"REVIEW*")`);
  XLSX.utils.book_append_sheet(wb,idx,'Index Output');XLSX.utils.book_append_sheet(wb,man,'Binder Manifest');
  const rules=XLSX.utils.aoa_to_sheet([['prepIndex v3 — Rules'],['Input','Behavior'],['A','Paste paths or filenames; exports use filenames only.'],['B3','Final = explicit positions (T). Chronological = rank (R).'],['G:I','Manual display date, real Excel sort date, integer priority -999 to 999.'],['T:V','Final position, persistent document ID, manual description.'],['Dates','yy.mm.dd; yyyy (1901–2099) before January-only and exact January records; yy.mm before day 1; yy-yy between Dec and Jan; [undated] last.'],['IEP rule','IEP / IEP Amendment after other same-day records; IEP NOM separate.'],['Index Output','Copy B:C into Word. Resolve REVIEW statuses first.'],['Reimport','Recalculate and save in Excel after edits. Duplicate names or missing positions are rejected.'],['Capacity',capacity],['Revision state',manifest.state],['Source workbook',manifest.source],['Binder filename',manifest.binderFilename],['Mismatch override',manifest.validation.override?'Yes':'No'],['Audit','Change Log records this operation against imported manifest; not tamper-proof.']]);
  rules['!cols']=[{wch:28},{wch:100}];XLSX.utils.book_append_sheet(wb,rules,'Rules');
  const log=XLSX.utils.json_to_sheet(manifest.changes,{header:['at','operation','filename','documentId','previousPosition','newPosition','previousDescription','newDescription','previousDate','newDate','previousFilename','previousDocumentId']});log['!cols']=[{wch:26},{wch:20},{wch:50},{wch:39},{wch:18},{wch:18},{wch:45},{wch:45},{wch:16},{wch:16}];XLSX.utils.book_append_sheet(wb,log,'Change Log');
  const validation=XLSX.utils.aoa_to_sheet([['Revision validation'],['State',manifest.state],['Override',manifest.validation.override?'Yes':'No'],['Index verification',manifest.validation.indexPresent?(manifest.validation.indexChecked?(manifest.validation.indexMatches?'Matched':'Mismatch'):'Not reconciled (no completed index check)'):'No index supplied'],['Automatic index links suppressed',manifest.validation.automaticLinksSuppressed?'Yes':'No'],['Check','Position','Expected','Actual'],...(manifest.validation.issues||[]).map(x=>[x.check,x.position,x.expected,x.actual])]);validation['!cols']=[{wch:30},{wch:12},{wch:65},{wch:65}];XLSX.utils.book_append_sheet(wb,validation,'Validation');
  return wb;
}
