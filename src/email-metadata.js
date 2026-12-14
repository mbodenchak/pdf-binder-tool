// Email timestamps may be printed in either cell. Only normalize an explicit
// leading email timestamp or a date-cell suffix; never infer from subject text.
const clean=v=>String(v??'').replace(/\s+/g,' ').trim();
const pad=n=>String(n).padStart(2,'0');
const timePattern='(\\d{1,2})\\s*[:^]\\s*(\\d{2})(?:\\s*([ap])\\s*\\.?\\s*m\\.?)?';
const descPattern=new RegExp('^Email\\s+(?:@\\s*|at\\s+)'+timePattern+'(?=\\s|[-–—]|$)\\s*(?:[-–—]\\s*)?(.*)$','i');
const datePattern=new RegExp('^(\\d{1,2}\\s*/\\s*\\d{1,2}\\s*/\\s*\\d{2,4})\\s*(?:@\\s*|at\\s+)'+timePattern+'$','i');
function time(h,m,ampm){
  h=Number(h);m=Number(m);const suffix=ampm?.toLowerCase();
  if(h<0||h>23||m<0||m>59)return null;
  if(!suffix)return {value:`${pad(h)}:${pad(m)}`,notice:'',canonicalize:true};
  if(h>=1&&h<=12)return {value:`${pad(h%12+(suffix==='p'?12:0))}:${pad(m)}`,notice:'',canonicalize:false};
  // Only accept redundant meridiem when consistent with the 24-hour value.
  if((h===0&&suffix==='a')||(h>=13&&suffix==='p'))return {value:`${pad(h)}:${pad(m)}`,notice:`Normalized redundant meridiem: ${pad(h)}:${pad(m)} ${suffix}m → ${emailTimeLabel(`${pad(h)}:${pad(m)}`)}`,canonicalize:true};
  return null;
}
export function emailTimeLabel(v){const [h,m]=v.split(':').map(Number);return `${h%12||12}:${pad(m)}${h>=12?'pm':'am'}`;}
export function normalizeEmailMetadata(description,date){
  const d=clean(description), a=clean(date), result={description:d,date:a,time:'',subject:'',issue:'',notice:'',canonicalize:false};
  if(!/^Email(?:\s|$)/i.test(d))return result;
  const dm=d.match(descPattern), am=a.match(datePattern);
  const dt=dm?time(dm[1],dm[2],dm[3]):null, at=am?time(am[2],am[3],am[4]):null;
  if((dm&&!dt)||(am&&!at)||(!dm&&/^Email\s+(?:@|at\s+\d)/i.test(d))||(!am&&/\d\s*(?:@|at\s+)\s*\d/i.test(a)))return {...result,issue:'Invalid or conflicting email timestamp notation'};
  if(dt&&at&&dt.value!==at.value)return {...result,issue:'Conflicting email timestamps in Description and Date'};
  const t=dt?.value||at?.value;
  if(!t)return result;
  const subject=dm?dm[4].trim():d.replace(/^Email\s*/i,'').trim();
  return {description:`Email @ ${emailTimeLabel(t)}${subject?' - '+subject:''}`,date:am?am[1].replace(/\s/g,''):a,time:t,subject,issue:'',notice:[...new Set([dt?.notice,at?.notice].filter(Boolean))].join('; '),canonicalize:!!(dt?.canonicalize||at?.canonicalize)};
}
export function normalizeEmailRecord(record){
  const n=normalizeEmailMetadata(record.description,record.date);
  // Keep familiar existing description styles unless moving a date-cell time
  // or standardizing 24-hour notation. Retain source cells for review/audit.
  const changed=!n.issue&&!!n.time&&(n.date!==clean(record.date)||(n.canonicalize&&n.description!==clean(record.description)));
  const original=normalizeEmailMetadata(record.originalIndexDescription??record.description,record.originalIndexDate??record.date);
  const notice=n.notice||(!n.issue&&n.time&&n.time===original.time?original.notice:'');
  return {...record,...(changed?{originalIndexDescription:record.originalIndexDescription||record.description,originalIndexDate:record.originalIndexDate||record.date,description:n.description,date:n.date}:{}),emailTime:n.time||undefined,normalizationNotice:notice||undefined,...(n.issue?{metadataIssue:n.issue}:{})};
}
export function formatEmailIndexCells(record,style='description'){
  const n=normalizeEmailMetadata(record.description,record.date);
  if(n.issue||!n.time)return [record.description,record.date];
  return style==='date'?[`Email${n.subject?' '+n.subject:''}`,`${n.date}\n@ ${emailTimeLabel(n.time)}`]:[n.description,n.date];
}
