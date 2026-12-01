/** Project reservations, not task placement. Input dates and times are local to the connected calendar. */
var FQFrames = (() => {
  const DAY=86400000;
  function date(value) {
    if (typeof value!=='string' || !/^20\d\d-\d\d-\d\d$/.test(value)) throw new Error('Use YYYY-MM-DD.');
    const t=Date.parse(value+'T00:00:00Z');
    if (!Number.isFinite(t) || new Date(t).toISOString().slice(0,10)!==value) throw new Error('Invalid date.');
    return t;
  }
  function minutes(v) {
    if (typeof v!=='string' || !/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(v)) throw new Error('Use HH:mm.');
    return Number(v.slice(0,2))*60+Number(v.slice(3));
  }
  function plan(input,rules,events,localTime,now) {
    const from=date(input.from), to=date(input.to);
    const days=String(input.weekdays).split(',').map(x=>x.trim());
    const selections=String(input.rules).split(',').map(x=>x.trim());
    const project=typeof input.project==='string'?input.project.trim():'';
    if (from>to || (to-from)/DAY>=62 || !project || project.length>100 || /[\r\n]/.test(project) ||
        !days.every(d=>/^[0-6]$/.test(d)) || new Set(days).size!==days.length || !['skip','allow','abort'].includes(input.policy) ||
        !selections.every(x=>/^[A-Z0-9-]{1,40}$/.test(x)) || new Set(selections).size!==selections.length) throw new Error('Invalid frame request.');
    const startMinutes=minutes(input.start), endMinutes=minutes(input.end);
    if (endMinutes<=startMinutes) throw new Error('End must follow start on the same day.');
    const selected=new Map();
    for (const id of selections) {
      const matches=rules.filter(r=>r.id===id && r.enabled===true && r.project===project);
      if (matches.length!==1) throw new Error('Select one enabled rule for each month.');
      const r=matches[0], allowed=String(r.weekdays).split(',').map(x=>x.trim());
      if (!/^20\d\d-(?:0[1-9]|1[0-2])$/.test(r.month) || selected.has(r.month) ||
          !days.every(d=>allowed.includes(d)) || startMinutes<minutes(r.start) || endMinutes>minutes(r.end)) {
        throw new Error('Requested weekdays/time do not fit the selected monthly rule.');
      }
      selected.set(r.month,r);
    }
    const touchedMonths=new Set();
    const rows=[];
    const title='【プロジェクト枠】'+project;
    for(let n=from;n<=to;n+=DAY) {
      const d=new Date(n), key=d.toISOString().slice(0,10), month=key.slice(0,7);
      touchedMonths.add(month);
      if (!days.includes(String(d.getUTCDay()))) continue;
      const r=selected.get(month);
      if (!r) throw new Error('Select one enabled rule for each month.');
      const start=localTime(key,input.start),end=localTime(key,input.end);
      if (!Number.isFinite(start) || !Number.isFinite(end) || start>=end) throw new Error('Invalid local time.');
      const overlap=events.filter(e=>e.start<end && start<e.end);
      const same=overlap.some(e=>e.title===title && e.start===start && e.end===end);
      const conflict=overlap.some(e=>e.title!==title || e.start!==start || e.end!==end);
      const status=start<=now?'past':same?'duplicate':conflict?'conflict':'ready';
      rows.push({date:key,start,end,title,rule:r.id,status,
        conflicts:conflict?overlap.filter(e=>e.title!==title || e.start!==start || e.end!==end)
          .map(e=>[e.title,e.start,e.end]).sort():[]});
    }
    if (touchedMonths.size!==selected.size || [...touchedMonths].some(m=>!selected.has(m))) throw new Error('Select one enabled rule for each month.');
    return {rows,blocked:input.policy==='abort' && rows.some(r=>r.status==='conflict'),
      policy:input.policy};
  }

  function apply(plan, create, record) {
    if (plan.blocked) throw new Error('No events created: conflict policy is abort.');
    const counts={created:0,skipped:0,failed:0,unprocessed:0};
    let stopped=false;
    for (const row of plan.rows) {
      if (stopped) { counts.unprocessed++; record(row,'unprocessed',''); continue; }
      if (row.status!=='ready' && !(row.status==='conflict' && plan.policy==='allow')) {
        counts.skipped++; record(row,row.status,''); continue;
      }
      let id;
      try { id=create(row); }
      catch (_) { stopped=true; counts.failed++; record(row,'failed','');continue; }
      counts.created++;record(row,'created',id);
    }
    return counts;
  }
  return {plan,apply};
})();

const FQ_FRAME_REQUEST='FQ Frame Request';
const FQ_FRAME_RULES='FQ Frame Rules';
const FQ_FRAME_LOG='FQ Frame Log';
const FQ_FRAME_COLUMNS=['id','enabled','project','month','weekdays','start','end'];
const FQ_FRAME_LOG_COLUMNS=['timestamp','date','rule','start','end','result','eventId'];

function fqInitProjectFrames() {
  fqWithLock_(()=>{
    const s=fqSnapshot_();
    if ([FQ_FRAME_REQUEST,FQ_FRAME_RULES,FQ_FRAME_LOG].some(n=>s.ss.getSheetByName(n))) {
      throw new Error('Existing frame sheets will not be overwritten.');
    }
    const month=s.today.slice(0,7);
    const req=s.ss.insertSheet(FQ_FRAME_REQUEST);
    req.getRange('B1:B7').setNumberFormat('@');
    req.getRange('A1:B7').setValues([
      ['project','展示会'],['from',month+'-01'],['to',month+'-28'],['weekdays','1,3'],
      ['start','10:00'],['end','11:00'],['rules','DEMO'],
    ]);
    req.getRange('A8:B8').setValues([['policy','skip']]);
    const rules=s.ss.insertSheet(FQ_FRAME_RULES);
    rules.getRange('D:F').setNumberFormat('@');
    rules.getRange('G:G').setNumberFormat('@');
    rules.getRange('A1:G2').setValues([FQ_FRAME_COLUMNS,['DEMO',true,'展示会',month,'1,2,3,4,5','09:00','17:00']]);
    s.ss.insertSheet(FQ_FRAME_LOG).getRange('A1:G1').setValues([FQ_FRAME_LOG_COLUMNS]);
  });
}
function fqFrameDate_(day,time,zone) {
  const pattern='yyyy-MM-dd HH:mm', text=day+' '+time;
  const d=Utilities.parseDate(text,zone,pattern), t=d.getTime();
  if (Utilities.formatDate(d,zone,pattern)!==text ||
      [15,30,45,60,90,120].some(n=>[t-n*60000,t+n*60000].some(v=>Utilities.formatDate(new Date(v),zone,pattern)===text))) {
    throw new Error('Choose an unambiguous local time.');
  }
  return t;
}
function fqFrameSnapshot_(s) {
  const req=s.ss.getSheetByName(FQ_FRAME_REQUEST), ruleSheet=s.ss.getSheetByName(FQ_FRAME_RULES);
  const log=s.ss.getSheetByName(FQ_FRAME_LOG);
  if (!req || !ruleSheet || !log || log.getRange('A1:G1').getDisplayValues()[0].join('|')!==FQ_FRAME_LOG_COLUMNS.join('|')) {
    throw new Error('Initialize the project-frame sheets.');
  }
  const input=Object.fromEntries(req.getRange('A1:B8').getDisplayValues().map(([k,v])=>[k.trim(),v.trim()]));
  const all=ruleSheet.getDataRange().getDisplayValues();
  if (all.shift().join('|')!==FQ_FRAME_COLUMNS.join('|') || all.length>100) throw new Error('Check rule columns and limit of 100.');
  const rules=all.filter(r=>r.some(Boolean)).map(([id,enabled,project,month,weekdays,start,end])=>(
    {id,enabled:enabled.toLowerCase()==='true',project,month,weekdays,start,end}));
  const local=(d,t)=>fqFrameDate_(d,t,s.zone);
  const first=FQFrames.plan(input,rules,[],local,s.now);
  const events=first.rows.length?s.cal.getEvents(new Date(first.rows[0].start),new Date(first.rows.at(-1).end)).map(e=>({
    title:e.getTitle(),start:e.getStartTime().getTime(),end:e.getEndTime().getTime()
  })):[];
  return {plan:FQFrames.plan(input,rules,events,local,s.now),log};
}
function fqFrameText_(s,p) {
  const labels={ready:'作成候補',duplicate:'重複のため除外',conflict:p.policy==='allow'?'重複予定あり・作成候補':'重複予定あり',past:'開始済みのため除外'};
  const lines=p.rows.map(r=>r.date+' '+Utilities.formatDate(new Date(r.start),s.zone,'HH:mm')+
    '–'+Utilities.formatDate(new Date(r.end),s.zone,'HH:mm')+' '+labels[r.status]+
    (r.conflicts.length?'（衝突 '+r.conflicts.length+' 件）':''));
  return (p.rows[0]?.title || '対象の曜日がありません。')+'\n'+lines.join('\n')+
    (p.blocked?'\n衝突のため全件中止します。':'');
}
function fqPreviewProjectFrames() {
  const s=fqSnapshot_(), p=fqFrameSnapshot_(s).plan;
  SpreadsheetApp.getUi().alert(fqFrameText_(s,p));
}
function fqApplyProjectFrames() {
  const source=fqSnapshot_(), before=fqFrameSnapshot_(source).plan;
  if (before.blocked || !before.rows.some(r=>r.status==='ready' || (r.status==='conflict' && before.policy==='allow'))) {
    return SpreadsheetApp.getUi().alert(fqFrameText_(source,before));
  }
  if (!fqConfirm_(fqFrameText_(source,before))) return;
  const out=fqWithLock_(()=>{
    const s=fqSnapshot_(), {plan,log}=fqFrameSnapshot_(s);
    if (s.cal.getId()!==source.cal.getId() || JSON.stringify(plan)!==JSON.stringify(before)) {
      throw new Error('Frame plan changed. Preview again.');
    }
    const logText=x=>/^[=+\-@]/.test(x)?"'"+x:x;
    return FQFrames.apply(plan,r=>{
      const start=new Date(r.start),end=new Date(r.end);
      const existing=s.cal.getEvents(start,end);
      const conflicts=existing.map(e=>[e.getTitle(),e.getStartTime().getTime(),e.getEndTime().getTime()]).sort();
      if (JSON.stringify(conflicts)!==JSON.stringify(r.conflicts)) throw new Error('Calendar changed after checking.');
      return s.cal.createEvent(r.title,start,end).getId();
    },(r,result,eventId)=>{
      log.appendRow([new Date(),r.date,r.rule,new Date(r.start),new Date(r.end),result,logText(String(eventId))]);
    });
  });
  SpreadsheetApp.getUi().alert('作成 '+out.created+' 件／除外 '+out.skipped+' 件／失敗 '+out.failed+' 件／未処理 '+out.unprocessed+' 件');
}
