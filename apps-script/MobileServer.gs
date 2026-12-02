/** Optional private web app. See docs/mobile.md before enabling. */
function doGet() {
  fqMobileConfig_();
  return HtmlService.createHtmlOutputFromFile('Mobile').setTitle('前倒しキュー')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function fqMobileConfig_() {
  const p=PropertiesService.getScriptProperties();
  const owner=(p.getProperty('FQ_MOBILE_OWNER')||'').trim().toLowerCase();
  const id=(p.getProperty('FQ_MOBILE_SHEET_ID')||'').trim();
  if (p.getProperty('FQ_MOBILE_ENABLED')!=='true' || !owner || !/^[A-Za-z0-9_-]{8,120}$/.test(id)) throw new Error('Mobile access is not enabled.');
  if (Session.getActiveUser().getEmail().toLowerCase()!==owner ||
      Session.getEffectiveUser().getEmail().toLowerCase()!==owner) throw new Error('Mobile access is restricted.');
  return id;
}
function fqMobileSnapshot_() {
  const id=fqMobileConfig_();
  const sheet=SpreadsheetApp.openById(id);
  if (sheet.getId()!==id) throw new Error('Unexpected spreadsheet.');
  return fqSnapshot_(sheet);
}
function fqMobileChoices_(s) {
  const format=t=>Utilities.formatDate(new Date(t),s.zone,'HH:mm');
  const events=fqTodayRows_(s).slice(0,50);
  return {
    day:s.today, summary:fqSummary_(s), weekly:fqMobileWeekly_(s),
    events:events.map(e=>({title:e.title,when:e.allDay?'終日':format(e.start)+'–'+format(e.end),status:e.status,
      canStart:e.status==='scheduled' && !e.allDay && e.end>s.now,taskId:e.taskId})),
    resume:s.tasks.filter(t=>t.status==='open' && t.split && t.actual>0).slice(0,50)
      .map(t=>({id:t.id,title:t.title,actual:t.actual})),
    working:s.tasks.filter(t=>t.status==='working').map(t=>({id:t.id,title:t.title,split:t.split})),
  };
}
function fqMobileWeekly_(s) {
  // This is an optional, read-only panel. Its absence must not block task actions.
  try { return fqWeeklyReport_(s.ss,s.now); }
  catch (_) { return null; }
}
function fqMobileLoad() {
  return fqMobileChoices_(fqMobileSnapshot_());
}
function fqMobilePlan_(s,kind,id) {
  if (typeof id!=='string' || !/^[A-Z0-9-]{1,60}$/.test(id)) throw new Error('Choose a task.');
  const task=s.tasks.find(t=>t.id===id);
  if (!task) throw new Error('Task not found.');
  if (kind==='finish' || kind==='pause') {
    if (task.status!=='working') throw new Error('Task is no longer working.');
    return {signature:fqWorkingSignature_(s,kind==='finish'), message:(kind==='finish'?'完了: ':'中断: ')+task.title};
  }
  let choice;
  if (kind==='today') {
    const event=fqTodayRows_(s).slice(0,50).find(e=>e.taskId===id && e.status==='scheduled' && !e.allDay && e.end>s.now);
    if (!event) throw new Error('No linked event today.');
    choice={id,eventId:event.id,start:event.start,end:event.end,day:s.today};
  } else if (kind==='resume') {
    if (task.actual<=0) throw new Error('No interrupted segment.');
    choice={id,actual:task.actual};
  } else throw new Error('Unknown action.');
  const start=fqPlanStart_(s,choice,kind);
  if (!start) throw new Error('The task does not fit the available time.');
  const replacement=start.replacement?s.tasks.find(t=>t.id===start.replacement.taskId):null;
  return {start,signature:JSON.stringify([choice,task.title,task.actual,start.reason,replacement?.title,fqStartSignature_(start)]),
    message:(kind==='today'?'着手: ':'再開: ')+task.title+' / '+start.reason+
      (replacement?'\n元の枠に入れる作業: '+replacement.title:'')};
}
function fqMobilePreview(kind,id) {
  const s=fqMobileSnapshot_(), plan=fqMobilePlan_(s,kind,id);
  const token=Utilities.getUuid();
  CacheService.getUserCache().put('FQ_PREVIEW:'+token,JSON.stringify({
    kind,id,calendar:s.cal.getId(),sheet:s.ss.getId(),signature:plan.signature
  }),120);
  return {token,message:plan.message};
}
function fqMobileCommit(token) {
  fqMobileConfig_();
  if (typeof token!=='string' || !/^[a-f0-9-]{36}$/i.test(token)) throw new Error('Invalid preview.');
  return fqWithLock_(()=>{
    const cache=CacheService.getUserCache(), key='FQ_PREVIEW:'+token, raw=cache.get(key);
    if (!raw) throw new Error('Preview expired. Refresh and preview again.');
    cache.remove(key);
    const receipt=JSON.parse(raw), s=fqMobileSnapshot_(), plan=fqMobilePlan_(s,receipt.kind,receipt.id);
    if (receipt.calendar!==s.cal.getId() || receipt.sheet!==s.ss.getId() || receipt.signature!==plan.signature) {
      throw new Error('State changed. Refresh and preview again.');
    }
    if (plan.start) fqApplyStart_(s,plan.start);
    else fqApplyComplete_(s,receipt.kind==='finish');
    return {applied:true};
  });
}
