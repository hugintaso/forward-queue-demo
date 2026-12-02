/* Portable Sheets/Calendar adapter. Never uses the default calendar. */
const FQ_TASKS = 'FQ Tasks';
const FQ_HEADER = ['id','title','project','status','due','priority','minutes','actual','split','device','after','pauseUntil','eventId','start'];
const FQ_DASHBOARD = 'FQ Dashboard';
const FQ_SLOT_HEADER = ['start','end','device'];
const FQ_CALENDAR = 'FQ Portfolio Sandbox';
const FQ_OWNER_TAG = 'forward-queue-owner';
const FQ_TASK_TAG = 'forward-queue-task';
const FQ_ALL_PROJECTS = '指定なし';
const FQ_RECOVERY_DELAY = 60 * 60000;

function onOpen() {
  const menu=SpreadsheetApp.getUi().createMenu('前倒しキュー（検証用）')
    .addItem('架空のサンプルを用意', 'fqSeed')
    .addItem('専用カレンダーを接続', 'fqConnect')
    .addItem('PC版のプロジェクト選択欄を追加', 'fqSetupProjectFilter')
    .addItem('週間実績を初期設定', 'fqSetupWeeklyReport')
    .addSeparator().addItem('次の候補をプレビュー', 'fqPreview')
    .addItem('今日の予定とタスクの状態を確認', 'fqTodayTimeline')
    .addItem('今日の予定から着手する', 'fqStartFromToday')
    .addItem('候補を着手・前倒し', 'fqStart')
    .addItem('本日期限・期限超過から着手', 'fqStartFromDue')
    .addItem('作業中を完了（すぐ実行）', 'fqFinishNow')
    .addItem('作業を完了（確認あり）', 'fqFinish')
    .addItem('分割作業を中断', 'fqPauseSegment')
    .addItem('中断した作業を再開', 'fqResumeSegment')
    .addItem('休憩を記録', 'fqRest')
    .addItem('月間配置プレビュー', 'fqMonthlyPreview')
    .addItem('月間配置を適用', 'fqMonthlyApply')
    .addItem('架空の月次ルールからタスクを生成', 'fqGenerateSampleRecurring');
  if (typeof fqInitProjectFrames==='function') menu.addSeparator()
    .addItem('プロジェクト枠の設定シートを作成', 'fqInitProjectFrames')
    .addItem('プロジェクト枠の一括作成をプレビュー', 'fqPreviewProjectFrames')
    .addItem('プロジェクト枠を一括作成', 'fqApplyProjectFrames');
  menu.addToUi();
}

function fqSeed() {
  fqWithLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if ([FQ_TASKS,FQ_DASHBOARD,'FQ Slots',FQ_COMPLETION_LOG].some(n=>ss.getSheetByName(n))) throw new Error('Existing FQ sheets were not changed. Start in a new spreadsheet.');
    const tasks = ss.insertSheet(FQ_TASKS);
    tasks.getRange('E:E').setNumberFormat('@');
    tasks.getRange('L:L').setNumberFormat('@');
    const rows = [
      ['DEMO-A','資料を送付','展示会','open','','high',15,0,false,'any','','','',null],
      ['DEMO-B','送付記録を整理','展示会','prerequisite','','normal',10,0,false,'any','DEMO-A','','',null],
      ['DEMO-C','回答を確認','展示会','external','','normal',10,0,false,'any','','','',null],
      ['DEMO-D','展示リストを点検','広報','open','','normal',60,0,true,'any','','','',null],
    ];
    tasks.getRange(1,1,rows.length+1,FQ_HEADER.length).setValues([FQ_HEADER,...rows.map(r=>r.map(v=>v===null?'':v))]);
    const dashboard = ss.insertSheet(FQ_DASHBOARD);
    dashboard.getRange('A1:B9').setValues([
      ['接続する専用カレンダーID',''],
      ['今使える機器（B8の分類から選択）','any'],
      ['空きの判定（free または windows）','free'],
      ['作業枠の予定名の先頭（windows のみ）',''],
      ['切り替え用の余白（分）',10],
      ['作業枠の刻み（分リスト、または exact）','5,10,15,30,45,60,90,120'],
      ['前倒しで空いた元の枠を補充する（TRUE/FALSE）',true],
      ['機器の分類（カンマ区切り。any 必須）','any,phone'],
      ['休憩の上限（分）',10],
    ]);
    ss.insertSheet('FQ Slots').getRange('A1:C1').setValues([FQ_SLOT_HEADER]);
    fqInstallProjectFilter_(dashboard);
    fqInstallWeeklyReport_(ss,dashboard);
  });
}

// B8 in this portable schema already configures devices. Keep it intact.
function fqSetupProjectFilter() {
  fqWithLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), dash = ss.getSheetByName(FQ_DASHBOARD);
    if (!dash || !ss.getSheetByName(FQ_TASKS)) throw new Error('Run sample setup first.');
    fqInstallProjectFilter_(dash);
  });
}
function fqInstallProjectFilter_(dash) {
  const row = dash.getRange('A10:B10'), [label, current] = row.getValues()[0];
  const source = dash.getRange('D2:D');
  if (label === 'プロジェクト指定（次の候補のみ）') return;
  if (label !== '' || current !== '' || !source.isBlank()) throw new Error('Expected empty A10:B10 and D2:D.');
  dash.getRange('D2').setFormula('={"指定なし";IFERROR(SORT(UNIQUE(FILTER(\'FQ Tasks\'!C2:C,\'FQ Tasks\'!C2:C<>"",\'FQ Tasks\'!C2:C<>"指定なし"))),"")}');
  dash.getRange('B10').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(source,true).setAllowInvalid(false).build());
  row.setValues([['プロジェクト指定（次の候補のみ）',FQ_ALL_PROJECTS]]);
}
function fqProjectFilter_(s) {
  const value = String(s.ss.getSheetByName(FQ_DASHBOARD).getRange('B10').getValue());
  if (!value || value === FQ_ALL_PROJECTS) return null;
  if (!s.tasks.some(t=>t.project===value)) throw new Error('Select a current project or 指定なし.');
  return value;
}

function fqConnect() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(FQ_DASHBOARD);
  if (!sheet) throw new Error('Run sample setup first.');
  const before = String(sheet.getRange('B1').getValue()).trim();
  if (!before) throw new Error('Set the ID of a newly created secondary calendar named ' + FQ_CALENDAR + ' in FQ Dashboard!B1.');
  const cal = CalendarApp.getCalendarById(before);
  if (!cal || cal.getName() !== FQ_CALENDAR || !cal.isOwnedByMe() || before === CalendarApp.getDefaultCalendar().getId()) {
    throw new Error('Only a self-owned secondary sandbox calendar can be connected.');
  }
  PropertiesService.getScriptProperties().setProperty('FQ_CONNECTED_ID',before);
  SpreadsheetApp.getUi().alert('専用カレンダーを確認しました。イベントは作成していません。');
}

/* Menus run on a deliberate click. The optional clock handler is never installed by code. */
function fqPreview() {
  const s = fqSnapshot_();
  const query = fqSummary_(s,fqProjectFilter_(s));
  SpreadsheetApp.getUi().alert(query);
}
function fqTodayRows_(s) {
  const states = new Map(s.tasks.map(task=>[task.id,task]));
  return s.cal.getEventsForDay(new Date(s.now)).map(raw=>{
    const event = fqEvent_(raw,s.owner,s.policy);
    const task = states.get(event.taskId);
    const linked = task && task.eventId === event.id;
    const title = String(raw.getTitle()).replace(/[\r\n\t]+/g,' ').slice(0,120);
    return {...event,title,status:linked ? task.status : null};
  }).sort((a,b)=>Number(b.allDay)-Number(a.allDay) || a.start-b.start || a.end-b.end || a.id.localeCompare(b.id));
}
function fqTodayTimeline() {
  const s = fqSnapshot_(), rows = fqTodayRows_(s);
  const format = time=>Utilities.formatDate(new Date(time),s.zone,'HH:mm');
  const lines = rows.slice(0,50).map(e=>(e.allDay?'終日':format(e.start)+'–'+format(e.end))+
    ' '+e.title+(e.status?' ['+e.status+']':''));
  if (rows.length>50) lines.push('ほか '+(rows.length-50)+' 件');
  SpreadsheetApp.getUi().alert('今日の予定 '+s.today,lines.join('\n')||'予定はありません。',SpreadsheetApp.getUi().ButtonSet.OK);
}
function fqChooseRow_(title, rows) {
  if (!rows.length) return null;
  const ui = SpreadsheetApp.getUi(), shown = rows.slice(0,50);
  const result = ui.prompt(title,shown.map((r,i)=>(i+1)+'. '+r.label).join('\n')+
    '\n\n番号を入力してください。',ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton()!==ui.Button.OK) return null;
  const input = result.getResponseText().trim();
  if (!/^[1-9][0-9]?$/.test(input) || !shown[Number(input)-1]) throw new Error('Choose a displayed number.');
  return shown[Number(input)-1];
}
function fqStartFromToday() {
  const s = fqSnapshot_();
  const options = fqTodayRows_(s).filter(e=>e.status==='scheduled' && !e.allDay && e.end>s.now)
    .map(e=>({id:e.taskId,eventId:e.id,start:e.start,end:e.end,day:s.today,
      label:Utilities.formatDate(new Date(e.start),s.zone,'HH:mm')+' '+e.title}));
  if (!options.length) return SpreadsheetApp.getUi().alert('着手できる当日の連携予定はありません。');
  const choice = fqChooseRow_('今日の予定から着手',options);
  if (choice) fqStartChecked_(choice,'today');
}
function fqResumeSegment() {
  const s = fqSnapshot_();
  const options = s.tasks.filter(t=>t.status==='open' && t.split && t.actual>0)
    .map(t=>({id:t.id,actual:t.actual,label:t.id+' '+t.title+'（実績 '+t.actual+'分）'}));
  if (!options.length) return SpreadsheetApp.getUi().alert('再開できる分割作業はありません。');
  const choice = fqChooseRow_('中断した作業を再開',options);
  if (choice) fqStartChecked_(choice,'resume');
}
function fqDueRows_(s) {
  return s.tasks.filter(t=>t.status!=='done' && t.due && t.due<=s.today)
    .sort((a,b)=>a.due.localeCompare(b.due) || a.id.localeCompare(b.id));
}
function fqStartFromDue() {
  const s = fqSnapshot_(), due = fqDueRows_(s), busy = s.tasks.some(t=>t.status==='working');
  const rows = due.slice(0,50).map(t=>{
    let canStart = false;
    if (!busy) {
      try { canStart = !!fqPlanStart_(s,{id:t.id,due:t.due},'due'); }
      catch (e) { if (e.message!=='scheduled event changed') throw e; }
    }
    const label = (t.due<s.today?'超過':'本日')+' '+t.due+' '+t.title+' ['+t.project+']';
    return {id:t.id,due:t.due,label,canStart};
  });
  const ui = SpreadsheetApp.getUi();
  if (!rows.length) return ui.alert('本日期限・期限超過の未完了タスクはありません。');
  const shown = rows, option = shown.filter(r=>r.canStart);
  if (!option.length) return ui.alert('本日期限・期限超過',
    shown.map(r=>r.label+'（着手不可）').join('\n')+(due.length>50?'\nほか '+(due.length-50)+' 件':''),ui.ButtonSet.OK);
  const lines = shown.map(r=>(r.canStart?(option.indexOf(r)+1)+'. ':'')+r.label+(r.canStart?'':'（着手不可）'));
  const result = ui.prompt('本日期限・期限超過',lines.join('\n')+
    (due.length>50?'\nほか '+(due.length-50)+' 件':'')+'\n\n着手する番号を入力してください。',ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton()!==ui.Button.OK) return;
  const input = result.getResponseText().trim();
  if (!/^[1-9][0-9]?$/.test(input) || !option[Number(input)-1]) throw new Error('Choose a displayed number.');
  fqStartChecked_(option[Number(input)-1],'due');
}
function fqStart() {
  fqStartChecked_(null,'next');
}
function fqPlanStart_(s,choice,mode) {
    const args=fqStartInput_(s);
    if (mode==='next') args[2].project=fqProjectFilter_(s);
    if (choice) {
      const task=s.tasks.find(t=>t.id===choice.id);
      if (!task) return null;
      if (mode==='due' && (!task.due || task.due!==choice.due || task.due>s.today)) return null;
      if (mode==='today' && (s.today!==choice.day || task.eventId!==choice.eventId ||
          !fqTodayRows_(s).some(e=>e.id===choice.eventId && e.taskId===choice.id &&
            e.status==='scheduled' && e.start===choice.start && e.end===choice.end))) return null;
      if (mode==='resume' && (task.status!=='open' || !task.split || task.actual!==choice.actual)) return null;
      args[2].taskId=choice.id;
    }
    return FQ.startTask(...args);
}
function fqStartSignature_(p) {
  return p && JSON.stringify([p.action.kind,p.action.taskId,p.action.eventId,p.action.oldEnd,
    p.action.end-p.action.start,p.replacement?.taskId,p.replacement?.start,p.replacement?.end]);
}
function fqApplyStart_(s,after) {
  fqApplyAssignment_(s,after.action,'working');
  if (after.replacement) fqApplyAssignment_(s,after.replacement,'scheduled');
}
function fqStartChecked_(choice,mode) {
  const source = fqSnapshot_(), project = mode==='next' ? fqProjectFilter_(source) : null;
  const before = fqPlanStart_(source,choice,mode);
  if (!before) return SpreadsheetApp.getUi().alert('現在の条件に合うタスクがありません。');
  if (!fqConfirm_('採用: ' + before.action.taskId + ' / ' + before.reason +
      (before.replacement ? '\n元枠の補充: ' + before.replacement.taskId : ''))) return;
  fqWithLock_(() => {
    const s = fqSnapshot_();
    const after = fqPlanStart_(s,choice,mode);
    if (source.cal.getId()!==s.cal.getId() || (mode==='next' && project!==fqProjectFilter_(s)) || fqStartSignature_(before) !== fqStartSignature_(after)) throw new Error('Candidate changed. Preview again.');
    fqApplyStart_(s,after);
  });
}
function fqFinishNow() {
  fqWithLock_(() => {
    const s = fqSnapshot_();
    fqWorkingSignature_(s,true);
    fqApplyComplete_(s,true);
  });
}
function fqFinish() { fqComplete_(true); }
function fqPauseSegment() { fqComplete_(false); }

function fqWorkingSignature_(s,done) {
  const working=s.tasks.filter(t=>t.status==='working');
  if (working.length!==1) throw new Error('Exactly one working task is required.');
  const task=working[0];
  if (!done && !task.split) throw new Error('Only split tasks can be paused.');
  const e=fqOwnedEvent_(s,task.eventId,task.id);
  return JSON.stringify([task.id,task.eventId,task.actual,task.title,e.getStartTime().getTime(),e.getEndTime().getTime()]);
}
function fqComplete_(done) {
  const before=fqSnapshot_(), signature=fqWorkingSignature_(before,done);
  if (!fqConfirm_(done ? '作業を完了し、後続の前工程待ちを判定します。' : '分割作業の実績のみ記録します。')) return;
  fqWithLock_(() => {
    const s = fqSnapshot_();
    if (before.cal.getId()!==s.cal.getId() || fqWorkingSignature_(s,done)!==signature) {
      throw new Error('The working segment changed. Preview again.');
    }
    fqApplyComplete_(s,done);
  });
}
function fqApplyComplete_(s,done) {
    const task=s.tasks.find(t=>t.status==='working');
    const ev=fqOwnedEvent_(s,task.eventId,task.id);
    const start = ev.getStartTime();
    const end = new Date(s.now);
    if (end <= start) throw new Error('No elapsed time.');
    const next = FQ.finishTask(s.tasks,task.id,Math.floor((end-start)/60000),done);
    const overlaps = end.getTime() > ev.getEndTime().getTime() &&
      s.cal.getEvents(ev.getEndTime(),end).some(e=>e.getId()!==ev.getId() &&
        !e.isAllDayEvent() && !['work-window','transparent'].includes(fqKind_(e,s.owner,s.policy)));
    // Do not extend an event into another event. Actual task time is still recorded.
    if (!overlaps) ev.setTime(start,end);
    next.forEach((t,i)=>{
      if (t===s.tasks[i]) return;
      const sheet = s.sheet, row = s.tasks[i].row;
      if (t.id===task.id) {
        sheet.getRange(row,8).setValue(t.actual);
        sheet.getRange(row,13,1,2).clearContent();
      }
      sheet.getRange(row,4).setValue(t.status);
    });
    if (done) fqRecordWeeklyCompletion_(s,end,next.find(t=>t.id===task.id).actual);
}
// Optional clock trigger, configured explicitly in the Apps Script editor.
function fqRecoverForgottenCompletion() {
  return fqWithLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('A bound Forward Queue spreadsheet is required.');
    const dash = ss.getSheetByName(FQ_DASHBOARD);
    if (!dash || dash.getRange('B11').getValue()!==true) return false;
    const s = fqSnapshot_(ss), working = s.tasks.filter(t=>t.status==='working');
    if (working.length!==1) return false;
    const task = working[0], ev = task.eventId && s.cal.getEventById(task.eventId);
    if (!ev || ev.getId()!==task.eventId || ev.getTag(FQ_OWNER_TAG)!==s.owner ||
        ev.getTag(FQ_TASK_TAG)!==task.id || ev.isRecurringEvent() || ev.isAllDayEvent()) return false;
    const start = ev.getStartTime().getTime(), end = ev.getEndTime().getTime();
    if (!Number.isFinite(task.start) || !Number.isFinite(start) || !Number.isFinite(end) ||
        Math.floor(task.start/1000)!==Math.floor(start/1000) || end<=start || s.now-end<FQ_RECOVERY_DELAY) return false;
    const next = FQ.finishTask(s.tasks,task.id,Math.floor((end-start)/60000),true);
    const completed = next.find(t=>t.id===task.id);
    // Change state, actual time, and linkage together; retries cannot add time twice.
    const row = s.sheet.getRange(task.row,4,1,11), values = row.getValues()[0];
    const formulas = row.getFormulas()[0];
    const preserved = values.map((v,i)=>formulas[i] || (typeof v==='string' && v.startsWith('=') ? "'"+v : v));
    preserved[0]=completed.status; preserved[4]=completed.actual; preserved[9]=''; preserved[10]='';
    row.setValues([preserved]);
    next.forEach((t,i)=>{
      if (t.id!==task.id && t!==s.tasks[i]) s.sheet.getRange(t.row,4).setValue(t.status);
    });
    fqRecordWeeklyCompletion_(s,end,completed.actual);
    return true;
  });
}
function fqRest() {
  if (!fqConfirm_('設定した上限の範囲で、専用カレンダーの空き枠に休憩を記録します。')) return;
  fqWithLock_(() => {
    const s = fqSnapshot_();
    if (s.tasks.some(t=>t.status==='working')) throw new Error('Finish or pause the task first.');
    const free = FQ.availability(s.now,s.horizon,s.events,s.policy.buffer,s.policy);
    if (free.minutes < 5) throw new Error('No break slot.');
    const e = s.cal.createEvent('【休憩】',new Date(s.now),new Date(s.now+Math.min(s.policy.maxRest,free.minutes)*60000));
    e.setTag(FQ_OWNER_TAG,s.owner);
    e.setTag('forward-queue-kind','break');
  });
}
function fqMonthlyPreview() {
  const s = fqSnapshot_();
  SpreadsheetApp.getUi().alert(fqDescribePlan_(s, fqMonthlyPlan_(s)));
}
function fqMonthlyApply() {
  const before = fqSnapshot_(), plan = fqMonthlyPlan_(before);
  if (!plan.length || !fqConfirm_(fqDescribePlan_(before,plan))) return;
  fqWithLock_(() => {
    const current = fqSnapshot_(), rebuilt = fqMonthlyPlan_(current);
    if (JSON.stringify(plan)!==JSON.stringify(rebuilt)) throw new Error('Plan changed. Preview again.');
    rebuilt.forEach(item=>fqApplyAssignment_(current,item,'scheduled'));
  });
}
function fqGenerateSampleRecurring() {
  if (!fqConfirm_('当月の架空の定期タスクを1件追加します。')) return;
  fqWithLock_(() => {
    const s = fqSnapshot_(), [year,month] = s.today.split('-').map(Number);
    const rules = [{enabled:true,id:'DEMO-MONTHLY',day:31,task:{title:'展示用の素材リストを確認',
      project:'展示会',priority:'normal',minutes:15,device:'any',split:false}}];
    const tasks = FQ.makeMonthlyTasks(rules,s.tasks,year,month);
    tasks.forEach(t=>s.sheet.appendRow([t.id,t.title,t.project,t.status,t.due,t.priority,t.minutes,0,t.split,t.device,'','','','']));
  });
}
function fqDescribePlan_(s,result) {
  return result.map(x=>x.taskId+'  '+Utilities.formatDate(new Date(x.start),s.zone,'yyyy-MM-dd HH:mm')+'  '+Math.round((x.end-x.start)/60000)+'分').join('\n') || '配置候補なし';
}
function fqMonthlyPlan_(s) {
  const slotSheet = s.ss.getSheetByName('FQ Slots');
  const raw = slotSheet.getDataRange().getValues();
  if (raw.shift().join('|')!==FQ_SLOT_HEADER.join('|')) throw new Error('Unexpected slot columns.');
  const slots = raw.filter(r=>r[0]).map(([start,end,device])=>{
    if (!(start instanceof Date) || !(end instanceof Date) || end <= start ||
        end.getTime()-start.getTime()>86400000 || (device && !s.policy.devices.includes(device))) {
      throw new Error('Slots require start and end date-time cells and an optional configured device.');
    }
    return {start:start.getTime(),end:end.getTime(),day:Utilities.formatDate(start,s.zone,'yyyy-MM-dd'),device:String(device||s.device)};
  });
  if (slots.length>31) throw new Error('At most 31 slots per preview.');
  const calendar = slots.flatMap(({start,end})=>s.cal.getEvents(new Date(start),new Date(end)).map(e=>fqEvent_(e,s.owner,s.policy)));
  return FQ.monthlyPreview(s.tasks,slots,{now:s.now,device:s.device,calendar});
}

function fqWithLock_(work) {
  const lock = LockService.getScriptLock();
  if (!lock || !lock.tryLock(5000)) throw new Error('Another operation is running.');
  try { return work(); } finally { lock.releaseLock(); }
}
function fqConfirm_(message) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert('前倒しキュー（専用カレンダー）',message,ui.ButtonSet.YES_NO)===ui.Button.YES;
}
function fqStartInput_(s) {
  return [s.tasks,s.events,{now:s.now,today:s.today,horizon:s.horizon,device:s.device,buffer:s.policy.buffer,policy:s.policy,refill:s.policy.refill}];
}
function fqSummary_(s,project = null) {
  const free = FQ.availability(s.now,s.horizon,s.events,s.policy.buffer,s.policy);
  const first = s.tasks.some(t=>t.status==='working') ? null :
    FQ.rank(s.tasks,{...s,minutes:free.minutes,now:s.now,project})[0];
  const rest = FQ.breakSuggestion({now:s.now,events:s.events,minutes:free.minutes,hasCandidate:!!first,maxRest:s.policy.maxRest});
  return '使える時間: '+free.minutes+'分\n'+(first ? first.task.title+' / '+first.reason : '候補なし')+
    (rest.minutes ? '\n休憩候補: '+rest.minutes+'分' : '');
}

function fqSnapshot_(ss = SpreadsheetApp.getActiveSpreadsheet()) {
  const dash = ss.getSheetByName(FQ_DASHBOARD);
  const sheet = ss.getSheetByName(FQ_TASKS);
  if (!sheet || !dash) throw new Error('Run sample setup first.');
  const calId = String(dash.getRange('B1').getValue()).trim();
  if (!calId || calId !== (PropertiesService.getScriptProperties().getProperty('FQ_CONNECTED_ID'))) throw new Error('Connect the dedicated sandbox calendar first.');
  const cal = CalendarApp.getCalendarById(calId);
  if (!cal || !cal.isOwnedByMe() || cal.getName()!==FQ_CALENDAR || calId===CalendarApp.getDefaultCalendar().getId()) throw new Error('Unsafe calendar.');
  const policy = fqReadPolicy_(dash);
  const zone = ss.getSpreadsheetTimeZone();
  if (zone!==cal.getTimeZone() || zone!==Session.getScriptTimeZone()) throw new Error('Match script, spreadsheet and calendar time zones.');
  const raw = sheet.getDataRange().getValues();
  if (raw.shift().join('|')!==FQ_HEADER.join('|')) throw new Error('Unexpected task columns.');
  const owner = ss.getId(), date = new Date(), now = date.getTime();
  date.setHours(23,59,59,999);
  const horizon = date.getTime(), today = Utilities.formatDate(new Date(now),zone,'yyyy-MM-dd');
  const tasks = raw.map((r,i)=>fqRow_(r,i+2,zone,policy.devices)).filter(Boolean);
  const events = cal.getEvents(new Date(now-90*60000),date).map(e=>fqEvent_(e,owner,policy));
  // A future scheduled task may be outside today's visible events; resolve linked events explicitly.
  tasks.filter(t=>t.status==='scheduled' && t.eventId && !events.some(e=>e.id===t.eventId)).forEach(t=>{
    const e = cal.getEventById(t.eventId);
    if (e && e.getTag(FQ_OWNER_TAG)===owner && e.getTag(FQ_TASK_TAG)===t.id) {
      // Include other events around the original future slot to avoid refilling occupied time.
      for (const candidate of cal.getEvents(e.getStartTime(),e.getEndTime())) {
        if (!events.some(x=>x.id===candidate.getId())) events.push(fqEvent_(candidate,owner,policy));
      }
      if (!events.some(x=>x.id===t.eventId)) events.push(fqEvent_(e,owner,policy));
    }
  });
  const device = String(dash.getRange('B2').getValue());
  if (!policy.devices.includes(device)) throw new Error('Device must be included in B8.');
  return {ss,sheet,cal,tasks,events,now,today,horizon,device,owner,zone,policy};
}

function fqRow_(r,row,zone,devices = ['any','phone']) {
  if (!r.some(v=>v!=='')) return null;
  const [id,title,project,status,due,priority,minutes,actual,split,device,after,pauseUntil,eventId,start] = r;
  const validIds = /^[A-Z0-9-]{1,60}$/;
  const day = value=>{
    const v = value instanceof Date ? Utilities.formatDate(value,zone,'yyyy-MM-dd') : String(value);
    if (v && !/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error('Use YYYY-MM-DD dates.');
    return v;
  };
  const dependencies = String(after).split(',').map(x=>x.trim()).filter(Boolean);
  if (!validIds.test(id) || !title || !project || !['open','external','working','done','scheduled','prerequisite'].includes(status) ||
      !['high','normal','low'].includes(priority) || !Number.isInteger(minutes) || minutes<=0 ||
      (actual!=='' && (!Number.isInteger(actual) || actual<0)) || !devices.includes(device) ||
      dependencies.some(x=>!validIds.test(x))) throw new Error('Invalid task row ' + row);
  return {row,id:String(id),title:String(title),project:String(project),status,due:day(due),priority,minutes,
    actual:actual||0,split:split===true,device,after:dependencies,pauseUntil:day(pauseUntil),
    eventId:String(eventId),start:start instanceof Date?start.getTime():null};
}
function fqReadPolicy_(dash) {
  const read = cell=>String(dash.getRange(cell).getValue()).trim();
  const mode = read('B3') || 'free', prefix = read('B4');
  const rawBuffer = read('B5'), rawSteps = read('B6'), rawRefill = read('B7').toLowerCase();
  const buffer = rawBuffer === '' ? 10 : Number(rawBuffer);
  const steps = rawSteps.toLowerCase() === 'exact' ? null : (rawSteps ?
    rawSteps.split(/[,、]/).map(s=>Number(s.trim())) : [5,10,15,30,45,60,90,120]);
  const devices = (read('B8') || 'any,phone').split(/[,、]/).map(s=>s.trim());
  const rawRest = read('B9'), maxRest = rawRest === '' ? 10 : Number(rawRest);
  if (!devices.includes('any') || devices.length>20 || new Set(devices).size!==devices.length ||
      devices.some(d=>!d || d.length>24) || !Number.isInteger(maxRest) || maxRest<5 || maxRest>120 ||
      !['free','windows'].includes(mode) || (mode==='windows' && !prefix) || prefix.length > 80 ||
      !Number.isInteger(buffer) || buffer<0 || buffer>120 ||
      (steps && (steps.length>24 || steps.some(n=>!Number.isInteger(n) || n<5 || n>480))) ||
      (rawRefill && !['true','false'].includes(rawRefill))) throw new Error('Check work policy settings in B3:B9.');
  return {requireWindow:mode==='windows',prefix,buffer,steps,devices,maxRest,refill:rawRefill!=='false'};
}
function fqKind_(e,owner,policy) {
  if (e.getTag(FQ_OWNER_TAG)===owner) return e.getTag(FQ_TASK_TAG)?'task':(e.getTag('forward-queue-kind')||'busy');
  return policy?.requireWindow && e.getTitle().startsWith(policy.prefix) ? 'work-window' : 'busy';
}
function fqEvent_(e,owner,policy) {
  const owned = e.getTag(FQ_OWNER_TAG)===owner;
  return {id:e.getId(),taskId:owned?e.getTag(FQ_TASK_TAG):null,kind:fqKind_(e,owner,policy),
    start:e.getStartTime().getTime(),end:e.getEndTime().getTime(),allDay:e.isAllDayEvent()};
}
function fqOwnedEvent_(s,id,taskId) {
  const e = id && s.cal.getEventById(id);
  if (!e || e.getTag(FQ_OWNER_TAG)!==s.owner || e.getTag(FQ_TASK_TAG)!==taskId ||
    e.isRecurringEvent() || e.isAllDayEvent()) throw new Error('The linked event is not owned by this demo.');
  return e;
}

function fqApplyAssignment_(s,action,status) {
  const task = s.tasks.find(t=>t.id===action.taskId);
  if (!task || !['open','prerequisite','scheduled'].includes(task.status)) throw new Error('Invalid task transition.');
  const start = new Date(action.start), end = new Date(action.end);
  const existing = s.cal.getEvents(start,end).filter(e=>!e.isAllDayEvent() &&
    !(action.kind==='move' && e.getId()===action.eventId) &&
    !['work-window','transparent'].includes(fqKind_(e,s.owner,s.policy)));
  if (existing.length) throw new Error('The destination is no longer free.');
  let e;
  if (action.kind==='move') {
    e = fqOwnedEvent_(s,action.eventId,task.id);
    const oldStart = e.getStartTime();
    if (oldStart.getTime()!==task.start || (action.oldEnd!==undefined && e.getEndTime().getTime()!==action.oldEnd)) throw new Error('The linked event moved. Preview again.');
    e.setTime(start,end);
  } else {
    if (task.status==='scheduled') throw new Error('Scheduled task must move its own event.');
    e = s.cal.createEvent('【前倒し】'+task.title,start,end);
    try { e.setTag(FQ_OWNER_TAG,s.owner); e.setTag(FQ_TASK_TAG,task.id); }
    catch(err) {
      // Only the newly created event in the sandbox is eligible for rollback.
      try { e.deleteEvent(); } catch (_) {}
      throw err;
    }
  }
  s.sheet.getRange(task.row,13,1,2).setValues([[e.getId(),start]]);
  s.sheet.getRange(task.row,4).setValue(status);
}

const FQ_COMPLETION_LOG = 'FQ Completion Log';
const FQ_WEEKLY_HEADER = ['completionDay','recordedMinutes'];

function fqSetupWeeklyReport() {
  fqWithLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dash = ss && ss.getSheetByName(FQ_DASHBOARD);
    if (!dash || !ss.getSheetByName(FQ_TASKS)) throw new Error('Run sample setup first.');
    fqInstallWeeklyReport_(ss,dash);
  });
}

function fqInstallWeeklyReport_(ss,dash) {
  const existing = ss.getSheetByName(FQ_COMPLETION_LOG);
  if (existing && !fqIsWeeklyLog_(existing)) throw new Error('Existing completion log was not changed.');
  if (existing && dash.getRange('A13').getValue()==='週間実績（明細を表示）') return;
  if (!dash.getRange('A13:C22').isBlank()) throw new Error('Dashboard A13:C22 is already in use.');
  const log = existing || ss.insertSheet(FQ_COMPLETION_LOG);
  if (!existing) {
    log.getRange('A:A').setNumberFormat('@');
    log.getRange('A1:B1').setValues([FQ_WEEKLY_HEADER]);
  }
  dash.getRange('A13').setValue('週間実績（明細を表示）');
  dash.getRange('B13').insertCheckboxes().setValue(false);

  const dates = "'FQ Completion Log'!A2:A";
  const minutes = "'FQ Completion Log'!B2:B";
  const day = i=>'TEXT(TODAY()-WEEKDAY(TODAY(),2)+'+(i+1)+',"yyyy-mm-dd")';
  const count = criterion=>'COUNTIF('+dates+',"d:"&'+criterion+')';
  const sum = criterion=>'SUMIF('+dates+',"d:"&'+criterion+','+minutes+')';
  const week = Array.from({length:7},(_,i)=>day(i));
  dash.getRange('C13').setFormula('=('+week.map(count).join('+')+')&"件 ／ "&('+week.map(sum).join('+')+')&"分"');
  const fold = expression=>'=IF($B$13,'+expression+',"")';
  const values = [[fold('"日付"'),fold('"完了件数"'),fold('"実績（分）"')],...week.map((date,i) => [
    fold(date),fold(count('A'+(i+16))),fold(sum('A'+(i+16)))
  ])];
  dash.getRange('A15:C22').setValues(values);
}

function fqIsWeeklyLog_(log) {
  return log.getRange('A1:B1').getValues()[0].every((v,i)=>v===FQ_WEEKLY_HEADER[i]);
}

function fqRecordWeeklyCompletion_(s,when,minutes) {
  if (!s.ss) return;
  try {
    const log = s.ss.getSheetByName(FQ_COMPLETION_LOG);
    if (!log || !fqIsWeeklyLog_(log)) return;
    if (!Number.isSafeInteger(minutes) || minutes<0) return;
    const day = Utilities.formatDate(new Date(when),s.ss.getSpreadsheetTimeZone(),'yyyy-MM-dd');
    log.appendRow(['d:'+day,minutes]);
  } catch (error) {
    // A statistics write must not turn a successful completion into a retry.
    console.warn('Weekly completion statistics could not be recorded.');
  }
}

function fqWeeklyReport_(ss,now) {
  const log = ss.getSheetByName(FQ_COMPLETION_LOG);
  if (!log || !fqIsWeeklyLog_(log)) return null;
  const today = Utilities.formatDate(new Date(now),ss.getSpreadsheetTimeZone(),'yyyy-MM-dd');
  const utc = new Date(today+'T00:00:00Z');
  utc.setUTCDate(utc.getUTCDate()-((utc.getUTCDay()+6)%7));
  const days = Array.from({length:7},(_,i)=>{
    const date = new Date(utc.getTime()+i*86400000).toISOString().slice(0,10);
    return {date,count:0,minutes:0};
  });
  const end = log.getLastRow();
  if (end>1) {
    const byDate = new Map(days.map(d=>[d.date,d]));
    log.getRange(2,1,end-1,2).getValues().forEach(([date,minutes])=>{
      const day = typeof date==='string' && date.startsWith('d:') && byDate.get(date.slice(2));
      if (!day || !Number.isSafeInteger(minutes) || minutes<0) return;
      day.count++;
      day.minutes += minutes;
    });
  }
  return {days,count:days.reduce((n,d)=>n+d.count,0),minutes:days.reduce((n,d)=>n+d.minutes,0)};
}
