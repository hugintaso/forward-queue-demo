import fs from 'node:fs';
import vm from 'node:vm';
import {test} from 'node:test';
import assert from 'node:assert/strict';

const file = name => fs.readFileSync(new URL('../apps-script/'+name, import.meta.url),'utf8');

function harness({linked = false, answer = 'yes', changeOnConfirmation = false, owned = true, primary = false, zone = 'UTC', settings = {}, windowTitle, selection = '1'} = {}) {
  const ownerTag = 'forward-queue-owner', taskTag = 'forward-queue-task';
  const fixed = new Date('2030-03-12T10:00:00.000Z').getTime();
  const at = (min)=>new Date(fixed+min*60000);
  const out = {writes:[], msgs:[], clock:fixed};
  const owner = 'synthetic-sheet';
  const inbox = ['id','title','project','status','due','priority','minutes','actual','split','device','after','pauseUntil','eventId','start'];
  const make = (id, status, after = '', more={})=>[id,id,'展示会',status,'','normal',15,0,!!more.split,'any',after,'',more.eventId||'',more.start||''];
  const rows=[inbox,make('DEMO-A',linked?'scheduled':'open','',linked?{eventId:'alpha',start:at(120)}:{}),
    make('DEMO-B','prerequisite','DEMO-A'), make('DEMO-C','external'), make('DEMO-D','open','',{split:true})];
  const cells = (row, col, size=1)=>({
    getValues:()=>[rows[row-1].slice(col-1,col-1+size)],
    getFormulas:()=>[Array(size).fill('')],
    setValue(v){rows[row-1][col-1]=v;out.writes.push(['set',row,col]);return this;},
    setValues(v){for(let i=0;i<size;i++) rows[row-1][col+i-1]=v[0][i];out.writes.push(['set-many',row,col]);return this;},
    clearContent(){for(let i=0;i<size;i++) rows[row-1][col+i-1]='';out.writes.push(['clear',row,col]);return this;},
  });
  const sheet = { getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())}),getRange:(r,c,_n,n)=>cells(r,c,n) };
  const dash = { getRange:key=>({getValue:()=>Object.hasOwn(settings,key) ? settings[key] : key==='B1'?'synthetic-id':key==='B2'?'any':''}) };
  const slots = { getDataRange:()=>({getValues:()=>[['start','end','device'],[at(240),at(270),'any']]}) };
  const ss = { getId:()=>owner, getSpreadsheetTimeZone:()=>zone,
    getSheetByName:n=>({'FQ Dashboard':dash,'FQ Tasks':sheet,'FQ Slots':slots})[n]||null };
  const props=new Map([['FQ_MOBILE_ENABLED','true'],['FQ_MOBILE_OWNER','owner@example.org'],['FQ_MOBILE_SHEET_ID',owner]]);
  const prop = {val:'synthetic-id',getProperty(k){return k==='FQ_CONNECTED_ID'?this.val:props.get(k);},setProperty(k,v){if(k==='FQ_CONNECTED_ID')this.val=v;else props.set(k,v);}};
  const cache=new Map();
  let tokenCounter=0;
  out.active='owner@example.org';
  out.effective='owner@example.org';
  const saved = new Map();
  function newEvent(id,title,start,end,tags={}) {
    return {
      getId:()=>id, getTitle:()=>title, getStartTime:()=>start, getEndTime:()=>end,
      getTag:key=>tags[key], isRecurringEvent:()=>false, isAllDayEvent:()=>false,
      setTime(a,b){out.writes.push(['move',id]);start=a;end=b;return this;},
      setTag(key,val){tags[key]=val;return this;},
      deleteEvent(){saved.delete(id);out.writes.push(['delete',id]);},
    };
  }
  if(linked) saved.set('alpha',newEvent('alpha','予約済み',at(120),at(150),{[ownerTag]:owner,[taskTag]:'DEMO-A'}));
  if (windowTitle) saved.set('window',newEvent('window',windowTitle,at(-10),at(25)));
  saved.set('other',newEvent('other','手動予定',at(50),at(60)));
  const cal = { getId:()=> 'synthetic-id', getName:()=> 'FQ Portfolio Sandbox', isOwnedByMe:()=>owned,
    getTimeZone:()=>zone,getEventById:id=>saved.get(id)||null,
    getEvents:(a,b)=>[...saved.values()].filter(e=>e.getStartTime()<b && a<e.getEndTime()),
    getEventsForDay:d=>{
      let a=new Date(d);a.setHours(0,0,0,0);
      let b=new Date(a);b.setDate(b.getDate()+1);
      return cal.getEvents(a,b);
    },
    createEvent(title,a,b){
      const id='generated-'+saved.size, e=newEvent(id,title,a,b);
      saved.set(id,e);out.writes.push(['create',id]);return e;
    }
  };
  const ui = {ButtonSet:{YES_NO:'yes-no',OK:'ok',OK_CANCEL:'ok-cancel'},Button:{YES:'yes',OK:'ok'},prompt(...params){
    out.lastPrompt=params;
    return {getSelectedButton:()=>selection===null?'cancel':'ok',getResponseText:()=>selection};
  },alert(...params){
    out.msgs.push(params[0]);
    out.lastDialog=params;
    if(params[2]==='yes-no' && changeOnConfirmation) saved.set('new',newEvent('new','新しい予定',at(-1),at(10)));
    if(params[2]==='yes-no' && out.confirmHook) out.confirmHook();
    return answer;
  }};
  class MockDate extends Date {constructor(...args){if (args.length) super(...args); else super(out.clock);}}
  const ctx=vm.createContext({
    Date:MockDate,
    Utilities:{getUuid:()=>('12345678-1234-1234-1234-'+String(++tokenCounter).padStart(12,'0')),
      formatDate(date,__,format){return format==='yyyy-MM-dd'?'2030-03-12':format==='HH:mm'?date.toISOString().slice(11,16):'2030-03-12 14:00';}},
    Session:{getScriptTimeZone:()=>zone,getActiveUser:()=>({getEmail:()=>out.active}),
      getEffectiveUser:()=>({getEmail:()=>out.effective})},
    SpreadsheetApp:{getActiveSpreadsheet:()=>ss,getUi:()=>ui,openById:id=>{assert.equal(id,owner);return ss;}},
    CalendarApp:{getCalendarById:()=>cal,getDefaultCalendar:()=>({getId:()=>primary?'synthetic-id':'synthetic-primary'})},
    PropertiesService:{getScriptProperties:()=>prop},
    CacheService:{getUserCache:()=>({put:(k,v)=>cache.set(k,v),get:k=>cache.get(k),remove:k=>cache.delete(k)})},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
  });
  vm.runInContext(file('Core.gs')+'\n'+file('Code.gs')+'\n'+file('MobileServer.gs'),ctx);
  Object.assign(out,{rows,saved,prop,ctx,at,cache,run:(fn,...args)=>vm.runInContext(fn+'(...'+JSON.stringify(args)+')',ctx)});
  // Date cells need the same runtime Date constructor as the adapter.
  const makeDate = t=>vm.runInContext('new Date('+t.getTime()+')',ctx);
  if(linked) rows[1][13]=makeDate(at(120));
  slots.getDataRange = ()=>({getValues:()=>[['start','end','device'],[makeDate(at(240)),makeDate(at(270)),'any']]});
  return out;
}

test('preview and declined action do not mutate sheets or events',()=>{
  const h=harness({answer:'no'});
  h.run('fqPreview');h.run('fqStart');h.run('fqMonthlyPreview');h.run('fqMonthlyApply');
  assert.equal(h.writes.length,0);
  assert.equal(h.rows[1][3],'open');
  assert.match(h.msgs[0],/30分/);
});

test('daily timeline reads only the dedicated calendar and resolves status by the linked event',()=>{
  const h=harness({linked:true});
  h.run('fqTodayTimeline');
  assert.equal(h.writes.length,0);
  assert.match(h.lastDialog[1],/10:50–11:00 手動予定\n12:00–12:30 予約済み \[scheduled\]/);
  h.rows[1][12]='different-event';
  h.run('fqTodayTimeline');
  assert.doesNotMatch(h.lastDialog[1],/scheduled/);
});

test('today menu can start the selected future event and refill its vacated slot',()=>{
  const h=harness({linked:true});
  h.run('fqStartFromToday');
  assert.match(h.lastPrompt[1],/12:00 予約済み/);
  assert.doesNotMatch(h.lastPrompt[1],/手動予定/);
  assert.equal(h.rows[1][3],'working');
  assert.equal(h.rows[4][3],'scheduled');
  assert.equal(h.saved.get('alpha').getStartTime().getTime(),h.at(0).getTime());
});

test('start inside a booked slot counts from actual start and does not refill the active slot',()=>{
  const h=harness({linked:true});
  h.clock=h.at(123).getTime();
  h.run('fqStartFromToday');
  assert.equal(h.saved.get('alpha').getStartTime().getTime(),h.clock);
  assert.equal(h.saved.size,2);
  h.clock=h.at(130).getTime();
  h.run('fqFinish');
  assert.equal(h.rows[1][7],7);
});

test('a changed scheduled slot after confirmation causes no writes',()=>{
  const h=harness({linked:true});
  h.confirmHook=()=>h.saved.get('alpha').setTime(h.at(120),h.at(155));
  assert.throws(()=>h.run('fqStartFromToday'),/Candidate changed/);
  assert.equal(h.rows[1][3],'scheduled');
  assert.deepEqual(h.writes,[['move','alpha']]); // external edit, not the application
});

test('an overlapping manual event stops starting from an active calendar slot',()=>{
  const h=harness({linked:true});
  h.saved.get('other').setTime(h.at(120),h.at(128));
  h.writes.length=0;
  h.clock=h.at(123).getTime();
  h.run('fqStartFromToday');
  assert.deepEqual(h.writes,[]);
  assert.equal(h.rows[1][3],'scheduled');
});

test('a calendar edit during pause confirmation does not complete a different segment',()=>{
  const h=harness();
  h.rows[1][8]=true;
  h.run('fqStart');
  const e=h.saved.get(h.rows[1][12]);
  h.clock=h.at(6).getTime();
  h.confirmHook=()=>e.setTime(h.at(1),h.at(15));
  assert.throws(()=>h.run('fqPauseSegment'),/working segment changed/);
  assert.equal(h.rows[1][3],'working');
  assert.equal(h.rows[1][7],0);
});

test('interrupt and explicitly resume the same split task, keeping elapsed minutes across two events',()=>{
  const h=harness();
  h.rows[1][7]=0;
  h.rows[1][8]=true;
  h.run('fqStart');
  const first=h.rows[1][12];
  h.clock=h.at(6).getTime();
  h.run('fqPauseSegment');
  assert.equal(h.rows[1][3],'open');
  assert.equal(h.rows[1][7],6);
  assert.equal(h.rows[2][3],'prerequisite');
  h.clock=h.at(8).getTime();
  h.run('fqResumeSegment');
  assert.match(h.lastPrompt[1],/DEMO-A.*実績 6分/);
  assert.notEqual(h.rows[1][12],first);
  assert.equal(h.saved.get(first).getEndTime().getTime(),h.at(6).getTime());
  h.clock=h.at(17).getTime();
  h.run('fqFinish');
  assert.equal(h.rows[1][7],15);
  assert.equal(h.rows[2][3],'open');
  assert.equal(h.rows[3][3],'external');
});

test('cancelled choice and invalid row numbers do not mutate',()=>{
  const a=harness({linked:true,selection:null});
  a.run('fqStartFromToday');
  assert.deepEqual(a.writes,[]);
  const b=harness({linked:true,selection:'2'});
  assert.throws(()=>b.run('fqStartFromToday'),/Choose a displayed number/);
  assert.deepEqual(b.writes,[]);
});

test('existing primary or non-owned calendar fails closed',()=>{
  for(const bad of [{primary:true},{owned:false}]){
    const h=harness(bad);
    assert.throws(()=>h.run('fqConnect'),/secondary sandbox/);
    assert.throws(()=>h.run('fqPreview'),/Unsafe calendar/);
    assert.equal(h.writes.length,0);
  }
});

test('confirmed pull-forward moves the linked event, refills its slot and completes only the task',()=>{
  const h=harness({linked:true});
  h.run('fqStart');
  assert.equal(h.saved.get('alpha').getStartTime().getTime(),h.at(0).getTime());
  assert.equal(h.rows[1][3],'working');
  assert.equal(h.rows[4][3],'scheduled');
  assert.equal(h.saved.get(h.rows[4][12]).getStartTime().getTime(),h.at(120).getTime());
  assert.deepEqual(h.writes.filter(([kind])=>kind==='create'||kind==='move').map(([kind])=>kind),['move','create']);
  h.clock=h.at(13).getTime();
  h.run('fqFinish');
  assert.equal(h.rows[1][7],13);
  assert.equal(h.rows[1][3],'done');
  assert.equal(h.rows[2][3],'open');
  assert.equal(h.rows[3][3],'external');
});

test('monthly application uses fresh plan and records new appointments as scheduled',()=>{
  const h=harness();
  h.run('fqMonthlyPreview');
  assert.equal(h.writes.length,0);
  h.run('fqMonthlyApply');
  assert.equal(h.rows[1][3],'scheduled');
  assert.equal(h.rows[4][3],'scheduled');
  assert.equal(h.saved.get(h.rows[4][12]).getStartTime().getTime(),h.at(255).getTime());
});

test('new event arriving between confirmation and apply invalidates the proposed start',()=>{
  const h=harness({changeOnConfirmation:true});
  assert.throws(()=>h.run('fqStart'),/Candidate changed/);
  assert.equal(h.writes.length,0);
  assert.equal(h.rows[1][3],'open');
});


test('adapter defaults to unrestricted availability and lets the installer opt into a custom work window',()=>{
  const free=harness();
  free.run('fqPreview');
  assert.match(free.msgs.at(-1),/30分/);
  const notNow=harness({settings:{B3:'windows',B4:'Focus ',B5:0,B6:'exact'}});
  notNow.run('fqPreview');
  assert.match(notNow.msgs.at(-1),/0分/);
  notNow.run('fqStart');
  assert.equal(notNow.writes.length,0);
  const allowed=harness({settings:{B3:'windows',B4:'Focus ',B5:0,B6:'exact',B8:'any,laptop',B2:'laptop'},windowTitle:'Focus morning'});
  allowed.run('fqPreview');
  assert.match(allowed.msgs.at(-1),/25分/);
  allowed.run('fqStart');
  assert.equal(allowed.rows[1][3],'working');
});

test('refill is optional and invalid window configuration is rejected without writes',()=>{
  const h=harness({linked:true,settings:{B7:false}});
  h.run('fqStart');
  assert.equal(h.rows[4][3],'open');
  assert.equal(h.writes.filter(([op])=>op==='create').length,0);
  for (const settings of [{B3:'windows'},{B6:'15,0'},{B8:'phone'},{B9:0}]) {
    const bad=harness({settings});
    assert.throws(()=>bad.run('fqStart'),/work policy/);
    assert.equal(bad.writes.length,0);
  }
});

test('mobile endpoints fail closed when disabled, unknown identity, or executed as another account',()=>{
  const h=harness({linked:true});
  h.prop.setProperty('FQ_MOBILE_ENABLED','false');
  assert.throws(()=>h.run('fqMobileLoad'),/not enabled/);
  h.prop.setProperty('FQ_MOBILE_ENABLED','true');
  h.active='';
  assert.throws(()=>h.run('fqMobilePreview','today','DEMO-A'),/restricted/);
  h.active='owner@example.org';h.effective='other@example.org';
  assert.throws(()=>h.run('fqMobileCommit','12345678-1234-1234-1234-000000000001'),/restricted/);
  assert.deepEqual(h.writes,[]);
});

test('mobile timeline is read-only, preview is read-only, and confirmation is single-use',()=>{
  const h=harness({linked:true});
  const data=h.run('fqMobileLoad');
  assert.equal(data.events.find(e=>e.title==='予約済み').canStart,true);
  assert.equal(data.events.find(e=>e.title==='手動予定').canStart,false);
  assert.doesNotMatch(JSON.stringify(data),/synthetic-id|synthetic-sheet|alpha/);
  const p=h.run('fqMobilePreview','today','DEMO-A');
  assert.match(p.message,/着手: DEMO-A/);
  assert.deepEqual(h.writes,[]);
  assert.equal(h.run('fqMobileCommit',p.token).applied,true);
  assert.equal(h.rows[1][3],'working');
  assert.throws(()=>h.run('fqMobileCommit',p.token),/expired/);
});

test('mobile commit rejects changed linked time and cannot be replayed after refusal',()=>{
  const h=harness({linked:true});
  const p=h.run('fqMobilePreview','today','DEMO-A');
  h.saved.get('alpha').setTime(h.at(120),h.at(160));
  assert.throws(()=>h.run('fqMobileCommit',p.token),/State changed/);
  assert.throws(()=>h.run('fqMobileCommit',p.token),/expired/);
  assert.equal(h.rows[1][3],'scheduled');
  assert.deepEqual(h.writes,[['move','alpha']]);
});

test('mobile pause, resume and finish accumulate elapsed time and release only prerequisites',()=>{
  const h=harness({linked:true});
  h.rows[1][8]=true;
  const apply=(kind)=>h.run('fqMobileCommit',h.run('fqMobilePreview',kind,'DEMO-A').token);
  apply('today');
  h.clock=h.at(6).getTime();apply('pause');
  assert.deepEqual(Array.from(h.run('fqMobileLoad').resume,v=>v.actual),[6]);
  assert.equal(h.rows[2][3],'prerequisite');
  h.clock=h.at(8).getTime();apply('resume');
  h.clock=h.at(17).getTime();apply('finish');
  assert.equal(h.rows[1][7],15);
  assert.equal(h.rows[2][3],'open');
  assert.equal(h.rows[3][3],'external');
});

test('PC project filter changes the next recommendation, and clearing restores the ordinary order',()=>{
  const settings={B10:'展示会'}, h=harness({settings});
  h.rows[1][2]='別案件';
  h.run('fqPreview');
  assert.match(h.msgs.at(-1),/DEMO-D/);
  settings.B10='指定なし';
  h.run('fqPreview');
  assert.match(h.msgs.at(-1),/DEMO-A/);
  settings.B10='展示会';
  h.run('fqStart');
  assert.equal(h.rows[4][3],'working');
  assert.equal(h.rows[1][3],'open');
});

test('PC project changes after confirmation cannot switch the chosen action',()=>{
  const settings={B10:'展示会'}, h=harness({settings});
  h.rows[1][2]='別案件';
  h.confirmHook=()=>{settings.B10='指定なし';};
  assert.throws(()=>h.run('fqStart'),/Candidate changed/);
  assert.equal(h.writes.length,0);
});

test('PC project scope does not remove other projects from filling a vacated slot',()=>{
  const h=harness({linked:true,settings:{B10:'展示会'}});
  h.rows[4][2]='別案件';
  h.run('fqStart');
  assert.equal(h.rows[1][3],'working');
  assert.equal(h.rows[4][3],'scheduled');
});

test('deadline view lists overdue and today separately and only starts a displayed eligible task',()=>{
  const h=harness({settings:{B10:'展示会'}});
  h.rows[1][2]='別案件'; h.rows[1][4]='2030-03-11';
  h.rows[2][4]='2030-03-12';
  h.rows[3][4]='2030-03-13';
  h.run('fqStartFromDue');
  assert.match(h.lastPrompt[1],/1\. 超過 2030-03-11 DEMO-A/);
  assert.match(h.lastPrompt[1],/本日 2030-03-12 DEMO-B.*着手不可/);
  assert.doesNotMatch(h.lastPrompt[1],/DEMO-C/);
  assert.equal(h.rows[1][3],'working');
  assert.equal(h.rows[2][3],'prerequisite');
});

test('deadline selection refuses a deadline changed before writing',()=>{
  const h=harness();
  h.rows[1][4]='2030-03-11';
  h.confirmHook=()=>{h.rows[1][4]='2030-03-13';};
  assert.throws(()=>h.run('fqStartFromDue'),/Candidate changed/);
  assert.equal(h.writes.length,0);
});

test('direct finish does not show the combined confirmation dialog',()=>{
  const h=harness();
  h.run('fqStart');
  const prev=h.msgs.length;
  h.clock=h.at(9).getTime();
  h.run('fqFinishNow');
  assert.equal(h.msgs.length,prev);
  assert.equal(h.rows[1][3],'done');
  assert.equal(h.rows[1][7],9);
  assert.equal(h.rows[2][3],'open');
  assert.equal(h.rows[3][3],'external');
});

test('clock recovery is opt-in, exact at 60 minutes, and does not move events or double count',()=>{
  const settings={}, h=harness({settings});
  h.run('fqStart');
  const ev=h.saved.get(h.rows[1][12]);
  const end=ev.getEndTime().getTime();
  const writes=h.writes.length;
  h.clock=end+60*60000;
  assert.equal(h.run('fqRecoverForgottenCompletion'),false);
  settings.B11=true;
  h.clock-=1;
  assert.equal(h.run('fqRecoverForgottenCompletion'),false);
  h.clock+=1;
  assert.equal(h.run('fqRecoverForgottenCompletion'),true);
  assert.equal(h.rows[1][3],'done');
  assert.equal(h.rows[1][7],15);
  assert.equal(h.rows[1][12],'');
  assert.equal(h.rows[1][13],'');
  assert.equal(h.rows[2][3],'open');
  assert.equal(h.rows[3][3],'external');
  assert.equal(ev.getEndTime().getTime(),end);
  assert.ok(h.writes.slice(writes).every(w=>['set','set-many'].includes(w[0])));
  assert.equal(h.run('fqRecoverForgottenCompletion'),false);
  assert.equal(h.rows[1][7],15);
});

test('clock recovery ignores mismatched linked events and edited start times',()=>{
  const h=harness({settings:{B11:true}});
  h.run('fqStart');
  h.clock=h.at(100).getTime();
  const id=h.rows[1][12], before=h.writes.length;
  h.rows[1][12]='other';
  assert.equal(h.run('fqRecoverForgottenCompletion'),false);
  h.rows[1][12]=id;
  h.rows[1][13]=vm.runInContext('new Date('+h.at(-2).getTime()+')',h.ctx);
  assert.equal(h.run('fqRecoverForgottenCompletion'),false);
  assert.equal(h.writes.length,before);
});

test('PC filter setup adds one default dropdown and preserves an existing configuration',()=>{
  const h=harness();
  vm.runInContext(`
    var setupWrites=[], currentFields=['',''], sourceInUse=false;
    var choices={isBlank:()=>!sourceInUse};
    var projectDash={getRange(key){
      return ({
        'A10:B10':{getValues:()=>[currentFields],setValues:values=>{currentFields=values[0];setupWrites.push('row');}},
        'D2:D':choices, 'D2':{setFormula:value=>setupWrites.push(value)},
        'B10':{setDataValidation:rule=>setupWrites.push(rule)}
      })[key];
    }};
    SpreadsheetApp.newDataValidation=()=>({
      requireValueInRange(range,visible){if(range!==choices || !visible)throw new Error('wrong range');return this;},
      setAllowInvalid(value){if(value)throw new Error('expected strict validation');return this;},
      build(){return 'dropdown';}
    });
    fqInstallProjectFilter_(projectDash);
    currentFields[1]='広報';
    fqInstallProjectFilter_(projectDash);
  `,h.ctx);
  assert.equal(h.ctx.currentFields[1],'広報');
  assert.equal(h.ctx.setupWrites.length,3);
  assert.match(h.ctx.setupWrites[0],/指定なし.*FQ Tasks/);
  assert.equal(h.ctx.setupWrites[1],'dropdown');
  assert.throws(()=>vm.runInContext("currentFields=['既存の設定',''];fqInstallProjectFilter_(projectDash);",h.ctx),/Expected empty/);
  assert.equal(h.ctx.setupWrites.length,3);
});
