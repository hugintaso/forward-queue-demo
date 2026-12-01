import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import {test} from 'node:test';

const file=name=>fs.readFileSync(new URL('../apps-script/'+name,import.meta.url),'utf8');
const at=(d,t)=>Date.parse(d+'T'+t+'Z');
const req={project:'展示会',from:'2030-03-29',to:'2030-04-03',start:'10:00',end:'11:00',weekdays:'1,3,5',rules:'RULE-MAR,RULE-APR',policy:'skip'};
const base={enabled:true,project:req.project,weekdays:'1,2,3,4,5',start:'09:00',end:'12:00'};
const rules=[{...base,id:'RULE-MAR',month:'2030-03'},{...base,id:'RULE-APR',month:'2030-04'}];
const event=(day,start,end,title)=>({start:at(day,start),end:at(day,end),title});
const now=at('2030-03-28','11:00');
const testData=[
  event('2030-03-29','10:00','11:00','【プロジェクト枠】展示会'),
  event('2030-04-01','10:45','11:30','別の予定'),
];
const FQ=vm.runInNewContext(file('ProjectFrames.gs')+'\nFQFrames');
const doPlan=(opts={},events=testData)=>FQ.plan({...req,...opts},rules,events,at,now);

test('one rule per touched month; exact duplicate, overlap, and free dates are distinct',()=>{
  const got=doPlan();
  assert.deepEqual(Array.from(got.rows,x=>[x.date,x.rule,x.status]),[
    ['2030-03-29','RULE-MAR','duplicate'],['2030-04-01','RULE-APR','conflict'],['2030-04-03','RULE-APR','ready']]);
  assert.throws(()=>doPlan({rules:'RULE-MAR'}),/each month/);
  assert.throws(()=>doPlan({weekdays:'6'}),/do not fit/);
  assert.throws(()=>doPlan({start:'08:00'}),/do not fit/);
});
test('adjacent events are not conflicts; invalid dates and overnight spans are rejected',()=>{
  assert.equal(doPlan({},[event('2030-03-29','09:00','10:00','前の予定')]).rows[0].status,'ready');
  assert.throws(()=>doPlan({from:'2030-02-30'}),/Invalid date/);
  assert.throws(()=>doPlan({end:'09:30'}),/End must follow/);
  assert.throws(()=>doPlan({to:'2030-06-03'}),/Invalid frame request/);
});
test('skip, allow and abort never create an exact duplicate',()=>{
  for (const [policy,length] of [['skip',1],['allow',2],['abort',0]]) {
    const written=[];
    const go=()=>FQ.apply(doPlan({policy}),r=>written.push(r.date),()=>{});
    if (policy==='abort') assert.throws(go,/conflict policy/); else go();
    assert.equal(written.length,length);
    assert.equal(written.includes('2030-03-29'),false);
  }
});
test('write failure stops later candidates and records created/skipped/failed/unprocessed separately',()=>{
  const p=doPlan({policy:'allow'}),history=[];
  const result=FQ.apply(p,()=>{throw new Error('synthetic failure');},(r,s)=>history.push([r.date,s]));
  assert.deepEqual(history,[['2030-03-29','duplicate'],['2030-04-01','failed'],['2030-04-03','unprocessed']]);
  assert.equal(result.failed,1);
  assert.equal(result.created,0);
});
function adapter(policy='skip',answer=true) {
  const history=[],alerts=[],data=[];let calls=0,hook;
  const add=e=>data.push({getTitle:()=>e.title,getStartTime:()=>new Date(e.start),getEndTime:()=>new Date(e.end)});
  testData.forEach(add);
  const vals=Object.entries({...req,policy});
  const calendar={getId:()=>'fixture',getEvents:(start,end)=>data.filter(e=>e.getStartTime()<end && start<e.getEndTime()),
    createEvent:(title,start,end)=>{calls++;add({title,start:start.getTime(),end:end.getTime()});return {getId:()=>'created-'+calls};}};
  const sheets={'FQ Frame Request':{getRange:()=>({getDisplayValues:()=>vals})},
    'FQ Frame Rules':{getDataRange:()=>({getDisplayValues:()=>[ ['id','enabled','project','month','weekdays','start','end'],
      ...rules.map(r=>[r.id,'TRUE',r.project,r.month,r.weekdays,r.start,r.end])]})},
    'FQ Frame Log':{getRange:()=>({getDisplayValues:()=>[['timestamp','date','rule','start','end','result','eventId']]}),
      appendRow:r=>history.push(r)}};
  const s={cal:calendar,ss:{getSheetByName:n=>sheets[n]},now,zone:'UTC'};
  const context=vm.createContext({
    fqSnapshot_:()=>s,fqConfirm_:()=>{hook?.();return answer;},fqWithLock_:fn=>fn(),
    Utilities:{parseDate:(x)=>new Date(x.replace(' ','T')+'Z'),formatDate:(d,_z,p)=>p==='HH:mm'?d.toISOString().slice(11,16):d.toISOString().slice(0,16).replace('T',' ')},
    SpreadsheetApp:{getUi:()=>({alert:x=>alerts.push(x)})}
  });
  vm.runInContext(file('ProjectFrames.gs'),context);
  return {history,alerts,add,calls:()=>calls,hook:f=>{hook=f;},run:fn=>vm.runInContext(fn+'()',context)};
}
test('spreadsheet menu previews with zero writes, applies only approved choices, and skips on rerun',()=>{
  const h=adapter();
  h.run('fqPreviewProjectFrames');
  assert.match(h.alerts[0],/重複のため除外/);
  assert.equal(h.calls(),0);
  assert.equal(h.history.length,0);
  h.run('fqApplyProjectFrames');
  assert.equal(h.calls(),1);
  assert.deepEqual(h.history.map(r=>r[5]),['duplicate','conflict','created']);
  h.run('fqApplyProjectFrames');
  assert.equal(h.calls(),1);
});
test('declined or newly conflicting plan does not write calendar or log',()=>{
  const d=adapter('skip',false);
  d.run('fqApplyProjectFrames');
  assert.equal(d.history.length,0);
  const h=adapter();
  h.hook(()=>h.add(event('2030-04-03','10:15','10:30','確認中の変更')));
  assert.throws(()=>h.run('fqApplyProjectFrames'),/Frame plan changed/);
  assert.equal(h.calls(),0);
  assert.equal(h.history.length,0);
});
