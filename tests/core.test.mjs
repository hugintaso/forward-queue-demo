import fs from 'node:fs';
import vm from 'node:vm';
import {test} from 'node:test';
import assert from 'node:assert/strict';

const {FQ} = vm.runInNewContext(fs.readFileSync(new URL('../apps-script/Core.gs',import.meta.url),'utf8')+'\n;({FQ});', {
  Array, Map, Set, Date,
});
const json = x => JSON.parse(JSON.stringify(x));
const t = m => Date.parse('2030-03-12T01:00:00.000Z') + m*60000;
const ctx = {today:'2030-03-12', now:t(0), horizon:t(240), device:'any'};
const event = (start,end,kind='busy',extra={})=>({start:t(start),end:t(end),kind,...extra});
const task = (id,extra={})=>({id,title:id,project:'alpha',status:'open',priority:'normal',minutes:15,actual:0,split:false,device:'any',...extra});
const options = extra=>({...ctx,minutes:30,...extra});

test('empty calendar offers bounded buckets; switch margin and short gaps round down',()=>{
  assert.deepEqual(json(FQ.availability(t(0),t(50),[])),{boundary:t(50),raw:40,minutes:30});
  assert.equal(FQ.availability(t(0),t(14),[]).minutes,0);
  assert.equal(FQ.availability(t(0),t(500),[]).minutes,120);
});

test('work-window end / earlier appointment constrain; all-day and transparent do not',()=>{
  const events=[event(-20,70,'work-window'),event(20,100,'busy',{allDay:true}),
    event(10,15,'transparent'),event(48,80)];
  assert.equal(FQ.availability(t(0),t(500),events).boundary,t(48));
  assert.equal(FQ.availability(t(0),t(500),events.slice(0,3)).boundary,t(70));
  assert.equal(FQ.availability(t(0),t(500),[event(-5,5)]).minutes,0);
});

test('orders by deadline, priority, then stable ID; filters equipment, pause, external waiting',()=>{
  const rows=[
    task('B',{due:'2030-03-14'}),task('C',{due:'2030-03-14',priority:'high'}),task('A',{due:'2030-03-14'}),
    task('PHONE',{device:'phone'}),task('EXT',{status:'external'}),task('PAUSE',{pauseUntil:'2030-03-13'})];
  assert.deepEqual(json(FQ.rank(rows,options()).map(x=>x.task.id)),['C','A','B']);
  assert.equal(FQ.rank(rows,options({device:'phone',today:'2030-03-13'})).length,5);
  assert.throws(()=>FQ.rank([task('A'),task('A')],options()), /duplicate/);
});

test('dependency requires unique completed step from same project; no self/cross-project promotion',()=>{
  const rows = [task('A',{status:'done'}),task('B',{status:'prerequisite',after:['A']}),
    task('C',{status:'prerequisite',after:['D']}),task('D',{status:'done',project:'beta'}),
    task('E',{status:'prerequisite',after:['E']}),task('F',{status:'prerequisite',after:['missing']})];
  assert.deepEqual(json(FQ.rank(rows,options()).map(x=>x.task.id)),['B']);
});

test('split and unsplit durations account for logged time',()=>{
  const rows=[task('A',{minutes:50,actual:10}),task('B',{minutes:50,actual:10,split:true}),
    task('C',{minutes:30,actual:18})];
  assert.deepEqual(json(FQ.rank(rows,options()).map(x=>[x.task.id,x.minutes])),[['B',30],['C',12]]);
});

test('one active task at a time',()=>{
  assert.throws(()=>FQ.startTask([task('W',{status:'working'}),task('A')],[],ctx), /finish/);
});

test('moves precisely the linked future event and proposes an unblocked replacement',()=>{
  const rows=[task('A',{status:'scheduled',eventId:'E',start:t(120),due:'2030-03-12'}),
    task('B',{minutes:25})];
  const calendar=[event(50,60), event(120,150,'task',{id:'E',taskId:'A'})];
  const plan=FQ.startTask(rows,calendar,ctx);
  assert.deepEqual(json(plan.action),{kind:'move',taskId:'A',eventId:'E',oldEnd:t(150),start:t(0),end:t(15)});
  assert.equal(plan.replacement.taskId,'B');
  assert.equal(plan.replacement.start,t(120));
  assert.equal(FQ.startTask(rows,[...calendar,event(130,145)],ctx).replacement,null);
  assert.throws(()=>FQ.startTask(rows,[event(120,150,'task',{id:'E',taskId:'other'})],ctx),/changed/);
});

test('partial completion resumes without unlocking; final completion unlocks same-project dependencies only',()=>{
  const rows=[task('A',{status:'working',actual:10,eventId:'E',split:true}),
    task('B',{status:'prerequisite',after:['A']}),task('C',{status:'external'}),
    task('D',{status:'prerequisite',after:['A'],project:'beta'})];
  const interrupted=FQ.finishTask(rows,'A',9,false);
  const done=FQ.finishTask(rows,'A',2,true);
  assert.equal(interrupted[0].actual,19);
  assert.equal(interrupted[0].eventId,'');
  assert.equal(interrupted[1].status,'prerequisite');
  assert.deepEqual(json(done.map(t=>t.status)),['done','open','external','prerequisite']);
  assert.equal(rows[0].status,'working');
  assert.throws(()=>FQ.finishTask(rows,'C',1,true),/not in progress/);
});

test('rest suggestion measures actual union of worked time and honors recent break',()=>{
  const summary=events=>FQ.breakSuggestion({now:t(0),minutes:30,events,hasCandidate:true}).kind;
  assert.equal(summary([event(-90,-30,'task'),event(-60,-10,'task')]),'none');
  assert.equal(summary([event(-90,-40,'task'),event(-45,0,'task')]),'after-work');
  assert.equal(summary([event(-90,0,'task'),event(-15,-5,'break')]),'recent');
  assert.equal(FQ.breakSuggestion({now:t(0),minutes:5,events:[],hasCandidate:false}).minutes,5);
});

test('recurring task generation clamps month-end and is idempotent by rule/month',()=>{
  const rules=[{id:'CLOSE',enabled:true,day:31,task:task('template')}];
  const feb=FQ.makeMonthlyTasks(rules,[],2032,2);
  assert.equal(feb[0].due,'2032-02-29');
  assert.equal(feb[0].id,'CLOSE-2032-02');
  assert.equal(FQ.makeMonthlyTasks(rules,feb,2032,2).length,0);
});

test('monthly planning fills valid holes; overlapping windows and tasks are not duplicated',()=>{
  const rows=[task('A'),task('B'),task('C')];
  const slot=(start,end)=>({start:t(start),end:t(end),day:ctx.today});
  const plan=FQ.monthlyPreview(rows,[slot(60,120),slot(70,150),slot(-5,15)],{...ctx,calendar:[event(72,86)]});
  assert.deepEqual(json(plan.map(x=>[x.taskId,x.start,x.end])), [['A',t(86),t(101)],['B',t(101),t(116)],['C',t(116),t(131)]]);
});


test('optional work windows, exact minutes and configurable rest length',()=>{
  const active=event(-15,45,'work-window');
  const future=event(5,80,'work-window');
  assert.equal(FQ.availability(t(0),t(100),[future],0,{requireWindow:true,steps:null}).minutes,0);
  assert.equal(FQ.availability(t(0),t(100),[active,event(29,50)],0,{requireWindow:true,steps:null}).minutes,29);
  assert.equal(FQ.availability(t(0),t(100),[active],5,{steps:[12,35]}).minutes,35);
  assert.equal(FQ.breakSuggestion({now:t(0),minutes:10,events:[],hasCandidate:false,maxRest:6}).minutes,6);
});
