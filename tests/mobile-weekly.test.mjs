import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';

const server = readFileSync(new URL('../apps-script/MobileServer.gs', import.meta.url), 'utf8');
const html = readFileSync(new URL('../apps-script/Mobile.html', import.meta.url), 'utf8');
const report = {count:1, minutes:35, days:[
  {date:'2026-01-05', count:0, minutes:0},
  {date:'2026-01-06', count:1, minutes:35},
]};

function serverFixture({allowed=true, weekly=()=>report}={}) {
  const sheet={getId:()=> 'fixture-id'}, now=1234;
  let opened=0, read=0;
  const vars = {FQ_MOBILE_ENABLED:'true', FQ_MOBILE_OWNER:'owner@example.test', FQ_MOBILE_SHEET_ID:'fixture-id'};
  const context={
    PropertiesService:{getScriptProperties:()=>({getProperty:key=>vars[key]})},
    Session:{
      getActiveUser:()=>({getEmail:()=>allowed?vars.FQ_MOBILE_OWNER:'other@example.test'}),
      getEffectiveUser:()=>({getEmail:()=>vars.FQ_MOBILE_OWNER}),
    },
    SpreadsheetApp:{openById:()=>{opened++;return sheet;}},
    fqSnapshot_: ss=>({ss,now,today:'2026-01-06',tasks:[],zone:'UTC'}),
    fqTodayRows_:()=>[],
    fqSummary_:()=> 'summary',
    fqWeeklyReport_: (ss,t)=>{ assert.equal(ss,sheet); assert.equal(t,now); read++; return weekly(); },
  };
  runInNewContext(server,context);
  return {load:context.fqMobileLoad,counters:()=>[opened,read]};
}

test('mobile weekly report uses the same authorized spreadsheet',()=>{
  const x=serverFixture();
  assert.equal(x.load().weekly,report);
  assert.deepEqual(x.counters(),[1,1]);
});
test('unauthorized callers do not open or read the spreadsheet',()=>{
  const x=serverFixture({allowed:false});
  assert.throws(x.load,/restricted/);
  assert.deepEqual(x.counters(),[0,0]);
});
test('weekly read failure cannot disable other controls',()=>{
  const x=serverFixture({weekly:()=>{throw Error('unavailable');}});
  const output=x.load();
  assert.equal(output.weekly,null);
  assert.equal(output.summary,'summary');
});

function uiFixture(initial) {
  class Element {
    constructor() { this.children=[]; this.handlers={}; }
    set textContent(text) { this.text=text; this.children=[]; }
    get textContent() { return this.text; }
    replaceChildren() { this.children=[]; }
    append(...items) { this.children.push(...items); }
    addEventListener(name,fn) { this.handlers[name]=fn; }
  }
  const nodes=new Map();
  const el=id=>{if(!nodes.has(id)) nodes.set(id,new Element());return nodes.get(id);};
  const calls=[];
  let response=initial;
  const runner={
    withFailureHandler(){return this;},
    withSuccessHandler(handler){return {...this,handler};},
    fqMobileLoad(){calls.push('load'); this.handler({day:'2026-01-06',summary:'Available',events:[],working:[],resume:[],weekly:response});},
  };
  runInNewContext(html.match(/<script>([\s\S]*?)<\/script>/)[1],{
    document:{getElementById:el,createElement:()=>new Element(),querySelectorAll:()=>[]},
    google:{script:{run:runner}},
  });
  return {el,calls,reload(value){response=value;el('reload').handlers.click();}};
}

test('native disclosure starts folded and renders totals and daily details without a second request',()=>{
  assert.match(html,/<details id="weekly">\s*<summary>/);
  const ui=uiFixture(report);
  assert.equal(ui.el('week-total').textContent,'1件・35分');
  assert.equal(ui.el('week-days').children[1].children[0].dateTime,'2026-01-06');
  assert.equal(ui.el('week-days').children[1].children[1].textContent,'1件・35分');
  assert.equal(ui.el('week-empty').hidden,true);
  assert.deepEqual(ui.calls,['load']);
  assert.deepEqual(ui.el('weekly').handlers,{});
});

test('reload preserves disclosure state and replaces results, not tasks',()=>{
  const ui=uiFixture(report);
  ui.el('weekly').open=true;
  ui.reload(null);
  assert.equal(ui.el('weekly').open,true);
  assert.equal(ui.el('week-total').textContent,'');
  assert.equal(ui.el('week-days').children.length,0);
  assert.match(ui.el('week-empty').textContent,/取得できません/);
  assert.equal(ui.el('summary').textContent,'Available');
  ui.reload({count:0,minutes:0,days:[]});
  assert.equal(ui.el('week-total').textContent,'0件・0分');
  assert.match(ui.el('week-empty').textContent,/まだありません/);
});
