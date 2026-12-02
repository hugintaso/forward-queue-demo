import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const source=fs.readFileSync(new URL('../apps-script/Code.gs',import.meta.url),'utf8');
const ctx=vm.createContext({console,Utilities:{
  formatDate(instant,tz) {
    const fields=new Intl.DateTimeFormat('en',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(instant);
    return ['year','month','day'].map(part=>fields.find(p=>p.type===part).value).join('-');
  }
}});
vm.runInContext(source,ctx);
const clean=value=>JSON.parse(JSON.stringify(value));

function fakeSheet(rows){
  const log={
    getRange(...args){return {getValues:()=>args[0]==='A1:B1'?[['completionDay','recordedMinutes']]:rows}},
    getLastRow:()=>1+rows.length,
    appendRow(row){rows.push([...row]);}
  };
  return {getSpreadsheetTimeZone:()=>'America/New_York',getSheetByName:name=>name==='FQ Completion Log'?log:null};
}

test('the civil week rolls over at local Monday even during daylight-saving changes',()=>{
  const ss=fakeSheet([]);
  ctx.fqRecordWeeklyCompletion_({ss},'2026-11-02T04:59:59Z',40);
  ctx.fqRecordWeeklyCompletion_({ss},'2026-11-02T05:00:00Z',12);
  ctx.fqRecordWeeklyCompletion_({ss},'2026-11-03T15:00:00Z',8);
  const a=clean(ctx.fqWeeklyReport_(ss,new Date('2026-11-02T04:59:59Z')));
  const b=clean(ctx.fqWeeklyReport_(ss,Date.parse('2026-11-03T15:00:00Z')));
  assert.deepEqual([a.days[6],a.count,a.minutes],[{date:'2026-11-01',count:1,minutes:40},1,40]);
  assert.deepEqual([b.days[0],b.days[1],b.days[6],b.count,b.minutes],[
    {date:'2026-11-02',count:1,minutes:12},{date:'2026-11-03',count:1,minutes:8},
    {date:'2026-11-08',count:0,minutes:0},2,20
  ]);
});

test('missing setup does not pretend to be a true zero, and invalid rows are not counted',()=>{
  assert.equal(ctx.fqWeeklyReport_({getSheetByName:()=>null},0),null);
  const rows=[['d:2026-11-02','fake'],['d:2026-11-02',-1]];
  const ss=fakeSheet(rows);
  ctx.fqRecordWeeklyCompletion_({ss},'2026-11-02T15:00:00Z',1.5);
  assert.equal(rows.length,2);
  assert.equal(ctx.fqWeeklyReport_(ss,Date.parse('2026-11-02T15:00:00Z')).count,0);
});

test('spreadsheet details are blank until the single checkbox is opened',()=>{
  const writes={};
  const dash={getRange:key=>({
    getValue:()=>'',isBlank:()=>true,
    insertCheckboxes(){return this;},
    setValue(value){writes[key]=value;},
    setValues(value){writes[key]=value;},
    setFormula(value){writes[key]=value;}
  })};
  ctx.fqInstallWeeklyReport_(fakeSheet([]),dash);
  assert.equal(writes.B13,false);
  assert.ok(writes.C13.includes('COUNTIF')&&!writes.C13.includes('$B$13'));
  assert.equal(writes['A15:C22'].length,8);
  for(const row of writes['A15:C22']) for(const f of row) assert.ok(f.startsWith('=IF($B$13,'));
  assert.ok(!('B8' in writes) && !('B10' in writes) && !('B11' in writes));
  assert.throws(()=>ctx.fqInstallWeeklyReport_(fakeSheet([]),{getRange:key=>({...dash.getRange(key),isBlank:()=>false})}),/already in use/);
});
