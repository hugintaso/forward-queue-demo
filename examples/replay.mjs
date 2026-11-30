import fs from 'node:fs';
import vm from 'node:vm';

const relative = path => new URL(path,import.meta.url);
const {FQ} = vm.runInNewContext(fs.readFileSync(relative('../apps-script/Core.gs'),'utf8')+'\n;({FQ});');
const fixture = JSON.parse(fs.readFileSync(relative('./scenario.json'),'utf8'));
const tasks = fixture.tasks.map(t=>({...t,start:t.start?Date.parse(t.start):null}));
const calendar = fixture.calendar.map(e=>({...e,start:Date.parse(e.start),end:Date.parse(e.end)}));
const ctx = {now:Date.parse(fixture.clock), horizon:Date.parse(fixture.horizon),today:fixture.today,device:fixture.device};
const free = FQ.availability(ctx.now,ctx.horizon,calendar);
const plan = FQ.startTask(tasks,calendar,ctx);
console.log(`空き時間: ${free.raw}分 → 運用の区切り: ${free.minutes}分`);
console.log(`前倒し: ${plan.action.taskId} / 元枠の補充: ${plan.replacement?.taskId || 'なし'}`);
const format = new Intl.DateTimeFormat('ja-JP',{
  timeZone:'Asia/Tokyo',hour:'2-digit',minute:'2-digit',hourCycle:'h23',
});
const span = e => format.format(e.start)+'–'+format.format(e.end);
const original = calendar.find(e=>e.id===plan.action.eventId);
const label = id => tasks.find(t=>t.id===id).title;
if (original && plan.replacement) {
  console.log('| 枠（日本時間） | 前倒し前 | 前倒し後 |');
  console.log('| --- | --- | --- |');
  console.log('| '+span(plan.action)+' | 空き | '+label(plan.action.taskId)+' |');
  console.log('| '+span(original)+' | '+label(original.taskId)+' | '+label(plan.replacement.taskId)+' |');
}
const working = tasks.map(t=>t.id===plan.action.taskId ? {...t,status:'working'} : t);
const next = FQ.finishTask(working,plan.action.taskId,17,true);
console.log(`完了: ${plan.action.taskId}（17分） / 着手可能: ${next.find(t=>t.id==='DEMO-B').status} / 返答確認: ${next.find(t=>t.id==='DEMO-C').status}`);
console.log('ローカルの架空データのみ。Googleへの通信・書き込みはありません。');
