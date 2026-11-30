import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import { selectTasks, advanceStatus } from './queue.mjs';

const make = (id, due, priority='normal', status='open', minutes=10, device='any') =>
  ({ id, due, priority, status, minutes, device });
test('sort by overdue/today then due date then priority; waiting never recommended', () => {
  const r = selectTasks([
    make(1,'2030-06-02','high'),make(2,'2030-06-01','low'),make(3,'2030-06-01','high'),
    make(4,'2030-05-31'),make(5,'2030-05-30','high','waiting'),make(6,undefined)
  ], '2030-06-01', 'phone', 30);
  assert.deepEqual(r.eligible.map(x=>x.id), [4,3,2,1,6]);
  assert.deepEqual(r.waiting.map(x=>x.id), [5]);
});
test('minimum and exact duration; device constraints; completion immutable and waiting untouched', () => {
  const base = [make(1,undefined,'high','open',30,'phone'),make(2,undefined,'high','waiting'),make(3,undefined)];
  const r = selectTasks(base,'2030-06-01','phone',30);
  assert.deepEqual(r.eligible.map(x=>x.id), [1,3]);
  assert.deepEqual(selectTasks(base,'2030-06-01','phone',10).unavailable.map(x=>x.id),[1]);
  assert.deepEqual(advanceStatus(advanceStatus(base,1),2).map(x=>x.status),['done','waiting','open']);
  assert.equal(base[0].status,'open');
});
test('standalone page actual script: change time, complete through empty, reset; no external loads', () => {
  const html=readFileSync(new URL('index.html',import.meta.url),'utf8');
  assert.doesNotMatch(html,/https?:|\bsrc=|fetch\(|localStorage|sessionStorage/);
  const makeElement = (value="") => ({
    value, handlers:{}, children:[], textContent:"",
    addEventListener(event,fn){this.handlers[event]=fn;},
    replaceChildren(...nodes){this.children=nodes;},
  });
  const nodes=Object.fromEntries(['minutes','device','next','complete','eligible','unavailable','waiting','done','reset'].map(id=>[id,makeElement()]));
  nodes.minutes.value="30"; nodes.device.value="any";
  runInNewContext(html.split('<script>')[1].split('</script>')[0], {document:{
    getElementById:id=>nodes[id],createElement:()=>makeElement(),
  }});
  assert.match(nodes.next.textContent,/案内文/);
  assert.match(nodes.done.children[0].textContent,/日程の候補を送る/);
  nodes.minutes.value="10"; nodes.minutes.handlers.change();
  nodes.complete.handlers.click();
  assert.match(nodes.next.textContent,/会場/);
  nodes.complete.handlers.click();
  assert.equal(nodes.complete.disabled,true);
  assert.match(nodes.waiting.children[0].textContent,/回答が届いたら/);
  nodes.reset.handlers.click();
  assert.match(nodes.next.textContent,/案内文/);
  assert.equal(nodes.complete.disabled,false);
});
