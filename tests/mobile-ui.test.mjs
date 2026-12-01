import fs from 'node:fs';
import vm from 'node:vm';
import {test} from 'node:test';
import assert from 'node:assert/strict';

test('mobile screen renders plain text and only applies after the user confirms',()=>{
  const html=fs.readFileSync(new URL('../apps-script/Mobile.html',import.meta.url),'utf8');
  function element() {
    return {textContent:'',disabled:false,open:false,children:[],handlers:{},
      addEventListener(k,fn){this.handlers[k]=fn;},showModal(){this.open=true;},close(){this.open=false;},
      append(...nodes){this.children.push(...nodes);},replaceChildren(){this.children=[];}};
  }
  const ids=Object.fromEntries(Array.from(html.matchAll(/id="([^"]+)"/g),m=>[m[1],element()]));
  const calls=[];
  const rows={day:'2030-03-12',summary:'使える時間: 30分',
    events:[{title:'<b>display as text</b>',when:'12:00–12:30',status:'scheduled',canStart:true,taskId:'DEMO-A'}],
    working:[],resume:[]};
  let success;
  const run={withFailureHandler(){return this;},withSuccessHandler(fn){success=fn;return this;},
    fqMobileLoad(){calls.push(['load']);success(rows);},
    fqMobilePreview(kind,id){calls.push(['preview',kind,id]);success({token:'test-receipt',message:'作業 A'});},
    fqMobileCommit(token){calls.push(['commit',token]);success({applied:true});}};
  vm.runInNewContext(html.match(/<script>([\s\S]*?)<\/script>/)[1],{
    document:{getElementById:id=>ids[id],querySelectorAll:()=>[],createElement:()=>element()},
    google:{script:{run}},
  });
  const row=ids.events.children[0];
  assert.match(row.textContent,/<b>display as text<\/b>/);
  row.children[0].handlers.click();
  assert.equal(ids.confirm.open,true);
  assert.deepEqual(calls,[['load'],['preview','today','DEMO-A']]);
  ids.cancel.handlers.click();
  ids.apply.handlers.click();
  assert.equal(calls.length,2);
  row.children[0].handlers.click();
  ids.apply.handlers.click();
  assert.deepEqual(calls.slice(-2),[['commit','test-receipt'],['load']]);
  assert.equal(ids.confirm.open,false);
  assert.equal(ids.message.textContent,'反映しました。');
});
