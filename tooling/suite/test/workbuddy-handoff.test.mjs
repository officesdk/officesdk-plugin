import test from 'node:test';
import assert from 'node:assert/strict';
import {canRetirePanel} from '../../../adapters/native/workbuddy/src/views.mjs';

test('only retire an unresponsive WorkBuddy view after three missed state polls',()=>{
  const view={ready:true,lastContact:1000,clientDirty:false,d:{}};
  const doc={unsaved:false};
  assert.equal(canRetirePanel(view,doc,8499),false);
  assert.equal(canRetirePanel(view,doc,8500),true);
  for(const state of [{ready:false},{lastContact:undefined},{clientDirty:undefined},{clientDirty:true},{d:{generation:{}}},{d:{proposal:{}}}]){
    assert.equal(canRetirePanel({...view,...state},doc,12000),false);
  }
  for(const state of [{unsaved:true},{diskChanged:true},{stale:true},{unknown:true},{fault:true},{aiActive:1},{holds:new Set([1])}]){
    assert.equal(canRetirePanel(view,{...doc,...state},12000),false);
  }
});

import {readFileSync} from 'node:fs';
import vm from 'node:vm';
test('WorkBuddy replay restores a missing file label but never reads authority from a chat message',()=>{
  const html=readFileSync(new URL('../../../adapters/native/workbuddy/web/saved-file.html',import.meta.url),'utf8');
  const start=html.indexOf('function savedFileName('),end=html.indexOf("addEventListener('message'",start);
  const name=vm.runInNewContext(html.slice(start,end)+';savedFileName');
  const id='a'.repeat(64);
  assert.equal(name({structuredContent:{fileName:'A.xlsx'}}),'A.xlsx');
  assert.equal(name({content:[{type:'text',text:'bad'},{type:'text',text:JSON.stringify({name:'旧文件.docx'})}]}),'旧文件.docx');
  assert.equal(name({_meta:{fileUri:'officesdk-file://saved/'+id+'/%E6%97%A7.pptx'}}),'旧.pptx');
  assert.equal(name({_meta:{fileUri:'officesdk-file://saved/'+id+'/%xx'}}),'');
  assert.equal(name({content:[{type:'text',text:JSON.stringify({document:id})}]}),'');
  assert.match(html,/item=\{id:meta\.document/);
});
