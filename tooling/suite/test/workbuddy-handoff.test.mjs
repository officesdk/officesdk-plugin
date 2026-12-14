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

function sheetWidget() {
  const html=readFileSync(new URL('../../../adapters/native/workbuddy/web/widget.html',import.meta.url),'utf8');
  const source=html.slice(html.indexOf('async function display('),html.indexOf("addEventListener('message',e=>"));
  const id='d'.repeat(64), calls=[], selected=[], observers=[];
  const document=Object.assign(new EventTarget(),{hidden:false,documentElement:{}});
  class Observer {
    constructor(callback) { this.notify=visible=>{if(!this.stopped) callback([{isIntersecting:true,isVisible:visible}])};observers.push(this); }
    observe(el) {assert.equal(el,document.documentElement)}
    disconnect() {this.stopped=true}
  }
  const state={URL,document,AbortController,IntersectionObserver:Observer,IntersectionObserverEntry:class {get isVisible(){return false}},
    origin:null,session:'first',requestedSession:'first',files:new Map(),panes:new Map(),cancelPendingSheet:null,
    select:async key=>selected.push(key),enqueue:task=>task(),render:()=>{},synchronize:async(...args)=>calls.push(args)};
  const display=vm.runInNewContext(source+';display',state);
  return {id,state,observers,calls,selected,display:(status='opening')=>display({
    structuredContent:{fileName:'entry.xlsx',status},_meta:{launch:'http://127.0.0.1:50123/edit/'+id,panelTool:'spreadsheet_create'}
  })};
}

test('WorkBuddy ignores covered creation results and waits for a visible sheet',async()=>{
  const {id,display,calls,selected,observers,state}=sheetWidget();
  await display();
  assert.deepEqual(calls,[[id,'open','spreadsheet_create',true]]);
  observers[0].notify(false);
  assert.equal(selected.length,0);
  state.document.hidden=true;
  observers[0].notify(true);
  assert.equal(selected.length,0);
  state.document.hidden=false;
  state.document.dispatchEvent(new Event('visibilitychange'));
  state.document.dispatchEvent(new Event('pointerdown'));
  assert.deepEqual(selected,[id]);
});

test('WorkBuddy resumes one native sheet and ignores a superseded creation widget',async()=>{
  const {id,display,selected,observers}=sheetWidget();
  await display();
  await display('resumed');
  observers[0].notify(true);
  assert.deepEqual(selected,[id]);
});

test('WorkBuddy never activates a delayed sheet after a conversation change',async()=>{
  const {display,state,observers,selected}=sheetWidget();
  await display();
  state.requestedSession='next';
  observers[0].notify(true);
  assert.deepEqual(selected,[]);
});
