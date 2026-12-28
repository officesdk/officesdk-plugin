import test from 'node:test';
import assert from 'node:assert/strict';
import {workspaceTurn,verifySyncRequest,syncIntent} from '../src/tools/workspace-turn.mjs';

const text='用采购/order.xlsx 合计费用，行动项来自采购/notes.docx。把采购/deck.pptx 的“金额”和“安排”分别换成费用和行动项，另新建采购/memo.docx，确认后保存。';
const args={folder:'采购',workbook:'order.xlsx',notes:'notes.docx',presentation:'deck.pptx',
  oldTotalText:'金额',oldNoteText:'安排',newDocument:'memo.docx'};
test('small model focus is local, scoped, reversible and never dispatches tools',()=>{
  const hooks={},calls=[];
  const ctx={on:(name,fn)=>hooks[name]=fn,effect:fn=>hooks.dispose=fn()};
  const turn=workspaceTurn(ctx);
  function make(provider) {
    return {model:{current:()=>({provider})},ctx:{tools:{restrict(arg){calls.push(arg.allow);return ()=>calls.push('released')}}}};
  }
  const local=make('office-mlx'),remote=make('another');
  const claim=(agent,content=text)=>hooks['agent/inbox/claimed']({agent,message:{source:{kind:'user'},content:[{type:'text',text:content}]}});
  for (const other of ['只读检查','先预览，不保存。'+text,'先做质检。'+text,'不要保存。'+text,'合计 order.xlsx','替换文字并保存 note.docx']) assert(!syncIntent(other));
  claim(remote);
  claim({...local,session:{header:{origin:'side'}}});
  claim({...local,session:{id:'im-private'}});
  assert(!turn(remote));assert.equal(calls.length,0);
  claim(local);
  assert.equal(turn(local).text,text);
  assert.deepEqual(calls,[['skill','office_workspace']]);
  claim(local,'别的任务');
  assert(!turn(local));assert.equal(calls.at(-1),'released');
  claim(local);hooks['agent/status']({agent:local,status:'idle'});assert(!turn(local));
  claim(local);hooks.dispose();assert(!turn(local));assert.equal(calls.filter(x=>x==='released').length,3);
});
test('focused sync rejects invented paths, templates, omitted files and different currency',()=>{
  verifySyncRequest(text,args);
  for (const incorrect of [{folder:'其他'},{oldNoteText:'{{next}}'},{notes:undefined},{newDocument:'other.docx'},
    {folder:undefined},{workbook:'../order.xlsx'}])
    assert.throws(()=>verifySyncRequest(text,{...args,...incorrect}),/SYNC_REQUEST_MISMATCH/);
  assert.throws(()=>verifySyncRequest(text+'美元',args),/SYNC_REQUEST_MISMATCH/);
});

test('DSH receives lossless JSON for snapshots, conflict details and successful receipts',async()=>{
  const {registerOfficeWorkspace}=await import('../src/tools/office-workspace.mjs');
  let tool;
  const register=turn=>registerOfficeWorkspace({tools:{register:t=>{tool=t}}},{
    async officeWorkspace(sid,{action}){
      assert.equal(sid,'test');
      if (action==='calculate') throw Object.assign(Error('conflict'),{conflicts:[{text:'same',number:undefined}]});
      return {status:action==='sync'?'saved':'selected',files:[{sheets:undefined,unsaved:false}],error:undefined};
    },
  },turn);
  const exec={agent:{session:{id:'test'}}};
  register();
  assert.deepEqual(await tool.execute({action:'select'},exec),{status:'selected',files:[{unsaved:false}]});
  assert.deepEqual(await tool.execute({action:'calculate'},exec),{error:'conflict',conflicts:[{text:'same'}]});
  const scope={text};
  register(()=>scope);
  await assert.rejects(tool.execute({action:'select'},exec),/USE_SYNC/);
  assert.deepEqual(await tool.execute({action:'sync',...args},exec),{status:'saved',files:[{unsaved:false}]});
  await assert.rejects(tool.execute({action:'sync',...args},exec),/ALREADY_ATTEMPTED/);
});

import {syncMode} from '../src/tools/workspace-turn.mjs';
import {syncInputs} from '../src/host/workspace-sync.mjs';
import {directSync} from '../src/client/workspace-approval.mjs';

const message='请把「采购/order.xlsx」的费用加总，单位用元，行动项取「采购/notes.docx」第一段，来源只读。把「采购/deck.pptx」第 1 页的“金额”和“安排”分别替换为合计和行动项，另新建「采购/memo.docx」。同步保存两份目标并自动质检。';
const inputs=syncInputs({...args,unit:'元',slide:1});
test('an explicit per-turn sync request needs no repeated Apply, explicit review is respected',()=>{
  assert.equal(syncMode(message,inputs),'user_request');
  assert.equal(syncMode(message+'不用我逐份确认。',inputs),'user_request');
  assert.equal(syncMode(message.replace('同步保存','逐份确认后保存'),inputs),'review');
  assert.equal(syncMode(message.replace('同步保存','先预览再保存'),inputs),'review');
  assert.equal(syncMode('',inputs),'review');
  assert.throws(()=>syncMode(message+'请别替换。',inputs),/PREVIEW_ONLY/);
  assert.throws(()=>syncMode(message.replace('采购/deck.pptx','其他采购/deck.pptx'),inputs),/MISMATCH/);
  assert.throws(()=>syncMode(message,{...inputs,oldTotalText:'费用'}),/MISMATCH/);
  assert.throws(()=>syncMode(message.replace('deck.pptx','deck.pptx.old'),inputs),/MISMATCH/);
  for(const deny of ['不要保存','只预览','不要自动写入','禁止同步','先不改动','do not save','preview only']){
    assert.throws(()=>syncMode(deny+'。'+message,inputs),/PREVIEW_ONLY/);
  }
});
test('a tool cannot enlarge scope, change currency, swap roles, slide or placeholders',()=>{
  for(const change of [{workbook:'order.xlsx',folder:undefined},{workbook:'wrong/order.xlsx'},
    {unit:'美元'},{slide:2},{oldTotalText:'安排',oldNoteText:'金额'},{oldNoteText:'其他'},
    {notes:'采购/memo.docx',newDocument:'采购/notes.docx'},{newDocument:undefined}]){
    assert.throws(()=>syncMode(message,{...inputs,...change}),/MISMATCH/);
  }
});
test('no model argument can arm a direct write, the grant expires and cannot be replayed',async()=>{
  const {registerOfficeWorkspace}=await import('../src/tools/office-workspace.mjs');
  const hooks={},permits=[];
  let tool;
  const ctx={on:(name,f)=>hooks[name]=f,tools:{register:spec=>tool=spec}};
  const turn=workspaceTurn(ctx);
  const agent={session:{id:'local',header:{}},model:{current:()=>({provider:'deepseek-account'})}};
  registerOfficeWorkspace(ctx,{officeWorkspace:async (id,a,s,live)=>{
    permits.push(live);return {status:'saved'};
  }},turn);
  const call=()=>tool.execute({action:'sync',...args,unit:'元',confirmed:true,direct:true},{agent});
  await call();
  assert.equal(permits.at(-1),undefined);
  const claim=(kind,text)=>hooks['agent/inbox/claimed']({agent,message:{source:{kind},content:[{type:'text',text}]}});
  claim('tool',message);await call();assert.equal(permits.at(-1),undefined);
  claim('user',message);await call();assert.equal(permits.at(-1)(),true);
  await assert.rejects(call(),/ALREADY_ATTEMPTED/);
  hooks['agent/status']({agent,status:'idle'});assert.equal(permits.at(-1)(),false);
  claim('user',message+'请先确认。');await call();assert.equal(permits.at(-1),undefined);
  assert.equal(permits.length,4);
});
test('direct editor operations are restricted to intended text operations on clean views',()=>{
  const command={workspaceView:'v',workspaceEdit:{revision:0,direct:true},
    ops:[{op:'setText',shapeId:'t',slideId:'s',text:'120.00 元'}]};
  const check=(input,kind='pptx',state={},danger=false)=>directSync(input,{danger},{state},kind);
  assert.ok(check(command));
  assert.ok(check({...command,ops:[{op:'setText',paragraph:0,text:'total'},{op:'insertParagraph',at:'end',text:'action'}]},'docx'));
  assert.equal(check({...command,workspaceEdit:{revision:1}}),false);
  for(const bad of [{workspaceView:''},{ops:[]},{ops:[{op:'deleteShape',text:'x'}]},{ops:[{op:'insertImage',text:'x'}]}]){
    assert.throws(()=>check({...command,...bad}),/NOT_SAFE/);
  }
  assert.throws(()=>check(command,'xlsx'),/NOT_SAFE/);
  for(const flag of ['dirty','unstaged','unsaved'])assert.throws(()=>check(command,'pptx',{[flag]:true}),/NOT_SAFE/);
  assert.throws(()=>check(command,'pptx',{generating:{stopped:true}}),/NOT_SAFE/);
  assert.throws(()=>check(command,'pptx',{},true),/NOT_SAFE/);
});
