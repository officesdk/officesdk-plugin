import {routeEditorEvent} from '../../../../packages/workspace/host-interactions.mjs';
import {editorReviewPort} from '../../../../packages/workspace/editor-change-rail.mjs';
import {bindPanelLanguage} from '../../../../packages/workspace/panel-language.mjs';
import {applyOfficeLanguage} from '../../../../packages/workspace/ui-locale.mjs';
import {rememberFileZoom} from '../../../../packages/workspace/file-zoom.mjs';
import {applyCompletedView,clientFontPixels} from '../../../../packages/workspace/completed-view.mjs';
import {installFileToolbar,showFileSaveState} from '../../../../packages/workspace/file-actions.mjs';
import {executeRibbonAction} from '../../../../packages/workspace/ribbon-actions.mjs';
'use strict';
const $=id=>document.getElementById(id), frame=$('editor');
if(new URLSearchParams(location.search).has('paneRelay')){
  // This frame never mounts a file. Bind only to the embedding app and this
  // URL's random per-document channel, without sending a path or document URL.
  window.addEventListener('message',e=>{
    if(e.source!==window.parent||e.data?.type!=='office:relay'||!e.ports[0])return;
    const control=e.ports[0];
    const channel=new BroadcastChannel('office-pane:'+location.pathname);
    control.onmessage=({data})=>channel.postMessage(data);
    channel.onmessage=({data})=>control.postMessage(data);
    window.addEventListener('pagehide',()=>{channel.close();control.close()},{once:true});
  },{once:true});
}else startShell();

function startShell(){
applyOfficeLanguage(document,new URLSearchParams(location.search).get('lang')||navigator.language);
const localMessage=bindPanelLanguage(document,'header .actions, #plan label, #plan option, #plan button');
const pending=new Map(),outerCalls=new Map();
const delivering=new Map();
let submittedPlan=false,starting=false;
let port,initial,view,events,ready=false,changed=0,savedRevision=0,saveRevision;
function updateTheme(appearance){
  if(appearance!=='dark'&&appearance!=='light')return;
  document.documentElement.dataset.officeTheme=appearance;
  document.documentElement.style.colorScheme=appearance;
  if(frame.contentDocument?.documentElement)frame.contentDocument.documentElement.dataset.officeTheme=appearance;
}
function notice(message){
  const status=$('notice');
  status.textContent=localMessage(message);
  status.title=status.textContent;
}
function showError(message){$('problem').textContent=localMessage(message)}
const guard=fn=>async(...args)=>{try{return await fn(...args)}catch(e){showError(e.message)}};
async function api(route,body){
  const res=await fetch(route,body===undefined?{}:{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
  const data=await res.json();if(!res.ok)throw Error(data.error||'操作失败');return data;
}
function request(map,send){
  const id=crypto.randomUUID();
  return new Promise((resolve,reject)=>{
    const timer=setTimeout(()=>{map.delete(id);reject(Error('编辑器响应超时'))},75000);
    map.set(id,(ok,value)=>{clearTimeout(timer);map.delete(id);ok?resolve(value):reject(Error(String(value)))});
    send(id);
  });
}
const outer=(type,args={})=>request(outerCalls,id=>port.postMessage({type,id,...args}));
const command=(op,args={})=>request(pending,id=>frame.contentWindow.postMessage({type:'officesdk:command',v:1,id:view.id,revision:1,command:'agent',op,args,requestId:id},location.origin));
async function submitSelection(m){
  const ref=m.references?.[0];
  let selection,settle;
  try{
    if(!view.writable||m.kind!=='region-batch'||m.references?.length!==1)throw Error('请选择一处可编辑的内容');
    selection=await api('selection',{view:view.id,request:{...ref,instruction:m.instruction}});
    // The agent may call the tool before the chat transport has returned its receipt.
    delivering.set(selection.id,new Promise(resolve=>{settle=resolve}));
    await outer('sendSelection',{selection:selection.id,message:selection.message});
    await command('selectionStatus',{requestId:m.requestId,ok:true,ids:[{number:ref.number,id:selection.id}]});
    showError('');
    settle(true);
  }catch(e){
    settle?.(false);
    if(selection)await api('selection',{view:view.id,id:selection.id,state:'cancelled'}).catch(()=>{});
    await command('selectionStatus',{requestId:m.requestId,ok:false,reason:'failed'});
    throw e;
  }finally{if(selection)delivering.delete(selection.id)}
}
// Installing the toolbar starts a version check, which requires a mounted view.
let updateActions;
const makeActions=()=>installFileToolbar({save:$('save'),more:$('more'),menu:$('menu'),release:{current:()=>view?.version,host:'Antigravity',beforeUpdate:saveOnLeave,check:()=>api('updateStatus',{}),install:version=>api('installUpdate',{version})},report:e=>showError(e.message),action:async key=>{
  if(key==='undo'||key==='redo')return view.suite==='presentation'?command('history',{action:key}):executeRibbonAction(frame.contentDocument,view.suite,key);
  if(key==='print')return view.suite==='sheet'?executeRibbonAction(frame.contentDocument,view.suite,key):command('print');
  if(['docx','xlsx','pptx'].includes(key)){
    const created=await api('new',{format:key});if(!created.cancelled)await outer('openCreated',{path:created.path});return;
  }
  if(key==='slideshow')return command(key);
  if(key==='copy'){await command('flush',{settle:true});const result=await api('copy',{});if(!result.cancelled)notice('已另存为 '+result.name);return}
  await api(key,{});
}});
function toolbar(){
  updateActions??=makeActions();
  $('save').disabled=!ready||!view.writable;
  updateActions(view.suite,ready,view.writable);
}
async function resumePlan(){
  const button=$('resumeButton');
  if(button.disabled)return;
  button.disabled=true;
  const prompt='继续在当前已确认的演示文稿中完成 '+view.slideCount+' 页，沿用本次会话的要求，保存并交付原件。';
  try{
    if(!initial.canMessage){
      if(!$('resume').hidden){
        await navigator.clipboard.writeText(prompt);
        button.textContent='已复制，请回原对话发送';
        return;
      }
      throw Error('manual');
    }
    await outer('resumePlan',{count:view.slideCount});
    $('resume').hidden=true;
  }catch{
    $('resume').hidden=false;
    $('resumeText').textContent=initial.canMessage?'已确认 '+view.slideCount+' 页，聊天未确认接收。':'请在原对话发送「'+prompt+'」';
    if(!initial.canMessage)button.textContent='复制继续生成指令';
  }finally{button.disabled=false}
}
$('resumeButton').onclick=guard(resumePlan);
async function mount(){
  const out=await api('mount',{blob:initial.blob,writable:initial.writable,ancestors:initial.ancestors,count:Number($('count').value),style:$('style').value});
  initial.blob=undefined;view=out;$('plan').hidden=true;
  $('title').textContent=initial.name;$('title').title=initial.name;
  const header=document.querySelector('header');header.dataset.suite=out.suite;header.hidden=false;toolbar();
  const entry=new URL(out.entry,location.href);
  entry.searchParams.set('lang',document.documentElement.lang);
  entry.searchParams.set('appearance',document.documentElement.style.colorScheme);
  entry.searchParams.set('zoomOwner','host');
  showError('');frame.hidden=false;frame.src=entry.href;notice('正在打开…');
}
function startEvents(){
  events=new EventSource('events');
  events.onmessage=guard(async({data})=>{
    const j=JSON.parse(data);
    if(j.op==='apply'||j.op==='saved'){submittedPlan=false;$('resume').hidden=true}
    if(j.op==='saved'){savedRevision=saveRevision;showFileSaveState($('save'),changed!==savedRevision?'dirty':j.automatic?'auto':'manual');if(j.finished)await applyCompletedView(frame.contentDocument,view.suite,clientFontPixels(document,initial.fontSize),j.points);showError('');notice('');return}
    try{
      let value;
      if(j.op==='hostWrite'){await outer('write',await api('blob'));value={written:true};}
      else if(j.op==='saveFlush'){saveRevision=changed;value=await command('flush');}
      else if(j.op==='rewrite'){
        const receipt=delivering.get(j.args.id);
        if(receipt&&!await receipt)throw Error('聊天未接收这条修改请求，请重新提交');
        try{value=await command('rewrite',j.args)}
        catch(error){await command('selectionStatus',{dropped:j.args.id});throw error}
      }
      else value=await command(j.op,j.args);
      await api('result',{id:j.id,ok:true,value});
    }catch(e){await api('result',{id:j.id,ok:false,value:e.message});showError(e.message)}
  });
  events.onerror=()=>notice('编辑器连接中断，正在重新连接…');
}
async function saveOnLeave(closing){
  // Switching tabs preserves a pending plan. Closing its tab cancels only the unconfirmed plan.
  if(closing && initial?.plan && !view && !submittedPlan){
    const response=await fetch('cancel-plan',{method:'POST'});
    if(!response.ok && response.status!==404)throw Error('未能取消演示计划，请重试');
    return;
  }
  if(!ready||!view.writable)return;
  await command('flush',{settle:true});
  if(changed!==savedRevision || view.dirty)await save(true);
}
async function save(automatic=false){
  const at=changed;$('save').disabled=true;
  try{await api('save',{automatic:automatic===true});view.dirty=false;notice('')}finally{$('save').disabled=!view.writable}
}
window.addEventListener('message',guard(async e=>{
  const m=e.data;
  if(e.source===window.parent&&!port&&m?.type==='office:init'&&e.ports.length===1){
    port=e.ports[0];initial=m;updateTheme(m.appearance);
    port.onmessage=({data})=>{
      if(data.type==='leave'){saveOnLeave(data.closing).then(()=>port.postMessage({type:'left',id:data.id}),error=>port.postMessage({type:'left',id:data.id,error:error.message}));return;}
      if(data.type==='focusMode'){
        initial.focusMode=data.focus===true;
        if(ready)command('documentUi',{focusMode:initial.focusMode}).catch(error=>showError(error.message));
        return;
      }
      if(data.type==='theme')updateTheme(data.appearance);
      else outerCalls.get(data.id)?.(data.ok,data.message);
    };
    if(m.plan){$('count').value=m.count??5;$('style').parentElement.hidden=m.designMode!=='template';$('style').value=m.style||'default';$('plan').hidden=false;return}
    await mount();return;
  }
  if(!view||e.source!==frame.contentWindow||e.origin!==location.origin||m?.v!==1||m.id!==view.id||m.revision!==1)return;
  if(m.type==='officesdk:agent-result'){pending.get(m.requestId)?.(m.ok,m.ok?m.result:m.message);return}
  if(m.type==='officesdk:ready'){
    if(ready||starting)return;
    starting=true;
    try {
      void rememberFileZoom(frame.contentDocument,view.suite,view.previousZoom,value=>api('zoom',{value}));
      await command('documentUi',{permission:'always',focusMode:initial.focusMode===true});
      if(view.creationArea)await command('documentUi',{beginCreation:view.creationArea});
      ready=true;toolbar();startEvents();notice(view.dirty?'已恢复未保存的修改':'');void outer('context').catch(()=>{});
      if(submittedPlan && view.suite==='presentation' && view.slideCount && !view.dirty){
        submittedPlan=false;
        await resumePlan();
      }
    } finally {starting=false}
    return;
  }
  if(m.type==='officesdk:dirty'){changed++;showFileSaveState($('save'),'dirty');notice('')}
  if(m.type==='officesdk:failed'){notice('');showError('编辑器加载失败：'+m.message)}
  if(m.type==='officesdk:save-request')await save();
  if(m.type==='officesdk:open-website')await outer('website');
  if(view.writable){
    view.review ??= editorReviewPort(frame,view.id,command);
    await routeEditorEvent({sendSelection:initial.canMessage ? submitSelection : undefined,editorChanges:view.review},m.type.slice('officesdk:'.length),m,command);
  }
  if(m.type==='officesdk:selection-update')await api('selection',{view:view.id,id:m.selection,state:m.state});
  if(m.type==='officesdk:document-ui'&&'chatSelection' in m)outer('context',{selection:m.chatSelection}).catch(()=>{});
}));
const website=$('officeWebsite');
if(website)website.onclick=guard(async e=>{e.preventDefault();await outer('website')});
$('save').onclick=guard(save);
frame.addEventListener('load',()=>{
  const doc=frame.contentDocument;
  if(!doc?.head)return;
  updateTheme(document.documentElement.style.colorScheme);
  // Writer and Sheet already inset the first tab label by 10px.
  const alignment=doc.createElement('style');
  alignment.textContent='.toolbar-ribbon-header:has(.toolbar-ribbon-header__tabs){padding-inline-start:2px!important}.ppt-ribbon .ppt-tabs{padding-inline-start:12px!important}';
  doc.head.append(alignment);
});
$('plan').onsubmit=guard(async e=>{e.preventDefault();const b=e.submitter;b.disabled=true;try{submittedPlan=true;await mount()}catch(error){submittedPlan=false;throw error}finally{b.disabled=false}});
window.addEventListener('pagehide',()=>{events?.close();port?.close()});

}
