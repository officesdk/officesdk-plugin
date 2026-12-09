import {routeEditorEvent} from '../../../../../packages/workspace/host-interactions.mjs';
import {editorReviewPort} from '../../../../../packages/workspace/editor-change-rail.mjs';
import {mountFilePanel} from './file-panel.mjs';
import {officeLanguage,applyOfficeLanguage} from '../../../../../packages/workspace/ui-locale.mjs';
import {renderCards} from '../../../../../packages/workspace/delivery-cards.mjs';
import {mount,completed,localZoomStore,rememberFileZoom} from '../../../../../packages/workspace/native-header.mjs';
import {executeRibbonAction} from '../../../../../packages/workspace/ribbon-actions.mjs';
const el=id=>document.getElementById(id);
const params=new URL(location.href).searchParams;
applyOfficeLanguage(document, params.get('lang'));
const english=officeLanguage(document)==='en';
const file=params.get('file');
const displayName=file?.split('/').pop();
const folder=file?.startsWith('/')?file.slice(0,file.lastIndexOf('/')):params.get('folder');
const library=folder?'/office?folder='+encodeURIComponent(folder):'/office';
function inFolder(name){return folder?folder+'/'+name:name}

let parentPanel;
try{if(parent!==window)parentPanel=parent.officeMiniPanel;}catch{}
if(file&&!parentPanel)await mountFilePanel(location.href,library);
else await startEditor();
async function startEditor(){
if(english){
  const captions={'#newFile':'New','#newForm h2':'New','#cancel':'Cancel','#newForm footer button:last-child':'Continue','#copyForm h2':'Save As','#cancelCopy':'Cancel','#copyForm footer button:last-child':'Save a Copy','#updateDialog h2':'Update OfficeSDK','#dismissUpdate':'Close'};
  for(const [selector,label] of Object.entries(captions))document.querySelector(selector).textContent=label;
  for(const [id,label] of [['name','File name'],['copyName','File name'],['intent','Purpose']])el(id).parentElement.firstChild.textContent=label;
  el('name').placeholder='Meeting notes.docx';el('intent').placeholder='For example, meeting notes';el('frame').title='OfficeSDK editor';
}
let creationArea,view,events,dirty=false,isReady=false,selected={},update=null;
const readOnly=new URL(location.href).searchParams.get('mode')==='view';
const suite=/\.pptx$/i.test(file)?'presentation':/\.xlsx$/i.test(file)?'sheet':'document';
let saveKind='manual',generating=params.get('create')==='1';
async function leave(){
  if(view && isReady && !readOnly){await frameOp('flush',{settle:true});if(dirty)await save(true);}
}
async function close(){
  await leave();
  if(view)await api('/view/'+view+'/close',{});
  events?.close();
}
const openInPanel=parentPanel?.connect(window,{leave,close}) || (href=>location.assign(href));
const frameDoc=()=>el('frame').contentDocument;
const chrome=mount(el('chrome'),{suite,run,report:error,release:{current:OFFICE_VERSION}});
function sync(){chrome.state(dirty?'dirty':saveKind,isReady,!readOnly)}
async function run(id){
  const route='/view/'+view+'/';
  if(id==='save')return save();
  if(id==='copyFeedbackEmail'||id==='reveal'||id==='website')return api(route+id,{});
  if(id==='copy'){el('copyName').value=displayName.replace(/(\.[^.]+)$/,'-副本$1');el('saveDialog').showModal();return}
  if(['docx','xlsx','pptx'].includes(id)){
    await leave();
    const created=await api(route+'new',{format:id});await openInPanel(created.path);return;
  }
  if(id==='print'&&suite==='sheet')return executeRibbonAction(frameDoc(),suite,'print');
  return frameOp(id);
}
const review=editorReviewPort(el('frame'),file,frameOp);
async function draftSelection(m){
  const ref=m.references?.[0];
  if(!ref || m.references.length!==1 || !ref.anchor || !m.instruction?.trim())return {ok:false,reason:'no-target'};
  const selection={file,kind:ref.kind,anchor:ref.anchor,original:ref.original,...(ref.cells && {cells:ref.cells})};
  const ticket=await api('/view/'+view+'/selection',selection);
  const text=(english?'Editing ':'正在编辑 ')+displayName+'\n'+m.instruction+'\n'+'selection_rewrite '+JSON.stringify({...selection,...ticket});
  const result=await window.mcode.miniapp.message.append(text);
  if(result?.isError || result===false)throw Error(english?'Could not add to chat.':'未能添加到对话。');
  return {ok:true,drafted:true};
}
const pending=new Map();
function frameOp(op,args={}){
  if(!isReady)return Promise.reject(Error('请等待编辑器就绪'));
  const id=crypto.randomUUID();return new Promise((resolve,reject)=>{
    const timer=setTimeout(()=>{pending.delete(id);reject(Error('编辑器响应超时'))},15000);
    pending.set(id,m=>{clearTimeout(timer);m.ok?resolve(m.result):reject(Error(m.message))});
    el('frame').contentWindow.postMessage({type:'officesdk:command',v:1,id:view,revision:1,command:'agent',requestId:id,op,args},location.origin);
  });
}
function markSaved(automatic=false){dirty=false;saveKind=automatic?'auto':'manual';sync()}
function error(e){el('error').hidden=false;el('error').textContent=e.message}
async function api(url,value){
  const response=await fetch(url,value===undefined?{}:{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(value)});
  const data=await response.json();if(!response.ok)throw Error(data.error||'无法完成操作');return data;
}
function action(id,fn){el(id).onclick=async()=>{try{el('error').hidden=true;await fn()}catch(e){error(e)}}}
function progress(p){if(p)el('progress').textContent=p.done+' / '+p.total+(english?' slides':' 页')}
async function save(automatic=false){
  await api('/view/'+view+'/save',{automatic});markSaved(automatic);
}
function listen(){
  events=new EventSource('/view/'+view+'/events');
  events.onopen=()=>{isReady=true;sync()};
  events.onerror=()=>{isReady=false;sync()};
  events.onmessage=event=>{
    const msg=JSON.parse(event.data);
    if(msg.saved){markSaved(msg.automatic);if(msg.finished&&generating){generating=false;awaitCompleted()}return}
    if(msg.progress){progress(msg.progress);return}
    el('frame').contentWindow.postMessage({type:'officesdk:command',v:1,id:view,revision:1,command:'agent',requestId:msg.id,op:msg.op,args:msg.args},location.origin);
  };
}
window.addEventListener('message',async e=>{
  const m=e.data;
  if(e.origin!==location.origin||e.source!==el('frame').contentWindow||m?.v!==1||m.id!==view||m.revision!==1)return;
  try{
    if(m.type==='officesdk:ready'&&!events){
      if(creationArea){isReady=true;await frameOp('documentUi',{beginCreation:creationArea});creationArea=undefined}
      listen();
    }
    if(m.type==='officesdk:failed')throw Error(m.message);
    if(!readOnly && ['officesdk:selection-request','officesdk:document-ui'].includes(m.type)){
      try{await routeEditorEvent({draftSelection:typeof window.mcode?.miniapp?.message?.append==='function' && draftSelection,editorChanges:review},m.type.slice('officesdk:'.length),m,frameOp)}
      catch(err){if(m.type==='officesdk:selection-request')await frameOp('selectionStatus',{requestId:m.requestId,ok:false,reason:'failed'});throw err}
    }
    if(m.type==='officesdk:dirty'){dirty=true;sync()}
    if(m.type==='officesdk:save-request')await save();
    if(m.type==='officesdk:agent-result'&&pending.has(m.requestId)){pending.get(m.requestId)(m);pending.delete(m.requestId);return}
    if(m.type==='officesdk:agent-result')await api('/view/'+view+'/result',{id:m.requestId,ok:m.ok,value:m.ok?m.result:m.message});
  }catch(e){error(e)}
});
window.addEventListener('pagehide',()=>events?.close());
function awaitCompleted(){void completed(frameDoc(),suite).catch(error)}
document.addEventListener('visibilitychange',()=>{if(document.hidden&&dirty&&isReady)void save(true).catch(error)});
action('cancelCopy',()=>el('saveDialog').close());
el('copyForm').onsubmit=async e=>{e.preventDefault();try{await api('/view/'+view+'/copy',{file:el('copyName').value});el('saveDialog').close()}catch(e){el('saveDialog').close();error(e)}};
action('newFile',()=>el('newDialog').showModal());
action('cancel',()=>el('newDialog').close());
el('newForm').onsubmit=async event=>{
  event.preventDefault();
  const file=inFolder(el('name').value),intent=el('intent').value;
  try{
    if(/\.pptx$/i.test(file)){
      const message=window.mcode?.miniapp?.message;
      if(!message?.append)throw Error('请回到 MiniMax 聊天，输入要创建的演示文件名。');
      await message.append('请创建《'+file+'》'+(intent?'，用途为'+intent:'')+'。请在聊天中让我确认页数，按内容自由排版。');
      el('newDialog').close();
      return;
    }
    const out=await api('/create',{file,intent});location.assign(out.path);
  }catch(e){el('newDialog').close();if(e?.code!=='user_cancelled')error(Error(e?.message||'请回到聊天输入框继续。'))}
};
function icon(file,role){return '/icons/'+role+'/'+file.split('.').pop().toLowerCase()+'.png'}
try{
  if(file){
    const query=new URL(location.href).searchParams;
    if(query.get('create')==='1'){
      const created=await api('/from-chat',{file,intent:query.get('intent'),count:Number(query.get('count')),style:query.get('style')});
      history.replaceState(null,'',created.path);
    }
    const out=await api('/mount',{file,mode:readOnly?'view':'edit'});
    if(out.awaitingChatAnswer){
      if(parentPanel)throw Error(english?'Confirm the slide plan in chat first.':'请先在聊天中确认演示方案。');
      location.replace(library);
    }else{
      creationArea=out.creationArea;generating=generating||!!creationArea;view=out.id;document.title=displayName;
      const fav=document.createElement('link');fav.rel='icon';fav.href=icon(file,'A');document.head.append(fav);
      progress(out.progress);el('desk').hidden=false;const zoom=localZoomStore(window,file),entry=new URL(out.entry,location.href);
      entry.searchParams.set('lang',document.documentElement.lang);
      if(zoom.read())entry.searchParams.set('previousZoom',zoom.read());
      el('frame').addEventListener('load',()=>{const d=frameDoc();d.documentElement.dataset.officeTheme=matchMedia('(prefers-color-scheme:dark)').matches?'dark':'light';void rememberFileZoom(d,suite,zoom.read(),v=>zoom.write(v));},{once:true});
      el('frame').src=entry.href;
    }
  }else{
    const {files,workspace}=await api('/files'+(folder?'?folder='+encodeURIComponent(folder):''));
    el('library').hidden=false;el('folder').textContent=workspace;
    if(!files.length)el('files').textContent=english?'This folder has no Office files.':'此目录中还没有办公文件。';
    else renderCards({files:files.map(name=>({name,path:inFolder(name)})),
      container:el('files'),report:error,
      open:entry=>location.assign('/office?file='+encodeURIComponent(entry.path)),
      tool:(name,{path})=>api(name==='office_delivery_preview'?'/files/preview':'/files/reveal',{file:path})
    });
  }
}catch(e){error(e)}

}
