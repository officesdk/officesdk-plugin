import {routeEditorEvent} from '../../../packages/workspace/host-interactions.mjs';
import {editorReviewPort} from '../../../packages/workspace/editor-change-rail.mjs';
import {mount} from '../../../packages/workspace/native-header.mjs';
(() => {
  const host=acquireVsCodeApi();
  const frame=document.querySelector('iframe');
  const status=document.querySelector('[role=status]');
  const entry=new URL(frame.dataset.entry);
  const view=entry.searchParams.get('view');
  const suite=document.body.dataset.suite;
  const post=extra=>frame.contentWindow.postMessage({type:'office:workspace-view',view,suite,...extra},entry.origin);
  send({kind:'webviewStarted',view});
  const chrome=mount(document.querySelector('#chrome'),{suite,nonce:document.currentScript.nonce,run:id=>id==='copyFeedbackEmail'?request(reply=>send({kind:'action',id,requestId:reply})):send({kind:'action',id}),report:e=>status.textContent=e.message,release:{current:OFFICE_VERSION}});
  function send(message){host.postMessage(message)}
  function command(message){
    frame.contentWindow.postMessage({...message,type:'officesdk:command',v:1,id:view,revision:1,command:'agent'},entry.origin);
  }
  const requests=new Map();
  function request(dispatch){
    const requestId=crypto.randomUUID();
    return new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>{requests.delete(requestId);reject(Error('Editor request timed out.'))},15000);
      requests.set(requestId,m=>{clearTimeout(timer);requests.delete(requestId);m.ok?resolve(m.result):reject(Error(m.message))});
      dispatch(requestId);
    });
  }
  function editorCommand(op,args){return request(requestId=>command({requestId,op,args}))}
  const review=editorReviewPort(frame,view,editorCommand,{nonce:document.currentScript.nonce});
  window.addEventListener('message',event=>{
    if(event.source!==frame.contentWindow && event.data?.kind==='copy-result'){
      requests.get(event.data.requestId)?.(event.data);return;
    }
    if(event.source===frame.contentWindow){
      const m=event.data;
      if(event.origin===entry.origin&&m?.type==='office:zoom'&&m.view===view){send({kind:'zoom',value:m.value});return}
      if(event.origin===entry.origin&&m?.id===view&&m.type==='officesdk:ready')post({init:true,theme:document.body.classList.contains('vscode-dark')?'dark':'light'});
      if(event.origin!==entry.origin||m?.v!==1||m.id!==view||m.revision!==1||!m.type?.startsWith('officesdk:'))return;
      if(m.type==='officesdk:agent-result' && requests.has(m.requestId)){requests.get(m.requestId)(m);return}
      if(m.type==='officesdk:document-ui'){
        void routeEditorEvent({editorChanges:review},m.type.slice('officesdk:'.length),m,editorCommand).catch(e=>status.textContent=e.message);
      }
      send({kind:'frame',event:m});
    }else if(event.data?.kind==='command')command(event.data);
    else if(event.data?.kind==='completed')post({completed:true});
    else if(event.data?.kind==='status'){
      const t=event.data.text;
      if(['有未保存修改','可编辑','只读','已保存'].includes(t)){chrome.state(t==='有未保存修改'?'dirty':'manual',true,t!=='只读');status.textContent=''}else status.textContent=t;
    }
  });
  new MutationObserver(()=>post({theme:document.body.classList.contains('vscode-dark')?'dark':'light'})).observe(document.body,{attributes:true,attributeFilter:['class']});
  entry.searchParams.set('parentOrigin',location.origin);
  frame.src=entry.href;
})();
