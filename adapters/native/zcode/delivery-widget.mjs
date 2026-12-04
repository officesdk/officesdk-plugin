import {renderCards} from '../../../packages/workspace/delivery-cards.mjs';

// Only the editor which received this request can reveal its existing tab.
function channel(id) {
  try { return new BroadcastChannel('officesdk-view-'+id); } catch { return null; }
}
export function bindSavedDelivery({app, connectPanel, openFile, current,report}) {
  const isCard=document.documentElement.hasAttribute('data-saved-files');
  const container=document.getElementById('file-card'),panel=document.getElementById('office-panel');
  let selected, files=[], initialize, mode;
  const owners=new Map();
  function track(request) {
    if(isCard || owners.has(request.requestId))return;
    const port=channel(request.requestId);
    if(!port)return;
    owners.set(request.requestId,port);
    port.onmessage=async ({data})=>{
      if(data?.type!=='activate'||!current())return;
      port.postMessage({type:'accepted',nonce:data.nonce});
      try {
        if((await app.requestDisplayMode({mode:'fullscreen'})).mode!=='fullscreen')throw Error('Side pane unavailable');
        await openFile(request.path);
        port.postMessage({type:'opened',nonce:data.nonce});
      } catch(error){port.postMessage({type:'failed',nonce:data.nonce,message:error.message})}
    };
  }
  function activateExisting(file) {
    const port=channel(file.id);
    if(!port)return Promise.resolve(false);
    return new Promise((resolve,reject)=>{
      const nonce=crypto.randomUUID();
      const finish=(fn,value)=>{clearTimeout(timer);port.close();fn(value)};
      let timer=setTimeout(()=>finish(resolve,false),450);
      port.onmessage=({data})=>{
        if(data?.nonce!==nonce)return;
        if(data.type==='accepted'){clearTimeout(timer);timer=setTimeout(()=>finish(reject,Error('The editor is still opening.')),10000)}
        if(data.type==='opened')finish(resolve,true);
        if(data.type==='failed')finish(reject,Error(data.message));
      };
      port.postMessage({type:'activate',nonce});
    });
  }
  async function display(next) {
    mode=next;
    if(!isCard)return;
    const side=next==='fullscreen' && !!selected;
    container.hidden=side;panel.hidden=!side;
    if(side) {
      initialize??=connectPanel().catch(e=>{initialize=undefined;throw e});
      await initialize;
      if(mode==='fullscreen')await openFile(selected.path);
    }
  }
  async function show(file) {
    if(await activateExisting(file))return;
    selected=file;
    const {mode}=await app.requestDisplayMode({mode:'fullscreen'});
    if(mode!=='fullscreen')throw Error('Side pane unavailable');
    await display(mode);
  }
  function setFiles(value) {
    files=value;container.hidden=false;container.replaceChildren();
    if(files.length===1)selected=files[0];
    renderCards({container,files,reservedSpace:true,open:show,report,
      resize:height=>{if(mode!=='fullscreen')app.sendSizeChanged({height}).catch(()=>{})},
      async tool(name,{path}) {
        const file=files.find(f=>f.path===path);
        const response=await app.callServerTool({name:name==='office_delivery_preview'?'delivery_preview':'delivery_reveal',arguments:{id:file.id}});
        if(response.isError)throw Error(response.content?.[0]?.text||name);
        return response;
      }
    });
    if(mode==='fullscreen')display(mode).catch(report);
  }
  return {isCard,setFiles,track,display,close(){for(const port of owners.values())port.close();owners.clear()}};
}
