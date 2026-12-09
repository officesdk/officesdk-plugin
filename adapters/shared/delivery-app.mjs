import {renderCards} from '../../packages/workspace/delivery-cards.mjs';
import {officeLabelsFor} from '../../packages/workspace/ui-locale.mjs';
import {applyHostContext} from './theme.mjs';
const notice=document.querySelector('[role=status]');
let origin,serial=0,shown=false,initialized=false,waitingFiles,inlinePreview=true;
const pending=new Map();
let reservedSpace=typeof DELIVERY_RESERVED_HEIGHT!=='undefined' && DELIVERY_RESERVED_HEIGHT>0;
const send=packet=>parent.postMessage({jsonrpc:'2.0',...packet},origin||'*');
function rpc(method,params){
  return new Promise((resolve,reject)=>{
    const id=++serial;
    const timer=setTimeout(()=>{pending.delete(id);reject(Error(officeLabelsFor(document).noResponse))},30000);
    pending.set(id,{resolve,reject,timer});send({id,method,params});
  });
}
async function tool(name,args){
  const r=await rpc('tools/call',{name,arguments:args});
  if(r.isError)throw Error(r.content?.[0]?.text||officeLabelsFor(document).openError);
  return r;
}
function show(files){
  if(shown||!files?.length)return;
  if(!initialized){waitingFiles=files;return}
  shown=true;
  renderCards({files,tool,inlinePreview,reservedSpace,
    focusWorkspace:NATIVE_DELIVERY_OPEN ? file=>tool('office_delivery_open',{path:file.path,focused:true}) : undefined,
    open:(file,focused)=>tool('office_delivery_open',{path:file.path,focused}),
    resize:height=>send({method:'ui/notifications/size-changed',params:{height}}),
    report:error=>{notice.textContent=error.message}});
}
addEventListener('message',({source,origin:sender,data:m})=>{
  if(source!==parent||m?.jsonrpc!=='2.0'||(origin&&sender!==origin))return;
  if(pending.has(m.id)&&!m.method){
    if(!origin&&sender!=='null')origin=sender;
    const p=pending.get(m.id);pending.delete(m.id);clearTimeout(p.timer);
    if(m.error)p.reject(Error(m.error.message));else p.resolve(m.result);
  }else if(m.method==='ui/notifications/tool-result')show(m.params?.structuredContent?.deliveryFiles);
  else if(m.method==='ui/notifications/host-context-changed')applyHostContext(m.params);
  else if(m.method==='ui/resource-teardown')send({id:m.id,result:{}});
});
rpc('ui/initialize',{appInfo:{name:'OfficeSDK',version:OFFICE_VERSION},protocolVersion:'2026-01-26',appCapabilities:{availableDisplayModes:['inline']}})
  .then(r=>{
    const modes=r.hostContext?.availableDisplayModes;
    const dimensions=r.hostContext?.containerDimensions;
    reservedSpace=reservedSpace||dimensions?.height>0||dimensions?.minHeight>0;
    inlinePreview=!Array.isArray(modes)||modes.includes('inline');
    initialized=true;applyHostContext(r.hostContext);send({method:'ui/notifications/initialized',params:{}});show(waitingFiles);
  })
  .catch(e=>{initialized=true;inlinePreview=false;notice.textContent=e.message;show(waitingFiles)});
