import {acceptFrameMessage} from '../../../core/src/browser/frame.mjs';
import {hostUrl} from './address.mjs';

// A private, unfocusable frame. No tab, sidebar action, save listener or file menu is created.
export async function renderQAPreview(bridge,sessionId,command,signal) {
  const {doc,base}=bridge;
  const {format,expected,token}=command;
  const revision=1;
  const stop=AbortSignal.any([signal,AbortSignal.timeout(50_000)]);
  const lease=await bridge.call(sessionId,'open',{path:token,revision,mode:'qa-preview'},stop);
  if(!lease?.id || lease.backend!=='kit' || lease.format!==format || lease.mode!=='view' ||
      lease.revision!==revision || lease.unsaved || lease.diskChanged)throw Error('只读预览已失效。');
  const url=new URL(hostUrl(lease.entry,base));
  url.searchParams.set('revision',String(revision));
  url.searchParams.set('parentOrigin',new URL(base).origin);
  const frame=doc.createElement('iframe');
  frame.style.cssText='position:fixed;inset:0 auto auto 0;width:1240px;height:900px;opacity:0;pointer-events:none;z-index:-1;border:0';
  frame.setAttribute('aria-hidden','true');
  frame.setAttribute('sandbox','allow-scripts allow-same-origin');
  frame.inert=true;
  frame.tabIndex=-1;
  const remove=new AbortController();
  try {
    stop.throwIfAborted();
    const pages=await new Promise((resolve,reject)=>{
      stop.addEventListener('abort',()=>reject(stop.reason),{once:true,signal:remove.signal});
      doc.defaultView.addEventListener('message',event=>{
        const msg=acceptFrameMessage(event,{frame,origin:url.origin,id:lease.id,revision});
        if(msg?.event==='failed' || msg?.diskChanged)reject(Error('编辑器无法载入只读预览。'));
        if(msg?.event==='ready')resolve(msg.previewPages);
      },{signal:remove.signal});
      frame.src=url.href;
      doc.body.append(frame);
    });
    if(!pages?.length || pages.length>200 || (expected!==null && pages.length!==expected))
      throw Error('当前宿主无法完整检查编辑器版面。');
    return {id:lease.id,pages};
  } finally {
    remove.abort();
    frame.remove();
  }
}
