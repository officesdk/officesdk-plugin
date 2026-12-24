import { createServer } from 'node:http';
import { randomUUID } from 'node:crypto';
import { spawn } from 'node:child_process';
import { basename } from 'node:path';
import { once } from 'node:events';
import { createKitHttpHandler, KIT_CSP } from '../../../kit-host/src/index.mjs';
import { lstat, readFile, realpath } from 'node:fs/promises';
import { release } from 'node:os';
import { join } from 'node:path';
import { digest, requireValue as check } from './work-records.mjs';

// The optional window helper is provisioned separately. If it is unavailable
// or its identity cannot be verified, use the host's built-in placement.
const windowDigest = '2e4142c5f682dafcaa4611187a46446d86ab5313b10859ec9d5c624fcba22dd1';
async function verifiedWindow(root, signal) {
  if (process.platform !== 'darwin' || process.arch !== 'arm64' || parseInt(release(), 10) < 25 || !root) return;
  const file = join(root, 'native', 'darwin-arm64', windowDigest, 'OfficeWindow');
  const stat = await lstat(file);
  if (stat.isFile() && stat.size <= 8 * 1024 * 1024 && stat.uid === process.getuid() &&
      !(stat.mode & 0o022) && (stat.mode & 0o100) && await realpath(file) === file &&
      digest(await readFile(file, { signal })) === windowDigest) return file;
}

// The window gets a fresh, single-view capability through stdin. It never
// receives a DSH credential, an arbitrary navigation URL or a filesystem path.
export function documentWindowPage(id,revision,dark,en){
  const url='./kit/static/page/index.html?view='+id+'&revision='+revision+'&lang='+(en?'en':'zh');
  return `<!doctype html><html lang="${en?'en':'zh'}"><meta charset="utf-8">
<style>
:root{color-scheme:${dark?'dark':'light'};--office-scheme:${dark?'dark':'light'}}
html,body,iframe{display:block;width:100%;height:100%;margin:0;border:0;overflow:hidden}
body{background:light-dark(#fff,#202124);color:light-dark(#333,#ddd);font:13px system-ui}
#status{position:fixed;bottom:32px;left:50%;transform:translateX(-50%);padding:6px 12px;border-radius:8px;pointer-events:none;background:light-dark(#333,#eee);color:light-dark(white,#222)}
#status:empty{display:none}
</style><span role="alert" id="status"></span>
<iframe allowfullscreen sandbox="allow-scripts allow-same-origin allow-modals"></iframe>
<script>
const frame=document.querySelector('iframe'),statusText=document.getElementById('status');
let sending=Promise.resolve();
function send(event){return sending=sending.then(async()=>{const response=await fetch('./event',{method:'POST',body:JSON.stringify(event)});if(!response.ok)throw Error()}).catch(()=>{statusText.textContent='连接中断'});}
window.returnToDesk=()=>send({kind:'dock'});
window.requestDocumentSave=()=>{if(!frame.inert)return send({kind:'save'});};
window.addEventListener('message',event=>{
 if(event.source!==frame.contentWindow||event.origin!==location.origin||event.data?.id!=='${id}')return;
 send({kind:'frame',data:event.data});
});
async function pull(){
 while(true){
   const res=await fetch('./commands',{cache:'no-store'});
   if(!res.ok)throw Error();
   for(const item of await res.json()){
     if(item.kind==='frame')frame.contentWindow.postMessage(item.data,location.origin);
     if(item.kind==='lock')frame.inert=item.value;
     if(item.kind==='state')statusText.textContent=item.value==='同步失败，请重试'?item.value:'';
   }
 }
}
pull().catch(()=>{statusText.textContent='连接中断'});
frame.src='${url}&parentOrigin='+encodeURIComponent(location.origin);
</script></html>`;
}

function mailbox(){
  const items=[];
  let wake;
  return {
    push(item){check(items.length<512,'浮窗消息积压，请放回侧栏。','busy');items.push(item);wake?.();},
    async take(){
      if(!items.length)await new Promise(resolve=>{
        const timer=setTimeout(resolve,6000);
        wake=()=>{clearTimeout(timer);resolve();};
      });
      wake=null;
      return items.splice(0);
    },
    close(){wake?.();}
  };
}
const expired='浮窗已关闭，请在侧栏继续。';
export class DocumentWindows {
  constructor(root,kit){this.root=root;this.kit=kit;this.windows=new Map();}
  async handle(view,peer,request,signal){
    const {id}=view;
    const old=this.windows.get(id);
    if(request.float==='open'){
      check(!old && !view.stale && !view.unknown && !view.fault && !view.writing && !view.aiActive &&
        Number.isSafeInteger(request.revision) && request.revision>=0,'请在当前操作完成后打开浮窗。','busy');
      let file;
      file = await verifiedWindow(this.root, signal).catch(() => undefined);
      if (!file) return { unsupported: true };
      signal.throwIfAborted();
      check(!this.windows.has(id) && this.kit.documents.view(id,peer)===view,expired);
      const room={id,peer:peer.id,view,key:randomUUID(),events:mailbox(),commands:mailbox(),activity:Date.now()};
      this.windows.set(id,room);
      try{
        await this.start(room,file,peer,request);
        signal.throwIfAborted();
        return {key:room.key};
      }catch{this.close(id);check(false,'无法开启系统浮窗。','unavailable');}
    }
    check(old && old.view===view && old.peer===peer.id && old.key===request.key,expired,'forbidden');
    old.activity=Date.now();
    switch(request.float){
      case 'poll':return {events:await old.events.take()};
      case 'raise':old.child.stdin.write(Buffer.of(1));break;
      case 'dock':this.close(id);break;
      case 'state':
        // The normal dirty flag belongs in the macOS title bar. Only
        // exceptional states need a temporary message over the editor.
        old.child.stdin.write(Buffer.of(request.value?2:3));
        old.commands.push({kind:'state',value:request.value});break;
      case 'frame':case 'lock':
        old.commands.push({kind:request.float,data:request.data,value:request.value});break;
      default:check(false,expired);
    }
    return {};
  }
  async start(room,file,peer,input){
    const {id,view}=room;
    const prefix='/'+randomUUID()+randomUUID()+'/';
    const active=()=>this.windows.get(id)===room;
    let host;
    const kit=createKitHttpHandler({...this.kit,admit:()=>({peer}),allowedOrigin:origin=>origin==='http://'+host});
    const serve=async(req,res)=>{
      const deny=()=>{res.statusCode=403;res.end();};
      if(!active() || req.headers.host!==host || !req.url.startsWith(prefix) ||
        req.headers.origin && req.headers.origin!=='http://'+host ||
        ['cross-site','same-site'].includes(req.headers['sec-fetch-site']))return deny();
      if(this.kit.documents.view(id,peer)!==view)return deny();
      const target=req.url.slice(prefix.length);
      const path=target.split('?')[0];
      res.setHeader('Referrer-Policy','no-referrer');
      res.setHeader('Cache-Control','no-store');
      if(!target && req.method==='GET'){
        res.setHeader('Content-Type','text/html;charset=utf-8');
        res.setHeader('Content-Security-Policy',KIT_CSP);
        return res.end(documentWindowPage(id,input.revision,input.dark,input.en));
      }
      if(path==='commands' && req.method==='GET'){
        res.setHeader('Content-Type','application/json');
        return res.end(JSON.stringify(await room.commands.take()));
      }
      if(path==='event' && req.method==='POST'){
        if(req.headers.origin!=='http://'+host)return deny();
        const chunks=[];let size=0;
        for await(const bytes of req){if((size+=bytes.length)>8*1024*1024)return deny();chunks.push(bytes);}
        const msg=JSON.parse(Buffer.concat(chunks));
        if(!['frame','dock','save'].includes(msg.kind) || msg.kind==='frame' && msg.data?.id!==id)return deny();
        room.events.push(msg);return res.end('{}');
      }
      // One mounted editor. Never forward an abandon, export, arbitrary path
      // or a request for a second lease to the authenticated Kit handler.
      if(path.includes('..')||path.includes('\\')||/%2e|%2f|%5c/i.test(path))return deny();
      const viewPath='kit/v/'+id+'/';
      const allowed=path.startsWith(viewPath) && /^(meta|content|change|zoom|reviews|writer-rulers|media)(?:\/|$)/.test(path.slice(viewPath.length));
      if(!allowed && !path.startsWith('kit/static/') && !path.startsWith('kit/fonts/'))return deny();
      req.url='/shimo/'+target;
      if(!await kit(req,res))return deny();
    };
    const server=room.server=createServer((req,res)=>void serve(req,res).catch(()=>{if(!res.headersSent)res.statusCode=400;res.end();}));
    server.listen(0,'127.0.0.1');
    await once(server,'listening');
    check(active(),expired);
    host='127.0.0.1:'+server.address().port;
    const child=room.child=spawn(file,[],{stdio:['pipe','ignore','ignore'],cwd:'/',env:{LANG:'zh_CN.UTF-8'}});
    const stop=()=>{if(active())this.close(id);};
    child.once('error',stop);child.once('exit',stop);child.stdin.on('error',stop);
    room.cleanup=()=>peer.signal?.removeEventListener('abort',stop);
    peer.signal?.addEventListener('abort',stop,{once:true});
    room.timer=setInterval(()=>{if(Date.now()-room.activity>60000 || view.closed)stop();},10000);
    room.timer.unref?.();
    const params={url:'http://'+host+prefix,name:basename(view.path),dark:input.dark===true};
    for(const k of ['screenX','screenY','width','height','originX','originY'])
      params[k]=Number.isFinite(input[k]) && Math.abs(input[k])<100000?input[k]:0;
    child.stdin.write(JSON.stringify(params)+'\n');
  }
  close(id){
    const room=this.windows.get(id);
    if(!room)return;
    this.windows.delete(id);room.cleanup?.();clearInterval(room.timer);
    room.events.close();room.commands.close();
    room.server?.close();room.server?.closeAllConnections();
    const child=room.child;
    if(child){
      child.stdin.end();
      const timer=setTimeout(()=>{if(child.exitCode===null && !child.signalCode)child.kill();},1800);
      timer.unref?.();
    }
  }
  dispose(){for(const id of this.windows.keys())this.close(id);}
}
