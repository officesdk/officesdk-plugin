import {activatePeer, expandDelivery, servePane} from './delivery-pane.mjs';
import {hostInteractions} from '../../../../packages/workspace/host-interactions.mjs';
import {mountFileTabs} from '../../../../packages/workspace/file-tabs.mjs';
import {fileTabIcon} from '../../../../packages/workspace/file-tab-icon.mjs';
import {bindPanelLanguage} from '../../../../packages/workspace/panel-language.mjs';
import {applyOfficeLanguage} from '../../../../packages/workspace/ui-locale.mjs';
import {showDeliveryStrips} from '../../../../packages/workspace/delivery-strips.mjs';
import {App,PostMessageTransport} from '@modelcontextprotocol/ext-apps';
import {z} from 'zod';
const app=new App({name:'OfficeSDK',version:OFFICE_VERSION},{},{autoResize:false});
const template=document.querySelector('#office'),info=document.querySelector('#info'),picker=document.querySelector('#picker');
let active, delivery;
const panes = new Map();
function restoreCards(){
  delivery.hidden=false;
  picker.hidden=true;
  if (delivery.offsetHeight) app.sendSizeChanged({height:delivery.offsetHeight});
}
const views=new Map();
const tabs=mountFileTabs(template,{
  icon:fileTabIcon,
  activate:file=>mount(file.reply),
  async close(file,next,current){
    const view=views.get(file.id);
    if(current && next)await mount(next.reply);
    if(!current || !next || file.reply?._meta?.office?.plan)await beforeLeave(view,true);
    view?.port.close();view?.frame.remove();views.delete(file.id);
    if(current&&!next){
      active=undefined;info.hidden=true;
      if(delivery)restoreCards();else picker.hidden=false;
    }
  },report:e=>notice(e.message)
});
const systemTheme=matchMedia('(prefers-color-scheme: dark)');
let clientTheme;
function updateTheme(theme){
  if(theme==='light'||theme==='dark')clientTheme=theme;
  const appearance=clientTheme||(systemTheme.matches?'dark':'light');
  document.documentElement.style.colorScheme=appearance;
  for(const view of views.values())view.port.postMessage({type:'theme',appearance});
  return appearance;
}
app.onhostcontextchanged=ctx=>{if(ctx.locale)applyOfficeLanguage(document,ctx.locale);updateTheme(ctx.theme)};
systemTheme.addEventListener('change',()=>updateTheme());
updateTheme();
const localMessage=bindPanelLanguage(document,'#info,#picker input,#picker button,#office');
function notice(message){info.textContent=localMessage(message);info.hidden=false}
async function readOriginal(uri){
  const data=await app.readServerResource({uri});
  const item=data.contents.find(x=>x.uri===uri&&typeof x.blob==='string');
  if(!item)throw Error('Antigravity 未返回这个原件的二进制内容');
  return item.blob;
}
async function beforeLeave(v=active,closing=false){
  if(!v?.loaded)return;
  const id=crypto.randomUUID();
  await new Promise((resolve,reject)=>{
    const done=e=>{if(e.data?.type!=='left'||e.data.id!==id)return;clearTimeout(timer);v.port.removeEventListener('message',done);e.data.error?reject(Error(e.data.error)):resolve()};
    const timer=setTimeout(()=>{v.port.removeEventListener('message',done);reject(Error('未收到保存回执'))},12000);
    v.port.addEventListener('message',done);v.port.postMessage({type:'leave',id,closing});
  });
}
app.onteardown=async()=>{for(const peer of panes.values())peer.close();panes.clear();await tabs.queue(async()=>{for(const view of views.values())await beforeLeave(view)});return {}};
async function mount(reply,focusMode=false){
  applyOfficeLanguage(document,app.getHostContext()?.locale||navigator.language);
  const s=reply.structuredContent,meta=reply._meta?.office;
  if(reply.isError)throw Error(reply.content?.[0]?.text||'打开失败');
  if(s?.deliveryFiles){
    info.hidden=true;picker.hidden=true;
    delivery?.remove();
    delivery=document.createElement('div');
    document.body.prepend(delivery);
    const showFile=async(f,focus=false)=>{
      const view=reply._meta?.deliveryViews?.find(v=>v.structuredContent.session===f.session);
      if(!view?._meta?.office)throw Error('请从原对话的文件名重新打开文件');
      info.hidden=true;
      const fresh=await currentFile(view);
      if(await activatePeer(fresh._meta.office,focus))return;
      if(!await expandDelivery(app)){
        notice(document.documentElement.lang.startsWith('zh')?'请点原对话中的文件名打开原件':'Open the file from its name in the original conversation.');
        await app.sendSizeChanged({height:delivery.offsetHeight+info.offsetHeight});
        return;
      }
      delivery.hidden=true;
      try {await tabs.queue(()=>mount(fresh,focus))}
      catch(error){restoreCards();throw error}
    };
    showDeliveryStrips(s.deliveryFiles,{container:delivery,keepCard:true,open:showFile,focusWorkspace:f=>showFile(f,true),reveal:async f=>{
      const r=await app.callServerTool({name:'office_delivery_reveal',arguments:{session:f.session}});
      if(r.isError)throw Error(r.content?.[0]?.text||'打开所在文件夹失败');
    },report:e=>notice(e.message),resize:height=>{if(height&&!delivery.hidden)app.sendSizeChanged({height})}});return;
  }
  if(s?.choose){picker.hidden=false;notice('办公目录 '+s.workspace);return}
  if(!s?.session||!meta?.url)throw Error('未收到 Antigravity 文件视图信息');
  if(active?.id===s.session)return;
  const url=new URL(meta.url);url.searchParams.set('lang',document.documentElement.lang);if(url.protocol!=='http:'||url.hostname!=='127.0.0.1')throw Error('编辑器地址无效');
  await beforeLeave();
  bindPane(reply);
  const old=views.get(s.session);
  if(active){active.frame.hidden=true;active.frame.removeAttribute('id');}
  template.id='office-template';
  if(old){active=old;old.frame.id='office';old.frame.hidden=false;await app.updateModelContext({content:[{type:'text',text:old.context||s.name+' · OfficeSDK '+JSON.stringify({session:s.session,name:s.name})}]}).catch(()=>{});tabs.opened({id:s.session,name:s.name,reply});return;}
  const frame=template.cloneNode(false);frame.id='office';frame.className='office-file-page';template.after(frame);
  const channel=new MessageChannel(),view={id:s.session,port:channel.port1,frame};
  views.set(s.session,view);active=view;tabs.opened({id:s.session,name:s.name,reply});picker.hidden=true;frame.hidden=false;info.hidden=true;
  frame.onload=async()=>{
    try{
      const caps=app.getHostContext()?.['com.google.antigravity/resources'];
      const blob=meta.hostFile?await readOriginal(meta.uri):undefined;
      if(!views.has(view.id))return;
      let original=blob;
      channel.port1.onmessage=async({data:m})=>{
        try{
          if(m.type==='write'){
            if(!meta.hostFile||!caps?.write||typeof m.blob!=='string')throw Error('宿主未授权写回');
            if(await readOriginal(meta.uri)!==original)throw Error('原件已被其他程序修改。草稿保留，请重新核对文件');
            const ack=await app.request({method:'com.google.antigravity/resources/write',params:{uri:meta.uri,blob:m.blob}},z.object({}).passthrough());
            if(ack.isError||ack.success===false||await readOriginal(meta.uri)!==m.blob)throw Error('Antigravity 未确认原件写入');
            original=m.blob;
          }else if(m.type==='openCreated'){
            if(active!==view)throw Error('This file is no longer active.');
            const result=await app.callServerTool({name:'officesdk_open',arguments:{path:m.path}});
            await tabs.queue(()=>routes.openFile(result));
          }else if(m.type==='context'){
            view.context=s.name+' · OfficeSDK '+JSON.stringify({session:s.session,name:s.name,selection:m.selection});
            if(active===view)await app.updateModelContext({content:[{type:'text',text:view.context}]});
          }else if(m.type==='resumePlan'){
            if(active!==view || !meta.plan || !Number.isInteger(m.count) || m.count<1 || m.count>30)
              throw Error('请在原会话的演示文稿中继续。');
            if(!view.resume){
              const text='继续本次演示文稿任务，已确认 '+m.count+' 页。复用 OfficeSDK session '+s.session+'，读取当前进度，仅补齐未完成页，保存并交付原件。不要再次确认或新建文件。';
              view.resume=app.sendMessage({role:'user',content:[{type:'text',text}]}).then(ack=>{
                if(ack?.isError)throw Error('未接收继续请求');
              }).catch(error=>{view.resume=undefined;throw error});
            }
            await view.resume;
          }else if(m.type==='sendSelection'){
            const capabilities=app.getHostCapabilities();
            if(!capabilities?.message?.text)throw Error('当前面板无法向聊天发送任务，请在会话旁打开原件后重试。');
            let message=m.message;
            if(capabilities.updateModelContext?.text){
              await app.updateModelContext({content:[{type:'text',text:s.name+' · OfficeSDK '+JSON.stringify({session:s.session,name:s.name,selection:m.selection})}]});
            }else message+='\nOfficeSDK session: '+s.session;
            const ack=await app.sendMessage({role:'user',content:[{type:'text',text:message}]});
            if(ack.isError)throw Error('Antigravity 未接收这条修改请求，请重试。');
          }else if(m.type==='website'){await app.openLink({url:'https://officesdk.com/'});}
          else return;
          channel.port1.postMessage({id:m.id,ok:true});
        }catch(e){channel.port1.postMessage({id:m.id,ok:false,message:e.message})}
      };
      view.loaded=true;frame.contentWindow.postMessage({type:'office:init',canMessage:Boolean(app.getHostCapabilities()?.message?.text),focusMode,fontSize:app.getHostContext()?.styles?.variables?.['--font-text-md-size']||getComputedStyle(document.body).fontSize,appearance:updateTheme(app.getHostContext()?.theme),name:s.name,blob,writable:!meta.hostFile||!!caps?.write,plan:meta.plan,count:meta.count,designMode:meta.designMode,style:meta.style,ancestors:[window.origin,...(location.ancestorOrigins||[])]},url.origin,[channel.port2]);
    }catch(e){notice(e.message)}
  };
  frame.src=url.href;
}
function bindPane(reply){
  const session=reply.structuredContent.session;
  if(delivery||panes.has(session))return;
  const peer=servePane(reply._meta.office,focus=>tabs.queue(()=>reopen(reply,focus)).catch(()=>{}));
  if(peer)panes.set(session,peer);
}
async function currentFile(reply){
  const {session,path}=reply.structuredContent;
  // A closed deck may have originated in a confirmation view. Get a current
  // descriptor for the saved original, never replay its creation arguments.
  if(!views.has(session)&&path&&!reply._meta.office.hostFile){
    reply=await app.callServerTool({name:'officesdk_open',arguments:{path}});
  }
  if(reply.isError||!reply._meta?.office?.url)throw Error(reply.content?.[0]?.text||'无法打开原件');
  return reply;
}
async function reopen(reply,focus){
  await mount(await currentFile(reply),focus);
  if(active?.loaded)active.port.postMessage({type:'focusMode',focus});
}
const routes=hostInteractions({openPanelFile:mount});
app.ontoolresult=r=>tabs.queue(async()=>{
  const meta=r._meta?.office;
  // Replayed tool results outlive their five-minute idle sessions. A previous
  // server's loopback address must not receive a new editor's message port.
  if(meta && !meta.hostFile && r.structuredContent?.path && !r.isError &&
     (!meta.issuedAt || Date.now()-meta.issuedAt>=4*60*1000)){
    return reopen(r,false);
  }
  return routes.openFile(r);
});
picker.onsubmit=async e=>{
  e.preventDefault();try{const result=await app.callServerTool({name:'officesdk_open',arguments:{path:document.querySelector('#name').value,create:e.submitter?.name==='create'}});await tabs.queue(()=>routes.openFile(result))}catch(error){notice(error.message)}
};
void app.connect(new PostMessageTransport(window.parent,window.parent)).then(()=>{applyOfficeLanguage(document,app.getHostContext()?.locale||navigator.language);updateTheme(app.getHostContext()?.theme)}).catch(e=>notice(e.message));
