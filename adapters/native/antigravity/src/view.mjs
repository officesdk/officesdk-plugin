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
let active;
const views=new Map();
const tabs=mountFileTabs(template,{
  icon:fileTabIcon,
  activate:file=>mount(file.reply),
  async close(file,next,current){
    const view=views.get(file.id);
    if(current && next)await mount(next.reply);
    else await beforeLeave(view);
    view?.port.close();view?.frame.remove();views.delete(file.id);
    if(current&&!next){active=undefined;picker.hidden=false;info.hidden=true;}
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
async function beforeLeave(v=active){
  if(!v?.loaded)return;
  const id=crypto.randomUUID();
  await new Promise((resolve,reject)=>{
    const done=e=>{if(e.data?.type!=='left'||e.data.id!==id)return;clearTimeout(timer);v.port.removeEventListener('message',done);e.data.error?reject(Error(e.data.error)):resolve()};
    const timer=setTimeout(()=>{v.port.removeEventListener('message',done);reject(Error('未收到保存回执'))},12000);
    v.port.addEventListener('message',done);v.port.postMessage({type:'leave',id});
  });
}
app.onteardown=async()=>{await tabs.queue(async()=>{for(const view of views.values())await beforeLeave(view)});return {}};
async function mount(reply,focusMode=false){
  applyOfficeLanguage(document,app.getHostContext()?.locale||navigator.language);
  const s=reply.structuredContent,meta=reply._meta?.office;
  if(reply.isError)throw Error(reply.content?.[0]?.text||'打开失败');
  if(s?.deliveryFiles){
    info.hidden=true;picker.hidden=true;
    const showFile=async(f,focus)=>{
      const view=reply._meta.deliveryViews.find(v=>v.structuredContent.session===f.session);
      await app.requestDisplayMode({mode:'fullscreen'});
      await mount(view,focus);
    };
    showDeliveryStrips(s.deliveryFiles,{open:showFile,focusWorkspace:f=>showFile(f,true),reveal:async f=>{
      const r=await app.callServerTool({name:'office_delivery_reveal',arguments:{session:f.session}});
      if(r.isError)throw Error(r.content?.[0]?.text||'打开所在文件夹失败');
    },report:e=>notice(e.message),resize:height=>app.sendSizeChanged({height})});return;
  }
  if(s?.choose){picker.hidden=false;notice('办公目录 '+s.workspace);return}
  if(!s?.session||!meta?.url)throw Error('未收到 Antigravity 文件视图信息');
  if(active?.id===s.session)return;
  const url=new URL(meta.url);url.searchParams.set('lang',document.documentElement.lang);if(url.protocol!=='http:'||url.hostname!=='127.0.0.1')throw Error('编辑器地址无效');
  await beforeLeave();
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
const routes=hostInteractions({openPanelFile:mount});
app.ontoolresult=r=>tabs.queue(()=>routes.openFile(r));
picker.onsubmit=async e=>{
  e.preventDefault();try{const result=await app.callServerTool({name:'officesdk_open',arguments:{path:document.querySelector('#name').value,create:e.submitter?.name==='create'}});await tabs.queue(()=>routes.openFile(result))}catch(error){notice(error.message)}
};
void app.connect(new PostMessageTransport(window.parent,window.parent)).then(()=>{applyOfficeLanguage(document,app.getHostContext()?.locale||navigator.language);updateTheme(app.getHostContext()?.theme)}).catch(e=>notice(e.message));
