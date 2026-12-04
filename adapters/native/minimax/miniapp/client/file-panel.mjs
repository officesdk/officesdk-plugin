import {hostInteractions} from '../../../../../packages/workspace/host-interactions.mjs';
import {fileTabIcon} from '../../../../../packages/workspace/file-tab-icon.mjs';
import {mountFileTabs} from '../../../../../packages/workspace/file-tabs.mjs';

// Each Mini App view owns these frames. No chat state or document grants cross windows.
export function mountFilePanel(initial, library) {
  const panel=document.createElement('section'), message=document.createElement('p');
  panel.id='desk';message.setAttribute('role','alert');message.id='error';message.hidden=true;
  document.body.replaceChildren(panel,message);
  function report(e){message.textContent=e.message;message.hidden=false;}
  const views=new Map();
  let active;
  const tabs=mountFileTabs(panel,{
    icon:fileTabIcon,report,
    activate:file=>select(file),
    async close(file,next,current){
      const view=views.get(file.id);
      if(view.api)await view.api.close();
      else throw Error(document.documentElement.lang==='en'?'The editor is opening.':'编辑器正在打开。');
      view.frame.remove();views.delete(file.id);
      if(current){active=undefined;if(next)await select(next);else location.replace(library);}
    }
  });
  document.body.style.display='flex';document.body.style.flexDirection='column';
  panel.style.cssText='flex:1;min-height:0;height:auto;display:flex';
  async function select(file){
    if(active?.id!==file.id)await active?.api?.leave();
    let view=views.get(file.id);
    if(!view){
      const frame=document.createElement('iframe');frame.title=file.name;
      frame.style.cssText='border:0;flex:1;min-height:0;width:100%';frame.hidden=true;
      view={id:file.id,frame};views.set(file.id,view);
      panel.append(frame);frame.src=file.url;
    }
    if(active)active.frame.hidden=true;
    active=view;view.frame.hidden=false;document.title=file.name;message.hidden=true;
    tabs.opened(file);
  }
  function open(href){
    const url=new URL(href,location.href);
    if(url.origin!==location.origin||url.pathname!=='/office')throw Error('Invalid OfficeSDK file URL');
    const id=url.searchParams.get('file');
    if(!id)throw Error('Missing OfficeSDK file');
    if(!url.searchParams.has('lang'))url.searchParams.set('lang',document.documentElement.lang);
    return tabs.queue(()=>hostInteractions({openPanelFile:select}).openFile({id,name:id.split('/').pop(),url:url.href}));
  }
  window.officeMiniPanel={
    connect(child,api){
      const view=[...views.values()].find(v=>v.frame.contentWindow===child);
      if(!view)return;
      view.api=api;return open;
    }
  };
  return open(initial);
}
