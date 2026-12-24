import { decodeFrameMessage } from '../../../core/src/browser/frame.mjs';

export function initialWindow(anchor){
  const win=anchor?.ownerDocument?.defaultView;
  const box=anchor?.closest?.('[data-dockkit-pane]')?.getBoundingClientRect?.();
  if(!win || !box)return;
  const x=win.screenX+box.left,y=win.screenY+box.top;
  return {width:box.width,height:box.height,originX:x,originY:y,screenX:x+box.width/2,screenY:y+box.height/2,
    dark:win.getComputedStyle(anchor).getPropertyValue('--office-scheme').trim()==='dark'};
}

// A single Kit view moves between rendering surfaces. Synchronize pending
// operations before the next editor asks Kit for a fresh content sequence.
export async function floatEditor(c,anchor,fallback){
  if(c.externalWindow)return c.externalWindow.dock();
  if(c.movingWindow)return;
  const bounds=initialWindow(anchor);
  if(c.platform!=='darwin'||c.state.backend!=='kit'||!bounds)return fallback();
  if(!c.lease || c.stopped || !c.state.ready || c.state.locked || c.state.diverged || c.state.reconnecting || c.state.proposal ||
    c.switching || c.turnRunning || c.state.autoSaving)throw Error('请等当前操作完成后再切换浮窗。');
  const lease=c.lease;
  const call=action=>c.call('fileMenuAction',{id:lease.id,action});
  c.movingWindow=true;
  c.set({locked:true});
  try {
    await c.flushEditor();
    if(lease!==c.lease || c.stopped)return;
    if(c.state.unstaged || c.state.diverged)throw Error('修改还未同步，请稍后重试。');
    const info=await call({float:'open',...bounds,en:c.locale==='en',revision:c.revision});
    if(info?.unsupported)return lease===c.lease && !c.stopped ? fallback() : undefined;
    if(!info?.key)throw Error('浮窗未能打开。');
    const request=(action,data)=>call({float:action,key:info.key,...data});
    if(lease!==c.lease || c.stopped){await request('dock').catch(()=>{});return;}
    const active=()=>c.lease===lease && !c.stopped && c.externalWindow===win;
    let closing=false,ready=false,sending=Promise.resolve(),status;
    const release=()=>{
      clearTimeout(timer);off?.();c.externalWindow=undefined;
    };
    const restore=async notice=>{
      if(!active())return;
      closing=true;
      await request('dock').catch(()=>{});
      if(!active())return;
      release();
      c.editRevision=0;c.chatSelection=undefined;
      c.set({nativeFloat:false,ready:false,loading:true,locked:false,notice});
    };
    const failed=()=>restore('浮窗连接中断，已返回侧栏。');
    const send=(kind,data)=>{
      sending=sending.then(()=>active()?request(kind,data):undefined).catch(failed);
    };
    const win={
      post:data=>send('frame',{data}),
      raise:()=>send('raise'),
      dispose:()=>{release();void request('dock').catch(()=>{});},
      async dock(){
        if(closing || !active())return;
        if(!ready)return restore();
        closing=true;
        try{
          await request('lock',{value:true});
          await c.flushEditor();
          if(!active())return;
          if(c.state.unstaged)throw Error('仍有未同步的修改。');
          await restore();
        }catch(error){
          closing=false;
          send('lock',{value:false});
          send('state',{value:'同步失败，请重试'});
          c.set({notice:error.message});
        }
      }
    };
    c.externalWindow=win;
    c.editRevision=0;c.chatSelection=undefined;
    const timer=setTimeout(()=>{if(active()&&!ready)void failed();},30000);
    const off=c.subscribe(state=>{
      const next=state.dirty?'未保存':state.autoSaving?'正在保存':'';
      if(next!==status && active()){status=next;send('state',{value:next});}
    });
    c.set({nativeFloat:true,loading:true,ready:false});
    async function poll(){
      while(active()){
        const result=await request('poll');
        if(!active())return;
        for(const event of result.events){
          if(!active())return;
          if(event.kind==='dock'){void win.dock();continue;}
          if(event.kind==='save'){if(ready && c.state.mode==='edit')c.onSaveRequest?.();continue;}
          const message=decodeFrameMessage(event.data,lease.id,c.revision);
          if(!message)continue;
          if(message.event==='failed')return failed();
          if(message.event==='ready'){clearTimeout(timer);ready=true;}
          c.applyFrameMessage(message);
        }
      }
    }
    void poll().catch(()=>{if(!closing)void failed();});
  }finally{c.movingWindow=false;if(!c.stopped)c.set({locked:false});}
}
