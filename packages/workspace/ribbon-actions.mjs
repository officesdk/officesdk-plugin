export async function executeRibbonAction(doc,suite,key) {
  const root=doc?.getElementById('editor-root');
  if(!root)throw Error('编辑器尚未就绪');
  if(suite==='sheet' && (key==='undo'||key==='redo')){
    // Sheet routes its keyboard commands to the focused cell, including across ribbon tabs.
    const w=doc.defaultView,mac=/Mac|iPhone|iPad/.test(w.navigator.platform);
    const target=doc.activeElement||doc.body;
    for(const type of ['keydown','keyup']){
      target.dispatchEvent(new w.KeyboardEvent(type,{key:'z',code:'KeyZ',keyCode:90,which:90,
        metaKey:mac,ctrlKey:!mac,shiftKey:key==='redo',bubbles:true,cancelable:true}));
    }
    return;
  }
  const visible=el=>{
    const r=el.getBoundingClientRect();
    return r.width>0 && r.height>0 && r.right>0 && r.bottom>0 && r.left<doc.defaultView.innerWidth && r.top<doc.defaultView.innerHeight;
  };
  const wait=async fn=>{
    for(let i=0;i<100;i++){const el=fn();if(el)return el;await new Promise(done=>setTimeout(done,25))}
  };
  const tabs=[...root.querySelectorAll('.toolbar-ribbon-header__tabs button,.ppt-tabs button')].filter(visible);
  const tabLabel=key==='print'?'页面':'开始';
  const tab=tabs.find(b=>b.textContent.trim()===tabLabel);
  const previous=tabs.find(b=>b.getAttribute('aria-selected')==='true');
  const query=selector=>[...root.querySelectorAll(selector)].filter(visible);
  const selector=suite==='document'?'button[data-item-id="history.'+key+'"]':'button[data-item-id*="print" i], [data-item-id*="print" i] button';
  let buttons=query(selector);
  if(!buttons.length&&tab){tab.click();await wait(()=>query(selector).length);buttons=query(selector)}
  try{
    if(!buttons.length)throw Error('当前编辑器未提供这项操作');
    if(key==='print'){
      const b=buttons.find(b=>!b.disabled);
      if(!b)throw Error('当前工作表无法启动打印');
      b.click();return;
    }
    buttons.find(b=>!b.disabled)?.click();
  }finally{if(key!=='print'&&previous&&tab&&previous!==tab)previous.click()}
}
