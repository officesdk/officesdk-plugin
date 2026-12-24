// The host and embedded editor may both restore zoom. Serialize against the same DOM document.
export function withZoomMenu(doc, control, run) {
  const win = doc.defaultView;
  const key = Symbol.for('officesdk.zoomMenuQueue');
  const execute = async () => {
    const marker = () => doc.querySelector('.writer-statusbar__zoom-dropdown [role="menu"],[data-menu-binding-token="root:fit-whole-page"]') ||
      [...(doc.querySelectorAll?.('input.ui-input-number__input') || [])].find(el => el.getClientRects().length && el.value.includes('%'));
    // An already-open menu belongs to the user.
    if (marker()) return false;
    const style = doc.createElement?.('style');
    if (style) {
      style.textContent = '.writer-statusbar__zoom-dropdown,.ui-dropdown__chrome:has([data-menu-binding-token="root:fit-whole-page"]){opacity:0!important;pointer-events:none!important}';
      doc.head.append(style);
    }
    try {
      control.click();
      return await run();
    } finally {
      // A preset or Enter can already have closed the menu. A second toggle would reopen it.
      if (win && marker()) doc.body.dispatchEvent(new win.PointerEvent('pointerdown',{bubbles:true}));
      style?.remove();
    }
  };
  const next = (doc[key] || Promise.resolve()).then(execute);
  doc[key] = next.catch(() => {});
  return next;
}

// Set a percentage through the editor, without attaching a second observer.
export async function restoreFileZoom(doc,control,previous) {
  const win=doc.defaultView;
  const wait=ms=>new Promise(resolve=>win.setTimeout(resolve,ms));
  return withZoomMenu(doc,control,async()=>{
    let input;
    for(let i=0;i<12&&!input;i++){
      await wait(20);
      input=[...doc.querySelectorAll('input.ui-input-number__input')].find(el=>el.getClientRects().length&&el.value.includes('%'));
    }
    if(input){
      const set=Object.getOwnPropertyDescriptor(win.HTMLInputElement.prototype,'value').set;
      input.focus({preventScroll:true});set.call(input,String(previous));
      input.dispatchEvent(new win.Event('input',{bubbles:true}));
      input.dispatchEvent(new win.KeyboardEvent('keydown',{key:'Enter',code:'Enter',keyCode:13,bubbles:true}));
      input.blur();
      await wait(30);
      return true;
    }
    return false;
  });
}

// The native status bar tracks zoom from its menu, keyboard shortcuts and gestures.
export async function rememberFileZoom(doc,suite,previous,write) {
  const win=doc.defaultView;
  const selector={document:'.editor-statusbar__zoom-value',sheet:'.text-zoom-scale',presentation:'.ppt-shell__statusbar button[aria-label="缩放"],.ppt-shell__statusbar button[aria-label="Zoom" i]'}[suite];
  if(!win||!selector)return;
  const wait=ms=>new Promise(resolve=>win.setTimeout(resolve,ms));
  const read=el=>Number(/(\d+(?:\.\d+)?)\s*%/.exec(el?.textContent||'')?.[1]);
  let control;
  for(let i=0;i<40;i++){
    control=doc.querySelector(selector);
    if(read(control)>0)break;
    await wait(75);
  }
  if(!(read(control)>0))return;
  if(previous>0 && previous!==read(control)){
    await restoreFileZoom(doc,control,previous);
  }
  let last=previous || 0;
  const track=()=>{
    const value=read(doc.querySelector(selector));
    if(value>0 && value!==last){last=value;Promise.resolve(write(value)).catch(()=>{});}
  };
  // If the control was temporarily unavailable, keep the stored preference until zoom actually changes.
  if(!previous||read(control)===previous)track();
  const observer=new win.MutationObserver(track);
  observer.observe(control.parentElement,{childList:true,characterData:true,subtree:true});
  win.addEventListener('pagehide',()=>{track();observer.disconnect()},{once:true});
}

export function localZoomStore(win,id) {
  const key='officesdk.fileZoom.v1/'+id;
  return {
    read(){try{return Number(win.localStorage.getItem(key))||undefined}catch{return undefined}},
    write(value){try{win.localStorage.setItem(key,String(value))}catch{}}
  };
}
