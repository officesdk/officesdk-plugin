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
    control.click();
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
    }
    if(!input||input.isConnected&&input.getClientRects().length)control.click();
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
