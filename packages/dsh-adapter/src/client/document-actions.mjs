// Host capabilities vary independently of the marketing version. Always resolve
// the live pane again on click, since the tab may have moved since menu open.
export function placement(sidebar,sessionId,tabId){
  if (!sessionId || sidebar?.mounted?.getSnapshot?.()!==sessionId) return;
  const layout=sidebar.mountedSurface?.()?.layout;
  const pane=Object.values(layout?.nodes??{}).find(p=>p.kind==='pane' && p.tabs?.includes(tabId));
  if (!pane || layout.mode==='fullscreen') return;
  if (pane.host==='float' && typeof sidebar.dock==='function') return {kind:'dock',id:pane.id};
  if (pane.host==='dock' && typeof sidebar.float==='function') return {kind:'float',id:tabId};
}

// Both the docked pane and the float include DSH's tab bar. Measuring only
// the iframe would take a second header's worth of space from the editor.
function currentPaneRect(anchor) {
  const pane = anchor?.closest?.('[data-dockkit-pane]');
  const rect = pane?.getBoundingClientRect?.();
  if (!rect) return;
  const { x, y, width, height } = rect;
  if ([x, y, width, height].every(Number.isFinite) && width > 0 && height > 0) {
    const win=anchor.ownerDocument?.defaultView;
    if(!win?.innerWidth || !win.innerHeight)return {x,y,width,height};
    const w=Math.min(width,Math.max(1,win.innerWidth-32)),h=Math.min(height,Math.max(1,win.innerHeight-68));
    const dx=Math.min(220,win.innerWidth*.18);
    const left=x+width/2>=win.innerWidth/2?x-dx:x+dx;
    return {x:Math.max(16,Math.min(win.innerWidth-w-16,left)),y:Math.max(16,Math.min(win.innerHeight-h-16,y+48)),width:w,height:h};
  }
}

export function moveDocument(sidebar,sessionId,tabId,intent,anchor){
  const next=placement(sidebar,sessionId,tabId);
  if(!next || next.kind!==intent?.kind || next.id!==intent.id)return false;
  // Read only on this click. DSH owns subsequent drags, resizing and bounds.
  const rect = next.kind === 'float' && currentPaneRect(anchor);
  if (rect) sidebar.float(next.id, rect);
  else sidebar[next.kind](next.id);
  return true;
}
