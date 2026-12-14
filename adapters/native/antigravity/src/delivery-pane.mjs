// The host may acknowledge fullscreen without resizing the chat embed. Never
// initialize Kit at card height. A live pane already owns the editor stream.
export function usablePane() {
  return innerHeight >= 260 && innerWidth >= 220 && document.visibilityState !== 'hidden';
}

// Chat and side panes can have distinct sandbox origins. Use a small instance
// of our own local shell for messaging, scoped to the matching original. The
// relay cannot mount an editor or invoke tools. Only IDs and focus flags cross.
function peer(office) {
  const url=new URL(office.url);
  if(url.protocol!=='http:' || url.hostname!=='127.0.0.1' || !/^\/[a-f0-9]{64}\/shell$/.test(url.pathname))return;
  const frame=document.createElement('iframe'),{port1,port2}=new MessageChannel();
  frame.hidden=true;
  frame.setAttribute('aria-hidden','true');
  url.searchParams.set('paneRelay','1');
  frame.src=url.href;
  frame.onload=()=>frame.contentWindow?.postMessage({type:'office:relay'},url.origin,[port2]);
  document.body.append(frame);
  return {port:port1,close(){port1.close();frame.remove()}};
}

export function servePane(office, activate) {
  const handle = peer(office), port = handle?.port;
  if (!port) return;
  const pane = crypto.randomUUID();
  port.onmessage = ({data}) => {
    if (!usablePane() || typeof data?.id !== 'string') return;
    if (data.action === 'probe') port.postMessage({id:data.id, pane, action:'available'});
    if (data.action === 'activate' && data.pane === pane) {
      port.postMessage({action:'accepted',id:data.id});
      activate(data.focus===true);
    }
  };
  return handle;
}

export async function activatePeer(office, focus) {
  const handle = peer(office), port = handle?.port;
  if (!port) return false;
  const id = crypto.randomUUID();
  try {
    return await new Promise(resolve => {
      let sent=false;
      const timer = setTimeout(() => resolve(sent), 850);
      port.onmessage = ({data}) => {
        if (data?.id !== id) return;
        if (sent && data.action==='accepted') {clearTimeout(timer);resolve(true);return;}
        if (sent || data.action !== 'available' || !data.pane) return;
        sent=true;
        port.postMessage({id, pane:data.pane, action:'activate', focus});
      };
      port.postMessage({id, action:'probe'});
    });
  } finally { handle.close(); }
}

export async function expandDelivery(app) {
  try { await app.requestDisplayMode({mode:'fullscreen'}, {timeout:1600}); } catch {}
  if (usablePane()) return true;
  try { await app.sendSizeChanged({height:540}); } catch {}
  if (usablePane()) return true;
  return new Promise(resolve => {
    const finish = () => {
      clearTimeout(timer);
      window.removeEventListener('resize', resize);
      resolve(usablePane());
    };
    const resize = () => { if (usablePane()) finish(); };
    const timer = setTimeout(finish, 1000);
    window.addEventListener('resize', resize);
  });
}
