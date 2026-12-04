// Only shared workspace panels mount this row. Native file views own their own tabs.
export function mountFileTabs(before, {activate, close, report, icon}) {
  const doc = before.ownerDocument;
  const strip = doc.createElement('div');
  strip.className = 'office-workspace-tabs';
  strip.setAttribute('role', 'tablist');
  strip.hidden = true;
  before.before(strip);
  const style = doc.createElement('style');
  style.textContent = `
    .office-workspace-tabs[hidden]{display:none!important}
    .office-workspace-tabs{display:flex;align-items:center;gap:2px;overflow-x:auto;min-width:0;flex:none;color:CanvasText;background:light-dark(#f8f9fa,#202125);border-bottom:1px solid light-dark(#ddd,#444);font:13px system-ui}
    .office-workspace-tabs>div{display:flex;align-items:center;flex:none;border-radius:5px;margin-block:3px}
    .office-workspace-tabs>div:has([aria-selected=true]){background:light-dark(#fff,#303238)}
    .office-workspace-tabs button{display:inline-flex;align-items:center;gap:5px;min-height:26px;padding:0 6px;border:0;border-radius:0;color:inherit;background:transparent;font:inherit;cursor:pointer}
    .office-workspace-tabs button[role=tab]{padding-inline-start:9px}
    .office-workspace-tabs button:focus-visible{outline:2px solid #627fc1;outline-offset:-2px}
    .office-workspace-tabs>div:not(:hover,:focus-within):not(:has([aria-selected=true])) button+button{opacity:0}
    .office-workspace-tabs img{width:16px;height:16px;object-fit:contain}
    .office-workspace-tabs span{max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}`;
  doc.head.append(style);
  const files = new Map();
  let active, serial = Promise.resolve();
  const queue = task => { const result = serial.then(task); serial = result.catch(report); return result; };
  function render() {
    const en = !doc.documentElement.lang.toLowerCase().startsWith('zh');
    const focused = strip.contains(doc.activeElement);
    strip.setAttribute('aria-label', en ? 'Open files' : '已打开的文件');
    strip.hidden = files.size === 0;
    strip.replaceChildren();
    const order = [...files.keys()];
    for (const [id, file] of files) {
      const item = doc.createElement('div'), tab = doc.createElement('button'), remove = doc.createElement('button');
      tab.type = remove.type = 'button';
      tab.setAttribute('role', 'tab');
      tab.setAttribute('aria-selected', String(id === active));
      tab.tabIndex = id === active ? 0 : -1;
      tab.title = file.name;
      const src = icon?.(file);
      if (src) { const image = doc.createElement('img'); image.src = src; image.alt = ''; tab.append(image); }
      const label = doc.createElement('span'); label.textContent = file.name; tab.append(label);
      const select = target => queue(async () => {
        if (target !== active && files.has(target)) await activate(files.get(target));
        render();
      });
      tab.onclick = () => { void select(id); };
      tab.onkeydown = event => {
        const i = order.indexOf(id);
        const dest = {ArrowRight:(i+1)%order.length, ArrowLeft:(i+order.length-1)%order.length, Home:0, End:order.length-1}[event.key];
        if (dest !== undefined) { event.preventDefault(); void select(order[dest]); }
        else if (event.key === 'Delete') {event.preventDefault(); remove.click();}
      };
      remove.textContent = '×'; remove.title = (en ? 'Close ' : '关闭 ') + file.name;
      remove.setAttribute('aria-label', remove.title);
      remove.onclick = () => { void queue(async () => {
        if (!files.has(id)) return;
        const remaining = [...files.keys()].filter(key => key !== id);
        const next = id === active ? remaining[Math.min([...files.keys()].indexOf(id), remaining.length-1)] : active;
        await close(file, files.get(next), id === active);
        files.delete(id); active = next; render();
      }); };
      item.append(tab,remove); strip.append(item);
    }
    const selected = strip.querySelector('[aria-selected=true]');
    if (focused) selected?.focus({preventScroll:true});
    if (!strip.hidden) selected?.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  doc.addEventListener('office-language-changed',render);
  return {queue, opened(file) { files.set(file.id,file); active=file.id; render(); }, get(id){return files.get(id);} };
}
