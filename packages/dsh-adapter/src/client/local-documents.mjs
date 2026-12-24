import { isAbsolute } from './paths.mjs';
import { FILE_ICONS } from './file-icons.mjs';

export const LOCAL_DOCUMENTS = '.docx,.xlsx,.pptx,.pdf,.md,.markdown';
const suffix = /\.(docx|xlsx|pptx|pdf|md|markdown)$/i;
const artwork = new Map([
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document','word'],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','excel'],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation','ppt'],
  ['application/pdf','pdf'], ['text/markdown','markdown'],
]);

// Only the desktop's File bridge can supply an absolute path. Never treat dragged
// text, URLs or file names as paths and never pass bytes to the composer.
export function localPath(file, bridge, platform, en) {
  const path = bridge.pathFor(file);
  if (!isAbsolute(path,platform) || /[\x00-\x1f\x7f]/.test(path) || !suffix.test(path)) {
    throw Error(en ? 'Choose a Word, Excel, PowerPoint, PDF or Markdown file.' : '请选择 Word、Excel、PPT、PDF 或 Markdown 文件。');
  }
  return path;
}

export function droppedPaths(files, bridge, platform, en) {
  if (!files.length || files.length > 6) throw Error(en ? 'Drop 1 to 6 files at a time.' : '一次可拖入 1 到 6 个文件。');
  const paths = new Set();
  let skipped = 0;
  for (const file of files) {
    if (!suffix.test(file.name)) { skipped++; continue; }
    try { paths.add(localPath(file,bridge,platform,en)); }
    catch { skipped++; }
  }
  if (!paths.size) throw Error(en ? 'Drop a local Word, Excel, PowerPoint, PDF or Markdown file.' : '请拖入本地 Word、Excel、PPT、PDF 或 Markdown 文件。');
  return {paths:[...paths],skipped};
}

// A drop inside Kit belongs to its browsing context. Listen there in capture
// phase and detach when DSH parks or replaces that editor. No global drop hook.
export function installDocumentDrop(frame, {bridge, controller, en, open}) {
  if (typeof bridge?.pathFor !== 'function') return () => {};
  let detach, epoch = 0;
  function bind() {
    detach?.();
    const doc = frame.contentDocument;
    if (!doc?.body || !doc.getElementById('editor-root')) return;
    const win = doc.defaultView;
    const layer = doc.createElement('div');
    layer.className = 'office-file-drop';
    layer.setAttribute('role','status');
    const card = doc.createElement('div'), icons = doc.createElement('span'), hint = doc.createElement('span');
    card.append(icons,hint);
    layer.append(card);
    const sheet = doc.createElement('style');
    sheet.textContent = dropStyles;
    doc.head.append(sheet);
    doc.body.append(layer);
    let expiry, leave, last = '';
    const hide = () => {
      win.clearTimeout(leave);
      win.clearTimeout(expiry);
      layer.removeAttribute('data-show');
      layer.setAttribute('aria-hidden','true');
    };
    hide();
    const pending = e => {
      if (e.relatedTarget && doc.contains(e.relatedTarget)) return;
      win.clearTimeout(leave);
      leave = win.setTimeout(hide,50);
    };
    const handle = event => {
      const transfer = event.dataTransfer;
      if (!event.isTrusted || !transfer || !Array.from(transfer.types).includes('Files')) return;
      const items = Array.from(transfer.items).filter(i => i.kind === 'file');
      // Let Kit handle normal image/media insertion and internal text/shape drags.
      if (items.length && items.every(i => /^(image|audio|video)\//i.test(i.type))) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      win.clearTimeout(leave);
      win.clearTimeout(expiry);
      if (frame.inert || controller.stopped || !controller.lease || !controller.state.ready) {
        transfer.dropEffect = 'none';
        hide();
        return;
      }
      if (event.type === 'drop') {
        hide();
        const ticket = ++epoch;
        const warn = message => {
          if (ticket === epoch && !controller.stopped) controller.set({notice:message});
        };
        try {
          // Read the OS-backed FileList synchronously, before the drag data store closes.
          const selection = droppedPaths(Array.from(transfer.files),bridge,controller.platform,en);
          if (selection.skipped) warn(en ? 'Skipped unsupported files.' : '已跳过不支持的文件。');
          Promise.resolve(open(selection.paths)).catch(e => warn(e.message));
        } catch (err) { warn(err.message); }
        return;
      }
      transfer.dropEffect = items.length > 6 ? 'none' : 'copy';
      const kind = items.length === 1 && artwork.get(items[0].type);
      const key = kind || String(items.length);
      if (key !== last) {
        last = key;
        icons.replaceChildren(...(kind ? [kind] : ['word','excel','ppt']).map(name => {
          const image = doc.createElement('img');
          image.src = FILE_ICONS[name]; image.alt = ''; image.draggable = false;
          return image;
        }));
        hint.textContent = items.length > 6 ? (en ? 'Up to 6 files at once' : '一次最多打开 6 个文件')
          : items.length > 1 ? (en ? 'Drop to open in separate tabs' : '松开，分别在新标签页打开')
          : (en ? 'Drop to open in a new tab' : '松开，在新标签页打开');
      }
      layer.setAttribute('data-show','');
      layer.removeAttribute('aria-hidden');
      expiry = win.setTimeout(hide,850);
    };
    const key = event => { if (event.key === 'Escape') hide(); };
    const events = {dragenter:handle, dragover:handle, drop:handle, dragleave:pending, dragend:hide, blur:hide, keydown:key};
    for (const [type,fn] of Object.entries(events)) win.addEventListener(type,fn,true);
    detach = () => {
      hide();
      for (const [type,fn] of Object.entries(events)) win.removeEventListener(type,fn,true);
      layer.remove(); sheet.remove();
    };
  }
  frame.addEventListener('load',bind);
  bind();
  return () => { epoch++; frame.removeEventListener('load',bind); detach?.(); };
}

const dropStyles = `
.office-file-drop{--wash:#edf0f47d;--rim:#4e586885;--hint:#fffffff7;--ink:#202124;--shadow:#19212b18;--edge:#18202917;
  position:fixed;inset:0;z-index:2147483646;pointer-events:none;display:grid;place-items:center;visibility:hidden;opacity:0;
  transition:opacity .14s ease,visibility 0s .14s;background:var(--wash);backdrop-filter:blur(1.5px);-webkit-backdrop-filter:blur(1.5px)}
:root[data-office-theme=dark] .office-file-drop{--wash:#10131685;--rim:#ffffff94;--hint:#26282af7;--ink:#f4f5f6;--shadow:#08090b48;--edge:#ffffff1f}
.office-file-drop::before{content:"";position:absolute;inset:10px;border:1.5px dashed var(--rim);border-radius:10px;transform:scale(.989);transition:transform .2s ease}
.office-file-drop[data-show]{visibility:visible;opacity:1;transition-delay:0s}
.office-file-drop>div{display:flex;align-items:center;gap:11px;max-width:90%;padding:13px 19px;background:var(--hint);color:var(--ink);border-radius:13px;box-shadow:0 2px 4px var(--shadow),0 12px 36px var(--shadow),0 0 0 1px var(--edge);font:540 15px/1.5 system-ui,sans-serif;transform:translateY(6px) scale(.97);transition:transform .2s cubic-bezier(.2,.85,.26,1)}
.office-file-drop[data-show]::before,.office-file-drop[data-show]>div{transform:none}
.office-file-drop>div>span:first-child{display:flex}
.office-file-drop img{width:28px;height:28px;object-fit:contain}
.office-file-drop img+img{margin-left:-11px}
@media(max-width:560px){.office-file-drop>div{font-size:13px;padding:10px 12px;gap:6px}.office-file-drop img{width:22px;height:22px}.office-file-drop::before{inset:6px}}
@media(prefers-reduced-motion:reduce){.office-file-drop,.office-file-drop::before,.office-file-drop>div{transition:none}}
@media print{.office-file-drop{display:none}}
`;
