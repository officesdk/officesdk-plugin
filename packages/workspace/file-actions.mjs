import {officeLabelsFor} from './ui-locale.mjs';
import {feedbackEmail} from './contact.mjs';
// All action glyphs use a 24-unit grid, round ends, and a 1.75-unit stroke at 16 CSS pixels.
export const fileIconMetrics = { size:16, stroke:1.75 };
export const fileActionPaths = {
  more:'M3 6h18M3 12h18M3 18h18',
  outline:'M4 5.5h16M4 9v9.5h4M4 12h4M11 12h9M11 18.5h9',
  save:'M5 4h10.8L20.5 8.6V19a1.5 1.5 0 0 1-1.5 1.5H5A1.5 1.5 0 0 1 3.5 19V5.5A1.5 1.5 0 0 1 5 4zM7.5 4v5h8V4.3M7.5 20.5v-7h9v7',
  print:'M7 8V3.5h10V8M7 17H4.5A1.5 1.5 0 0 1 3 15.5v-5A2.5 2.5 0 0 1 5.5 8h13a2.5 2.5 0 0 1 2.5 2.5v5a1.5 1.5 0 0 1-1.5 1.5H17M7 14h10v6.5H7zM17.5 11h.5',
  slideshow:'M5 4.5h14A1.5 1.5 0 0 1 20.5 6v12a1.5 1.5 0 0 1-1.5 1.5H5A1.5 1.5 0 0 1 3.5 18V6A1.5 1.5 0 0 1 5 4.5zM10 8.5l5.5 3.5-5.5 3.5z',
  new:'M12 3v18M3 12h18',
  undo:'m9 4-6 6 6 6M3.5 10h9a8 8 0 0 1 8 8v2',
  redo:'m15 4 6 6-6 6m5.5-6h-9a8 8 0 0 0-8 8v2',
  copy:'M20.5 8.6 15.8 4H5a1.5 1.5 0 0 0-1.5 1.5V19A1.5 1.5 0 0 0 5 20.5h4M7.5 4v5h8V4.3M7.5 20.5v-7h5.8M12 20.5l.8-3.4 6.8-6.8a1.2 1.2 0 0 1 1.7 0l.8.8a1.2 1.2 0 0 1 0 1.7l-6.8 6.8z',
  reveal:'M3 7a1.5 1.5 0 0 1 1.5-1.5h4.3l2.2 2H20a1 1 0 0 1 1 1v1M3 7v11.5a1 1 0 0 0 1 1h14.5l3-9H7l-3 9',
  feedback:'M4.5 3.5h15A1.5 1.5 0 0 1 21 5v11a1.5 1.5 0 0 1-1.5 1.5H11l-6 4v-4h-.5A1.5 1.5 0 0 1 3 16V5a1.5 1.5 0 0 1 1.5-1.5zM7.5 9h9M7.5 12.5h6',
  version:'M12 21a9 9 0 1 0 0-18 9 9 0 1 0 0 18zM12 11v6M12 7.5v.2',
  update:'M12 3.5v11m-4-4 4 4 4-4M4 16v2.5A1.5 1.5 0 0 0 5.5 20h13a1.5 1.5 0 0 0 1.5-1.5V16',
  check:'m3.5 12 5.5 5.5 11.5-12',
};

function actionSvg(key) {
  return '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="' + fileActionPaths[key] + '"/></svg>';
}

export function showFileSaveState(button,state) {
  const header=button.closest('header') || button.closest('#office-toolbar');
  const status=header?.querySelector('[data-office-save-state]');
  if(!status)return;
  const labels=officeLabelsFor(button.ownerDocument);
  if(!labels[state])return;
  status.textContent=labels[state];status.dataset.officeSaveState=state;
  button.toggleAttribute('data-office-unsaved',state==='dirty');
}

// Keep file commands and their order identical in every native file header.
const actionsAfterSave = ['print', 'copy', 'slideshow'];

export function fileActionOrder(suite) {
  const primary = actionsAfterSave.filter(key => key === 'copy' ||
    (key === 'print' && suite === 'document') || (key === 'slideshow' && suite === 'presentation'));
  return {
    toolbar: ['more', 'reveal', 'save', ...primary, 'website'],
    menu: ['docx','xlsx','pptx','copy', ...(suite === 'presentation' ? [] : ['print']), 'reveal','feedback','version'],
  };
}

// The flyout is a child of the menu so presses inside it stay inside both layers.
export function createFeedbackAddress(trigger, english, nativeCopy) {
  const doc=trigger.ownerDocument, win=doc.defaultView, menu=trigger.closest('[role="menu"]');
  let flyout, timer, listeners;
  trigger.setAttribute('aria-haspopup','menu');
  trigger.setAttribute('aria-expanded','false');
  function close() {
    listeners?.abort();
    win.clearTimeout(timer);
    flyout?.remove(); flyout=undefined;
    trigger.setAttribute('aria-expanded','false');
  }
  function toggle() {
    if(flyout){close();return}
    const en=english(), box=doc.createElement('div'), button=doc.createElement('button');
    const address=doc.createElement('span'), status=doc.createElement('span');
    box.className='office-feedback-address';box.setAttribute('role','menu');
    box.setAttribute('aria-label',trigger.textContent.trim());
    button.type='button';button.setAttribute('role','menuitem');button.title=en?'Copy email address':'复制邮箱地址';
    address.textContent=feedbackEmail;
    status.className='office-feedback-status';status.setAttribute('role','status');status.setAttribute('aria-live','polite');
    button.append(address,status);box.append(button);menu.append(box);flyout=box;
    trigger.setAttribute('aria-expanded','true');
    function position(){
      const row=trigger.getBoundingClientRect(), edge=menu.getBoundingClientRect().right+4;
      box.style.left=edge+'px';box.style.maxWidth=Math.max(1,doc.documentElement.clientWidth-edge-4)+'px';
      box.style.top=Math.max(4,Math.min(row.top,win.innerHeight-box.offsetHeight-4))+'px';
    }
    position();button.focus({preventScroll:true});
    listeners=new win.AbortController();
    const options={signal:listeners.signal};
    win.addEventListener('resize',position,options);menu.addEventListener('scroll',position,options);
    menu.addEventListener('pointerdown',event=>{
      const path=event.composedPath();
      if(!path.includes(box)&&!path.includes(trigger))close();
    },{...options,capture:true});
    box.onkeydown=event=>{
      if(event.key==='Escape'||event.key==='ArrowLeft'){
        event.preventDefault();event.stopPropagation();close();trigger.focus();
      } else if(event.key!=='Tab') event.stopPropagation();
    };
    let writing=false;
    button.onclick=async()=>{
      if(writing)return;
      writing=true;
      try{
        try{await win.navigator.clipboard.writeText(feedbackEmail)}
        catch{
          // Embedded webviews can allow a user-initiated copy while withholding
          // the asynchronous clipboard API. Keep the editor selection untouched.
          const field=doc.createElement('textarea');
          field.value=feedbackEmail;field.style.cssText='position:fixed;opacity:0;pointer-events:none';
          box.append(field);field.select();
          let copied=false;
          try{copied=doc.execCommand('copy')}catch{}finally{field.remove();button.focus({preventScroll:true})}
          if(!copied && !(await nativeCopy())?.copied)throw Error('Clipboard write was not confirmed');
        }
        if(flyout!==box)return;
        box.dataset.result='copied';status.textContent=en?'✓ Copied':'✓ 已复制';
      }catch{
        if(flyout!==box)return;
        box.dataset.result='failed';status.textContent=en?'Copy failed':'复制失败';
      }finally{writing=false}
      win.clearTimeout(timer);
      timer=win.setTimeout(()=>{delete box.dataset.result;status.textContent=''},1800);
    };
  }
  return {toggle,close};
}

export function installFileToolbar({save, more, menu, action, report, release}) {
  const doc = save.ownerDocument;
  let label = officeLabelsFor(doc);
  save.dataset.officeCommand = 'save';
  more.dataset.officeCommand = 'more';
  if (!save.querySelector('use')) save.innerHTML = actionSvg('save');
  more.innerHTML = actionSvg('more');
  const website = (save.closest('header')||save.closest('#office-toolbar'))?.querySelector('#officeWebsite');
  if(website){
    const status=doc.createElement('span');status.setAttribute('role','status');status.dataset.officeSaveState='manual';
    website.before(status);showFileSaveState(save,'manual');
  }
  if (website) website.dataset.officeCommand = 'website';
  save.before(more);
  let previous = save;
  const buttons = new Map();
  const run = key => Promise.resolve().then(() => action(key)).catch(report);
  for (const key of ['reveal', ...actionsAfterSave]) {
    const button = doc.createElement('button');
    button.type = 'button';
    button.id = key;
    button.className = save.className;
    button.title = label[key];
    button.setAttribute('aria-label', label[key]);
    button.dataset.officeCommand = key;
    button.innerHTML = actionSvg(key);
    button.onmousedown = event => event.preventDefault();
    button.onclick = () => run(key);
    if(key==='reveal')save.before(button);
    else{previous.after(button);previous=button;}
    buttons.set(key, button);
  }
  const root = save.getRootNode();
  const surface = root.body ?? root;
  let dismiss;
  function dropdown(trigger, popup, keys) {
    const name = label[trigger.dataset.officeCommand];
    trigger.removeAttribute('popovertarget');
    trigger.title = name;
    trigger.setAttribute('aria-label', name);
    trigger.setAttribute('aria-controls', popup.id);
    trigger.setAttribute('aria-haspopup', 'menu');
    popup.removeAttribute('popover');
    popup.classList.add('office-file-menu');
    popup.setAttribute('role','menu');
    popup.setAttribute('aria-label',name);
    popup.replaceChildren();
    const entries = new Map();
    let listeners, feedback;
    function close() {
      feedback?.close();
      listeners?.abort();
      listeners = undefined;
      popup.hidden = true;
      trigger.setAttribute('aria-expanded','false');
      if (dismiss === close) dismiss = undefined;
    }
    function position() {
      const r = trigger.getBoundingClientRect();
      popup.style.left = Math.max(4, Math.min(r.left, doc.documentElement.clientWidth - popup.offsetWidth - 4)) + 'px';
      popup.style.top = r.bottom + 3 + 'px';
    }
    const visible = () => [...entries.values()].filter(b => !b.hidden && !b.disabled);
    function open() {
      dismiss?.();
      const version=typeof release?.current==='function'?release.current():release?.current;
      const row=entries.get('version');
      if(row){row.hidden=!version;if(version)row.querySelector('.office-menu-label').textContent=label.version+' '+version}
      dismiss = close;
      popup.hidden = false;
      position();
      trigger.setAttribute('aria-expanded','true');
      visible()[0]?.focus();
      const win = doc.defaultView;
      listeners = new win.AbortController();
      const signal=listeners.signal;
      const options = {capture: true, signal};
      const outside=event=>{
        const path = event.composedPath();
        if (!path.includes(trigger) && !path.includes(popup)) close();
      };
      doc.addEventListener('pointerdown', outside, options);
      doc.addEventListener('keydown', event=>{
        if(event.key==='Escape' && !event.composedPath().includes(popup))close();
      },options);
      // The editor can focus itself while a worksheet initializes. Only dismiss
      // for a real press inside it, or when focus leaves this window hierarchy.
      for(const frame of doc.querySelectorAll('iframe'))frame.contentDocument?.addEventListener('pointerdown',close,options);
      win.addEventListener('blur', ()=>{
        win.setTimeout(()=>{if(!signal.aborted && !doc.hasFocus())close()},0);
      }, {signal});
      win.addEventListener('message', event => {
        if (event.data?.type === 'officesdk:press' && event.data.v === 1 &&
            event.source && event.source !== win && event.source.parent === win) close();
      }, {signal: listeners.signal});
    }
    for (const key of keys) {
      const b = doc.createElement('button');
      b.type = 'button';
      b.setAttribute('role','menuitem');
      if (key === 'copy' || key === 'feedback') {
        const line = doc.createElement('div');
        line.setAttribute('role','separator');
        popup.append(line);
      }
      const icon = doc.createElement('span');
      icon.dataset.fileMenuIcon = key;
      icon.setAttribute('aria-hidden','true');
      const title=doc.createElement('span');title.className='office-menu-label';title.textContent=label[key];
      b.append(icon,title);
      if(key==='version'){b.setAttribute('aria-disabled','true');b.dataset.officeVersion=''}
      else b.onclick=()=>{close();trigger.focus();run(key)};
      entries.set(key,b);
      popup.append(b);
      if(key==='feedback'){
        feedback=createFeedbackAddress(b,()=>label.feedback==='Feedback',()=>action('copyFeedbackEmail'));
        b.onclick=feedback.toggle;
        b.onkeydown=event=>{if(event.key==='ArrowRight' && b.getAttribute('aria-expanded')!=='true'){
          event.preventDefault();event.stopPropagation();feedback.toggle();
        }};
      }
    }
    trigger.onclick = () => popup.hidden ? open() : close();
    trigger.onkeydown = e => { if (e.key === 'ArrowDown') { e.preventDefault(); open(); } };
    popup.onkeydown = e => {
      if (e.target.closest('select')) return;
      if (e.key === 'Escape') { close(); trigger.focus(); e.preventDefault(); return; }
      if (e.key === 'Tab') { close(); trigger.focus(); return; }
      const list = visible(), i = list.indexOf(popup.getRootNode().activeElement);
      const n = {ArrowDown:i+1,ArrowUp:i-1,Home:0,End:list.length-1}[e.key];
      if (n !== undefined && list.length) { e.preventDefault(); list[(n+list.length)%list.length].focus(); }
    };
    doc.defaultView.addEventListener('resize', () => { if (!popup.hidden) position(); });
    close();
    return entries;
  }
  const status=(save.closest('header')||save.closest('#office-toolbar'))?.querySelector('[data-office-save-state]');
  if(status)previous.after(status);
  const entries = dropdown(more, menu, fileActionOrder('document').menu);
  function refreshLabels() {
    label = officeLabelsFor(doc);
    for (const [key, button] of [['save',save],['more',more],...buttons]) {
      button.title=label[key];
      button.setAttribute('aria-label',label[key]);
    }
    website?.setAttribute('aria-label',label.website);
    for (const [key,entry] of entries) entry.querySelector('.office-menu-label').textContent=label[key];
    if(status)showFileSaveState(save,status.dataset.officeSaveState);
  }
  refreshLabels();
  doc.addEventListener('office-language-changed',refreshLabels);
  if (release?.check && release?.install) installUpdateControl({doc,surface,previous,release,report});
  return (suite,ready,writable=true)=>{
    const order=fileActionOrder(suite);
    for(const [key,b] of buttons){
      b.hidden=!order.toolbar.includes(key);
      b.disabled=!ready;
    }
    for(const [key,b] of entries){
      b.hidden=!order.menu.includes(key);
      b.disabled=!ready && !['version','feedback'].includes(key);
    }
  };
}

function installUpdateControl({doc,surface,previous,release,report}) {
  const button=doc.createElement('button');
  button.type='button';button.hidden=true;button.className=previous.className;
  button.dataset.officeCommand='update';button.title=officeLabelsFor(doc).update;button.setAttribute('aria-label',button.title);
  button.setAttribute('aria-haspopup','dialog');button.innerHTML=actionSvg('update');
  previous.after(button);
  const panel=doc.createElement('div');
  panel.className='office-update-panel';panel.hidden=true;panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',officeLabelsFor(doc).updateTitle);
  const title=doc.createElement('strong'), notes=doc.createElement('p'), confirm=doc.createElement('button');
  confirm.textContent=officeLabelsFor(doc).update;confirm.type='button';
  panel.append(title,notes,confirm);surface.append(panel);
  let candidate,checking=false,pending=false;
  function close(){panel.hidden=true;button.setAttribute('aria-expanded','false')}
  function position(){
    const r=button.getBoundingClientRect();
    panel.style.left=Math.max(4,Math.min(r.left,doc.documentElement.clientWidth-panel.offsetWidth-4))+'px';
    panel.style.top=r.bottom+3+'px';
  }
  async function refresh(){
    if(checking||pending)return;
    checking=true;
    try {
      candidate=await release.check();
      button.hidden=!candidate?.version;
      if(button.hidden)close();
      else {title.textContent='OfficeSDK '+candidate.version;notes.textContent=candidate.notes||'';button.title=officeLabelsFor(doc).updateTo+' '+candidate.version;}
    }catch{candidate=null;button.hidden=true;close()}finally{checking=false}
  }
  button.onclick=async()=>{if(!panel.hidden)return close();try{await release.beforeUpdate?.();panel.hidden=false;button.setAttribute('aria-expanded','true');position();confirm.focus()}catch(e){report(e)}};
  confirm.onclick=async()=>{
    if(!candidate||pending)return;
    pending=true;confirm.disabled=true;
    try{await release.beforeUpdate?.();await release.install(candidate.version);close();button.focus()}catch(e){report(e)}
    finally{pending=false;confirm.disabled=false;void refresh()}
  };
  doc.addEventListener('pointerdown',e=>{if(!e.composedPath().includes(panel)&&!e.composedPath().includes(button))close()},true);
  panel.onkeydown=e=>{if(e.key==='Escape'){close();button.focus()}};
  const win=doc.defaultView;
  win.addEventListener('resize',()=>{if(!panel.hidden)position()});
  win.addEventListener('focus',refresh);
  const interval=win.setInterval(()=>{if(!doc.hidden)void refresh()},300000);
  win.addEventListener('pagehide',()=>win.clearInterval(interval),{once:true});
  close();void refresh();
}
