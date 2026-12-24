import {installWriterPageLayout, writerPageCSS} from './writer-page-layout.mjs';
const BODY = '.writer-next-workbench__body';
const TOGGLE = '.editor-statusbar__page-trigger';
const PANE = '[data-role="left-panel"]';
const OUTLINE = '[data-role="left-panel-tab-outline"]';
const CLOSE = '[data-role="left-panel-close"]';

const CSS = `
.office-writer-outline{position:absolute;z-index:16;left:var(--office-writer-rail,0px);top:50%;transform:translateY(-50%);width:24px;min-height:54px;padding:7px 3px;border:1px solid var(--writer-ui-border-subtle,#ddd);border-inline-start:0;border-radius:0 5px 5px 0;background:var(--writer-ui-surface-muted,#f8f8f8);color:var(--writer-ui-text-secondary,#565b60);font:500 12px/16px var(--ui-typography-font-default,sans-serif);letter-spacing:1px;writing-mode:vertical-rl;cursor:pointer}
.office-writer-outline:hover{background:var(--writer-ui-surface-tertiary,#eee);color:var(--writer-ui-text-primary,#222)}
.office-writer-outline:focus-visible{outline:2px solid var(--ui-color-border-outline-selected,#3579cf);outline-offset:-2px}
.writer-next-workbench__body:has([data-role="left-panel"])>.office-writer-outline{display:none}
${writerPageCSS}
/* The three native tabs share the canvas. Keep the resize target in the DOM. */
.writer-next-workbench__body:has([data-role="left-panel"]){
  background:var(--writer-ui-workspace-background);
  &>.writer-next-workbench__left-panel,
  &>.writer-next-workbench__left-panel>.editor-left-panel,
  & [data-role="left-panel-tab-group"]{background:transparent!important;border:0;box-shadow:none}
  & .editor-left-panel__tab-group .editor-left-panel__tab-button.ui-button{
    border-color:transparent;box-shadow:none;background:transparent;border-radius:8px
  }
  & .editor-left-panel__tab-group .editor-left-panel__tab-button.ui-button:is(:hover,[aria-selected="true"]){
    background:color-mix(in srgb,currentColor 8%,transparent)
  }
  & .outline-empty-illustration{display:none}
  & .outline-panel--empty{justify-content:flex-start;align-items:flex-start;padding:8px 22px}
  & .outline-empty-hint{margin:0}
}


/* DSH uses the existing Kit tree, including native navigation and dynamic headings. */
.office-outline-head {display:none}
.editor-left-panel:has(>.office-outline-head):has([data-role="left-panel-tab-outline"][aria-selected="true"]){
  position:relative;
  --tree-ink:#505050;--tree-current:#202020;--tree-rail:#d6d6d6;
  html[data-office-theme=dark] &{
    --tree-ink:#cecece;--tree-current:#f5f5f5;--tree-rail:#505050
  }
  /* Reserve space below the native tab strip without moving its buttons between views. */
  & [data-role="left-panel-header"]{margin-bottom:58px}
  & .office-outline-head{display:block;position:absolute;top:46px;left:10px;right:9px;color:var(--tree-ink);font:500 12px/1.4 var(--ui-typography-font-default,sans-serif)}
  & .office-outline-caption{display:flex;align-items:center;height:31px;padding-inline:10px}
  & .office-outline-name{display:flex;align-items:center;gap:8px;height:33px;padding-inline:12px 8px;color:var(--tree-current)}
  & .office-outline-name .writer-themed-glyph{width:15px;height:15px;background:currentColor;flex:none;mask-size:contain;mask-repeat:no-repeat;mask-position:center}
  & .office-outline-name b{white-space:nowrap;text-overflow:ellipsis;overflow:hidden;font-weight:500;font-size:13px}
  & .outline-panel:not(.outline-panel--empty){position:relative;flex:0 0 auto;min-height:0;height:auto;box-sizing:border-box;padding:0;gap:0;color:var(--tree-ink)}
  /* Kit nests a role=group per branch. Each owns its rail, so sibling branches
     never share a vertical line and navigation moves the marker with the text. */
  & .outline-children{position:relative;margin-inline-start:14px;min-width:0;width:auto}
  & :is(.outline-panel,.outline-children):has(> .outline-node-wrapper .outline-node)::before{content:"";position:absolute;left:29px;top:7px;bottom:7px;width:1px;background:var(--tree-rail)}
  & .outline-panel .outline-node{position:relative;box-sizing:border-box;padding:4px 11px 4px 45px;min-height:30px;gap:0;background:none!important;box-shadow:none;color:var(--tree-ink)}
  & .outline-node :is(.outline-node-indent,.outline-toggle){display:none}
  & .outline-node [data-writer-ui-content-boundary]{min-width:0;overflow:hidden}
  & .outline-node .outline-title{cursor:pointer;font-size:12px;font-weight:400;line-height:20px;color:inherit;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  & .outline-panel .outline-node:hover .outline-title{color:var(--tree-current)}
  & .outline-panel .outline-node[aria-current="location"]{color:var(--tree-current)}
  & .outline-node[aria-current="location"] .outline-title{font-weight:500}
  & .outline-node[aria-current="location"]::after{content:"";position:absolute;left:29px;top:8px;bottom:8px;width:1px;background:currentColor}
  & :is(.outline-empty-hint,.outline-empty-illustration,.outline-panel:not(:has(.outline-node))){display:none!important}
}


@media(max-width:520px){.writer-next-workbench__left-panel>.editor-left-panel{max-width:62vw}}
/* Keep Writer's live counts readable as plain status text. */
.editor-statusbar .editor-statusbar__stats-trigger{pointer-events:none;cursor:default;color:inherit;opacity:1}
@media print{.office-writer-outline{display:none}}
`;

// Mount a sibling of Kit's native content. Keeping the original tree and
// buttons in place preserves its ARIA relationships and revision controls.
function documentHead(pane, name, en) {
  const doc = pane.ownerDocument;
  const outline = pane.querySelector(OUTLINE);
  if (!outline) return;
  const head = doc.createElement('div');
  head.className = 'office-outline-head';
  const caption = doc.createElement('div');
  caption.className = 'office-outline-caption';
  caption.textContent = en ? 'Document outline' : '文档大纲';
  const title = doc.createElement('div');
  title.className = 'office-outline-name';
  title.title = name;
  const icon = outline.querySelector('.writer-themed-glyph');
  if (icon) title.append(icon.cloneNode(false));
  const label = doc.createElement('b');
  label.textContent = name.replace(/\.(docx?|docm)$/i,'') || name;
  title.append(label);
  head.append(caption,title);
  pane.append(head);
  return head;
}


/** A shortcut to Writer's own outline, including its live headings, navigation and resize handle. */
export function installWriterOutline({ root, window, document, locale, rulers, documentName, signal, onOutlineOpen }) {
  const stopWatchingRulers = rulers.watch(root);

  const style = document.createElement('style');
  style.textContent = CSS;
  document.head.append(style);
  const entry = document.createElement('button');
  entry.type = 'button';
  entry.className = 'office-writer-outline';
  entry.textContent = locale === 'en' ? 'Headings' : '大纲';
  entry.title = locale === 'en' ? 'Open Navigation Pane' : '展开大纲';
  entry.setAttribute('aria-expanded', 'false');
  entry.setAttribute('aria-label', entry.textContent);

  let lastPane, counts, head;
  let body, slot, toggle, opening = false, keyboardOpen = false, closing = false, motion;
  let hostFocus = false, focusActive = false, openOnMount = false, openedForFocus = false;
  // In automatic mode reserve a full page with breathing room before allowing
  // the native grid to add a second column. Manual choices last for this tab.
  let manual=false, autoOpened=false, measured, measureTimer, panelWidth=200;
  let singleSide=false;
  function closeOutline(){
    const pane=slot?.querySelector(PANE);
    if(!pane?.querySelector(OUTLINE+'[aria-selected="true"]'))return;
    autoOpened=false;
    openOnMount=false;
    nativeClose=true;
    try{pane.querySelector(CLOSE)?.click();}finally{nativeClose=false;}
  }
  function fit(){
    if(singleSide || signal.aborted || !measured || manual || focusActive || opening || closing || !body?.isConnected || !toggle?.isConnected)return;
    const pane=slot.querySelector(PANE);
    // Fitting the page on mount can report a transient 25% zoom. Never let a
    // narrow pane's auto-open drive a second zoom calculation in that state.
    const fits=measured.available >= Math.max(420,Math.ceil(measured.paper)+40) + panelWidth;
    if(fits && !pane && !toggle.disabled && toggle.getAttribute('aria-disabled')!=='true'){
      autoOpened=true;
      openOnMount=true;
      sync();
    }else if(!fits && autoOpened && pane?.querySelector(OUTLINE+'[aria-selected="true"]')){
      autoOpened=false;
      nativeClose=true;
      try{pane.querySelector(CLOSE)?.click();}finally{nativeClose=false;}
    }
  }
  function measure(available,paper){
    if(measured?.available===available && measured.paper===paper)return;
    measured={available,paper};
    window.clearTimeout(measureTimer);
    measureTimer=window.setTimeout(fit,120);
  }
  function updateFocus() {
    const active = hostFocus || document.fullscreenElement === document.documentElement;
    if (focusActive === active) return;
    focusActive = active;
    openOnMount = active;
    if (active) sync();
    else if (openedForFocus) {
      openedForFocus = false;
      const pane = slot?.querySelector(PANE);
      if (pane?.querySelector(OUTLINE + '[aria-selected="true"]')) {
        nativeClose=true;
        try{pane.querySelector(CLOSE)?.click();}finally{nativeClose=false;}
      }
    }
    if(!active)window.requestAnimationFrame(fit);
  }
  function animate(pane, shrink) {
    motion?.cancel();
    motion = undefined;
    if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const width = pane.getBoundingClientRect().width;
    const folded = { width: '0px', clipPath: 'inset(calc(50% - 32px) 0 round 4px)' };
    const expanded = { width: width + 'px', clipPath: 'inset(0 round 0px)' };
    motion = pane.parentElement.animate([folded, expanded], {
      duration: shrink ? 165 : 220, direction: shrink ? 'reverse' : 'normal', easing: 'ease-out',
    });
    return motion;
  }

  function sync() {
    if (!counts?.isConnected) {
      counts = root.querySelector('button[data-testid="statusbar.word-count"]');
      if (counts) {
        counts.disabled = true;
        counts.setAttribute('role','group');
        counts.removeAttribute('aria-haspopup');
        counts.removeAttribute('aria-disabled');
      }
    }
    if (!body?.isConnected || !slot?.isConnected || !toggle?.isConnected) {
      body = root.querySelector(BODY);
      slot = body?.querySelector('.writer-next-workbench__left-panel');
      toggle = root.querySelector(TOGGLE);
    }
    if (!body || !slot || !toggle) { entry.remove(); return; }
    if (entry.parentElement !== body) body.append(entry);
    const pane = slot.querySelector(PANE);
    if (pane !== lastPane) {
      if (pane && singleSide && !autoOpened) onOutlineOpen?.();
      lastPane = pane;
      const handle = pane?.querySelector('[data-role="left-panel-resize-handle"]');
      if(handle)panelWidth=Number(handle.getAttribute('aria-valuemin'))||panelWidth;
      if (handle && handle.getAttribute('aria-valuenow') !== handle.getAttribute('aria-valuemin')) {
        handle.dispatchEvent(new window.KeyboardEvent('keydown', {key:'Home',bubbles:true,cancelable:true}));
      }
    }
    if (documentName && pane && head?.parentElement !== pane) {
      head?.remove();
      head = documentHead(pane,documentName,locale === 'en');
    }
    if (openOnMount) {
      openOnMount = false;
      keyboardOpen = false;
      opening = true;
      if (!pane) {
        openedForFocus = focusActive;
        toggle.click();
        return;
      }
    }
    const expanded = String(!!pane);
    if (entry.getAttribute('aria-expanded') !== expanded) entry.setAttribute('aria-expanded', expanded);
    if (!opening || !pane) return;
    const tab = pane.querySelector(OUTLINE);
    if (!tab) return;
    opening = false;
    if (tab.getAttribute('aria-selected') !== 'true') tab.click();
    if (keyboardOpen) tab.focus({preventScroll:true});
    if(!autoOpened)animate(pane, false);
  }
  entry.onclick = event => {
    if (!toggle || opening || body.querySelector(PANE)) return;
    manual=true;autoOpened=false;
    opening = true;
    keyboardOpen = event.detail === 0;
    toggle.click();
    sync();
    // A disabled native command must not consume a later, unrelated pane opening.
    window.requestAnimationFrame(() => { sync(); opening = false; });
  };

  // Writer unmounts the pane on close. Let it handle the actual close after the
  // animation so the heading tree stays visible all the way back to the tab.
  let nativeClose = false;
  function onClose(event) {
    const control = event.target.closest?.(CLOSE + ',' + TOGGLE);
    if (nativeClose || !body) return;
    if(event.isTrusted && (control || event.target.closest?.('[data-role="left-panel-tab-group"]'))){
      manual=true;autoOpened=false;
    }
    if(!control)return;
    const pane = body.querySelector(PANE);
    if (!pane?.querySelector(OUTLINE + '[aria-selected="true"]')) return;
    openedForFocus = false;
    event.preventDefault();
    event.stopPropagation();
    if (closing) return;
    closing = true;
    const finish = () => {
      closing = false;
      if (!pane.isConnected || !control.isConnected) return;
      nativeClose = true;
      try { control.click(); } finally { nativeClose = false; }
      window.requestAnimationFrame(() => { if (entry.isConnected && !body?.querySelector(PANE)) entry.focus({preventScroll:true}); });
    };
    const animation = animate(pane, true);
    if (animation) animation.finished.then(finish, () => { closing = false; });
    else finish();
  }
  const resized=event=>{
    if(event.isTrusted && event.target.closest?.('[data-role="left-panel-resize-handle"]')){manual=true;autoOpened=false;}
  };
  root.addEventListener('pointerdown',resized,true);
  root.addEventListener('keydown',resized,true);
  root.addEventListener('click', onClose, true);
  const observer = new window.MutationObserver(records => {
    if (!counts?.isConnected || !entry.isConnected || !toggle?.isConnected || !slot?.isConnected || opening || records.some(record => record.target === slot)) sync();
  });
  observer.observe(root, {subtree:true, childList:true});
  function dispose() {
    stopWatchingRulers();
    removeLayout();
    window.clearTimeout(measureTimer);
    root.removeEventListener('pointerdown',resized,true);
    root.removeEventListener('keydown',resized,true);
    observer.disconnect();
    motion?.cancel();
    root.removeEventListener('click', onClose, true);
    document.removeEventListener('fullscreenchange', updateFocus);
    signal.removeEventListener('abort', dispose);
    head?.remove();
    entry.remove();
    style.remove();
  }
  signal.addEventListener('abort', dispose, {once:true});
  document.addEventListener('fullscreenchange', updateFocus);
  sync();
  const removeLayout=installWriterPageLayout(root,window,measure,Boolean(documentName));
  updateFocus();
  return {dispose, reviewSpace({single,showChanges}){
    singleSide=single;
    if(singleSide && showChanges)closeOutline();
    if(!singleSide)fit();
  }, focusMode(active) { hostFocus = active; updateFocus(); }};
}
