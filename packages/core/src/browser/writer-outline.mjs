import {installWriterPageLayout} from './writer-page-layout.mjs';
const BODY = '.writer-next-workbench__body';
const TOGGLE = '.editor-statusbar__page-trigger';
const PANE = '[data-role="left-panel"]';
const OUTLINE = '[data-role="left-panel-tab-outline"]';
const CLOSE = '[data-role="left-panel-close"]';

const CSS = `
.office-writer-outline{position:absolute;z-index:16;inset-inline-start:0;top:50%;transform:translateY(-50%);width:24px;min-height:54px;padding:7px 3px;border:1px solid var(--writer-ui-border-subtle,#ddd);border-inline-start:0;border-radius:0 5px 5px 0;background:var(--writer-ui-surface-muted,#f8f8f8);color:var(--writer-ui-text-secondary,#565b60);font:500 12px/16px var(--ui-typography-font-default,sans-serif);letter-spacing:1px;writing-mode:vertical-rl;cursor:pointer}
.office-writer-outline:hover{background:var(--writer-ui-surface-tertiary,#eee);color:var(--writer-ui-text-primary,#222)}
.office-writer-outline:focus-visible{outline:2px solid var(--ui-color-border-outline-selected,#3579cf);outline-offset:-2px}
.writer-next-workbench__body:has([data-role="left-panel"])>.office-writer-outline{display:none}
@media(max-width:520px){.writer-next-workbench__left-panel>.editor-left-panel{max-width:62vw}}
/* Keep Writer's live counts readable as plain status text. */
.editor-statusbar .editor-statusbar__stats-trigger{pointer-events:none;cursor:default;color:inherit;opacity:1}
@media print{.office-writer-outline{display:none}}
`;

/** A shortcut to Writer's own outline, including its live headings, navigation and resize handle. */
export function installWriterOutline({ root, window, document, locale, signal }) {
  const removeLayout = installWriterPageLayout(root, window);
  const style = document.createElement('style');
  style.textContent = CSS;
  document.head.append(style);
  const entry = document.createElement('button');
  entry.type = 'button';
  entry.className = 'office-writer-outline';
  entry.textContent = locale === 'en' ? 'Headings' : '大纲';
  entry.title = locale === 'en' ? 'Open Navigation Pane' : '展开大纲';
  entry.setAttribute('aria-expanded', 'false');

  let lastPane, counts;
  let body, slot, toggle, opening = false, keyboardOpen = false, closing = false, motion;
  let hostFocus = false, focusActive = false, openOnMount = false, openedForFocus = false;
  function updateFocus() {
    const active = hostFocus || document.fullscreenElement === document.documentElement;
    if (focusActive === active) return;
    focusActive = active;
    openOnMount = active;
    if (active) sync();
    else if (openedForFocus) {
      openedForFocus = false;
      const pane = slot?.querySelector(PANE);
      if (pane?.querySelector(OUTLINE + '[aria-selected="true"]')) pane.querySelector(CLOSE)?.click();
    }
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
      lastPane = pane;
      const handle = pane?.querySelector('[data-role="left-panel-resize-handle"]');
      if (handle && handle.getAttribute('aria-valuenow') !== handle.getAttribute('aria-valuemin')) {
        handle.dispatchEvent(new window.KeyboardEvent('keydown', {key:'Home',bubbles:true,cancelable:true}));
      }
    }
    if (openOnMount) {
      openOnMount = false;
      keyboardOpen = false;
      opening = true;
      if (!pane) {
        openedForFocus = true;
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
    animate(pane, false);
  }
  entry.onclick = event => {
    if (!toggle || opening || body.querySelector(PANE)) return;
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
    if (nativeClose || !control || !body) return;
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
  root.addEventListener('click', onClose, true);
  const observer = new window.MutationObserver(records => {
    if (!counts?.isConnected || !entry.isConnected || !toggle?.isConnected || !slot?.isConnected || opening || records.some(record => record.target === slot)) sync();
  });
  observer.observe(root, {subtree:true, childList:true});
  function dispose() {
    removeLayout();
    observer.disconnect();
    motion?.cancel();
    root.removeEventListener('click', onClose, true);
    document.removeEventListener('fullscreenchange', updateFocus);
    signal.removeEventListener('abort', dispose);
    entry.remove();
    style.remove();
  }
  signal.addEventListener('abort', dispose, {once:true});
  document.addEventListener('fullscreenchange', updateFocus);
  sync();
  updateFocus();
  return {dispose, focusMode(active) { hostFocus = active; updateFocus(); }};
}
