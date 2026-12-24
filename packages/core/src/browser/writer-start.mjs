const RULER_CONTROL = '[data-item-id="view.show.ruler"] [role="checkbox"]';
const STORAGE_KEY = 'officesdk:writer:rulers';

// A host can keep the preference across changes of the editor's local origin.
// In other hosts use the same browser storage as the ribbon layout.
export function writerRulerPreference(win, initial, persist) {
  const hosted = typeof initial === 'boolean' && typeof persist === 'function';
  let visible = hosted ? initial : true;
  if (!hosted) {
    try { visible = win.localStorage.getItem(STORAGE_KEY) !== 'false'; } catch {}
  }
  return {
    get visible() { return visible; },
    watch(root) {
      // Listen to the View command only. Web layout, focus mode and collapsed
      // toolbars can hide the rulers without changing the user's preference.
      const clicked = event => {
        const button = event.target.closest?.(RULER_CONTROL);
        if (!button || button.disabled || button.getAttribute('aria-disabled') === 'true') return;
        const before = button.getAttribute('aria-checked');
        win.setTimeout(() => {
          const after = button.getAttribute('aria-checked');
          if (after === before || (after !== 'true' && after !== 'false')) return;
          visible = after === 'true';
          if (hosted) persist(visible);
          else try { win.localStorage.setItem(STORAGE_KEY, String(visible)); } catch {}
        }, 0);
      };
      root.addEventListener('click', clicked, true);
      return () => root.removeEventListener('click', clicked, true);
    },
  };
}

// The contextual rail reserves room even on pages without comments. Switch it
// through Writer so its ruler, caret, hit testing and page grid move together.
export async function collapseWriterComments(root, signal) {
  const pressed = '.toolbar-ribbon-header__comment-button[aria-pressed="true"]';
  if (signal.aborted || !root.querySelector(pressed) || root.querySelector('.writer-comment-panel')) return;
  const current = root.querySelector('[role="tab"][data-tab-key][aria-selected="true"]');
  const review = root.querySelector('[role="tab"][data-tab-key="review"]');
  if (!current || !review || review.disabled) return;
  const trigger = '[data-testid="toolbar.review-comment-show.trigger"]';
  const toolbar = root.querySelector('.writer-toolbar');
  const minWidth = toolbar?.style.minWidth;
  try {
    if (current !== review) {
      review.click();
      await Promise.resolve();
    }
    // In narrow panes Writer puts the command in overflow. Measure just the
    // ribbon at its expanded width, never the paper, and skip measurement clones.
    if (!root.querySelector(trigger) && toolbar) {
      toolbar.style.minWidth = '1280px';
      for (let i = 0; i < 6 && !signal.aborted && !root.querySelector(trigger); i++) {
        await new Promise(resolve => setTimeout(resolve, 16));
      }
    }
    const button = root.querySelector(trigger);
    if (!signal.aborted && review.getAttribute('aria-selected') === 'true'
        && button?.closest('[data-active="true"]')) button.click();
  } finally {
    if (toolbar) toolbar.style.minWidth = minWidth;
    if (current !== review && current.isConnected && !signal.aborted && review.getAttribute('aria-selected') === 'true') current.click();
  }
}

// Writer exposes the ruler setting through its View tab. Use its checkbox once
// at startup so both the page geometry and the native toggle agree.
export async function startWriter(editor, root, signal, rulersVisible, collapseComments = false) {
  const previousVisibility = root.style.visibility;
  // Writer's initial ribbon measurement can loop on a very narrow sidebar.
  // Mount offscreen at a stable width, then restore the real pane before fitting the page.
  const previousMinWidth = root.style.minWidth;
  const narrow = root.clientWidth < 575;
  if (narrow) root.style.minWidth = '575px';
  root.style.visibility = 'hidden';
  let previousTab;
  const findControl = async selector => {
    for (let attempt = 0; attempt < 30 && !signal.aborted; attempt++) {
      const element = root.querySelector(selector);
      if (element) return element;
      await new Promise(resolve => setTimeout(resolve, 16));
    }
  };
  try {
    await editor.start();
    const view = await findControl('[role="tab"][data-tab-key="view"]');
    if (!view) return;
    if (collapseComments) await collapseWriterComments(root, signal);
    if (view.getAttribute('aria-selected') !== 'true') {
      previousTab = root.querySelector('[role="tab"][data-tab-key][aria-selected="true"]');
      view.click();
    }
    const ruler = await findControl(RULER_CONTROL);
    if (ruler && ruler.getAttribute('aria-checked') !== String(rulersVisible)) ruler.click();
    // Writer arranges and hit-tests the actual pages. Activate its responsive grid
    // before the host restores the document's zoom and the previously selected tab.
    const multiple = root.querySelector('button[data-item-id="view.zoom.multiPage"]:not(:disabled)');
    if (multiple && multiple.getAttribute('aria-pressed') !== 'true') multiple.click();
  } finally {
    if (previousTab?.isConnected && !signal.aborted) previousTab.click();
    if (narrow) root.style.minWidth = previousMinWidth;
    root.style.visibility = previousVisibility;
  }
}
