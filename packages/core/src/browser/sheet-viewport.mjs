// Use the same scrolling pane as sheet-range-geometry. Its cell coordinates
// include the zoomed headers, frozen panes and any custom column/row sizes.
export function viewportGrowth(sheet) {
  const grid = sheet?.fs?._AGS;
  const pane = grid?.FU?.()?.Fi?.(1, 1);
  const zoom = grid?.zoom?.();
  if (!(pane?.width > 0 && pane.height > 0 && zoom > 0)) return;
  const col = grid._getViewportColumnLayout?.(1)?.data?.at(-1);
  const row = grid._getViewportRowLayout?.(1)?.data?.at(-1);
  const extra = (gap, size, count, limit) => {
    if (!(gap > 0 && Number.isInteger(count) && count > 0 && count < limit)) return 0;
    return Math.min(limit - count, Math.ceil(gap / Math.max(1, Math.floor(size * zoom))) + 1);
  };
  // Ignore intermediate layouts while a sheet is mounting or zooming.
  const cols = col?.col === sheet.columnCount - 1
    ? extra(pane.x + pane.width - col.x - col.width, 56, sheet.columnCount, 16384) : 0;
  const rows = row?.row === sheet.rowCount - 1
    ? extra(pane.y + pane.height - row.y - row.height, 20, sheet.rowCount, 1048576) : 0;
  if (cols || rows) return { cols, rows };
}

export function viewportDelta(sheet, growth) {
  const pad = (count, added) => added ? [{action:'retain', data:count}, {action:'insert', data:added}] : null;
  const table = { rows:pad(sheet.rowCount, growth.rows), cols:pad(sheet.columnCount, growth.cols) };
  // Kit addresses sheets positionally even when the SDK also includes an ID.
  const prefix = sheet.index > 0 ? [{action:'retain', data:sheet.index}] : [];
  return [...prefix, {action:'retain', attributes:{id:sheet.id}, data:{table}}];
}

// A restored zoom can retain the ribbon's old height after its second row
// collapses. Measure the actual space above the footer before counting cells.
export function fitSheetBody(root, watch) {
  const wrapper = root.querySelector('.sm-sheet-wrapper');
  const body = wrapper?.querySelector(':scope > .s-body');
  const footer = wrapper?.querySelector(':scope > .sm-sheet-footer');
  if (!body || !footer) return;
  const header = wrapper.querySelector(':scope > .s-head');
  for (const element of [header, body, footer]) if (element) watch(element);
  const box = body.getBoundingClientRect();
  const bar = footer.getBoundingClientRect();
  if (!box.width || !bar.height || bar.top <= box.top) return;
  const target = Math.floor(bar.top - box.top);
  const applied = body.getAttribute('data-office-sheet-height');
  if (body.style.height && body.style.height !== applied) return;
  if (!applied && bar.top - box.bottom < 1) return;
  const value = target + 'px';
  if (body.style.height !== value) {
    body.setAttribute('data-office-sheet-height', value);
    body.style.height = value;
  }
}

export function sheetViewport(win, instance, { root, signal, editable, forward }) {
  let stopped = false, pending = false, running = false, frame, settle, unsubscribe;
  let size, label, watched;
  const observed = new WeakSet();
  function watch(element) {
    if (!size || observed.has(element)) return;
    observed.add(element);
    size.observe(element);
  }
  function schedule() {
    if (stopped || signal.aborted) return;
    if (running) { pending = true; return; }
    if (!frame) frame = win.requestAnimationFrame(measure);
  }
  function refresh() {
    schedule();
    win.clearTimeout(settle);
    settle = win.setTimeout(schedule, 160);
  }
  async function measure() {
    frame = undefined;
    if (stopped || signal.aborted || !root.isConnected) return;
    running = true;
    try {
      const scale = root.querySelector('.text-zoom-scale');
      if (scale && watched !== scale && label) {
        label.disconnect();
        label.observe(scale, { subtree:true, childList:true, characterData:true });
        watched = scale;
      }
      fitSheetBody(root, watch);
      const sheet = instance.activeSheet;
      const growth = viewportGrowth(sheet);
      if (!growth) return;
      if (editable) {
        // Apply one structural delta to both the view and Kit. Padding only
        // the canvas would make subsequent writes past the file edge invalid.
        await forward(sheet, growth);
      } else {
        const grid = sheet.fs._AGS;
        if (growth.cols) grid.C_setColumnCount?.(sheet.columnCount + growth.cols);
        if (growth.rows) grid.C_setRowCount?.(sheet.rowCount + growth.rows);
        grid.invalidateLayout?.();
        grid.invalidateSync?.();
      }
    } catch {
      // Older engines may have no pane information. Keep the editor usable.
      win.console.warn('officesdk: sheet viewport adjustment unavailable');
    } finally {
      running = false;
      if (pending) { pending = false; schedule(); }
    }
  }
  function dispose() {
    if (stopped) return;
    stopped = true;
    win.cancelAnimationFrame(frame);
    win.clearTimeout(settle);
    size?.disconnect();
    label?.disconnect();
    if (typeof unsubscribe === 'function') unsubscribe();
    for (const event of events) root.removeEventListener(event, refresh, true);
    signal.removeEventListener('abort', dispose);
  }
  const events = ['click','keyup','wheel'];
  return { schedule, dispose, start() {
    if (signal.aborted || stopped) return;
    signal.addEventListener('abort', dispose, { once:true });
    if (win.ResizeObserver) { size = new win.ResizeObserver(refresh); size.observe(root); }
    if (win.MutationObserver) label = new win.MutationObserver(refresh);
    unsubscribe = instance.eventSubscription?.addViewportSizeChangedListener?.(refresh);
    for (const event of events) root.addEventListener(event, refresh, { capture:true, passive:true });
    refresh();
  }};
}
