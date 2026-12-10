// The native grid can show up to eight pages across. Limit its measured viewport
// to two paper widths. Writer still owns pagination, zoom, scrolling and selection.
export function installWriterPageLayout(root, win) {
  const scroll = root.querySelector('.writer-document-preview__scroll');
  if (!scroll) return () => {};
  const pageSelector = 'svg[data-paint-key^="page:"]';
  let scheduled;
  const measure = () => {
    scheduled = undefined;
    const paper = Array.from(scroll.querySelectorAll(pageSelector)).find(el => el.getBoundingClientRect().width > 0);
    if (!paper) return;
    const width = paper.getBoundingClientRect().width;
    const gap = Math.max(12, 24 * (parseFloat(root.querySelector('.editor-statusbar__zoom-value')?.textContent) || 100) / 100);
    const limit = Math.ceil(width * 2 + gap + 16);
    if (scroll.style.maxInlineSize !== limit + 'px') scroll.style.maxInlineSize = limit + 'px';
  };
  const schedule = () => { scheduled ??= win.requestAnimationFrame(measure); };
  const mutations = new win.MutationObserver(schedule);
  mutations.observe(scroll, {childList:true,subtree:true,attributes:true,attributeFilter:['width','viewBox']});
  const sizes = new win.ResizeObserver(schedule);
  sizes.observe(scroll.parentElement);
  scroll.style.marginInline = 'auto';
  measure();
  return () => {
    mutations.disconnect();
    sizes.disconnect();
    if (scheduled !== undefined) win.cancelAnimationFrame(scheduled);
    scroll.style.removeProperty('max-inline-size');
    scroll.style.removeProperty('margin-inline');
  };
}
