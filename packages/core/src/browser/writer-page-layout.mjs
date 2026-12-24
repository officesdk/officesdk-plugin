export const writerPageCSS = `
/* Center the scale and the paper grid in exactly the same space. */
.writer-next-workbench__document-region :is(.writer-document-preview__scroll,.editor-h-ruler){
  margin-inline:auto;max-inline-size:var(--office-writer-limit,100%)
}
/* The two horizontal drag guides are siblings of the centered scrollport. */
.writer-next-workbench__viewport > :is(.writer-ruler-marker-drag-guide,.writer-ruler-margin-drag-guide--horizontal){
  margin-left:max(0px,(100% - var(--office-writer-limit,100%)) / 2)
}
/* The native outline color disappears on the dark ruler's surface. */
html[data-office-theme=dark] .editor-h-ruler {
  --writer-ruler-inline-marker-outline-color:var(--office-secondary,#bac1ca)
}
/* Keep the native vertical ruler outside the outline, including during resize. */
.writer-next-workbench__body:has(.writer-next-workbench__vertical-ruler[data-writer-surface-visibility="visible"]):not(:has(.writer-ruler-axis-visibility[data-axis="vertical"][data-visible="false"])) {
  --office-writer-rail:19px;
  &>.writer-next-workbench__left-panel {left:var(--office-writer-rail)}
  &>.writer-next-workbench__document-region {position:static;overflow:visible}
  & :is(.writer-next-workbench__vertical-ruler,.writer-next-workbench__ruler-corner) {
    position:absolute;grid-area:auto;left:0;width:var(--office-writer-rail)
  }
  & .writer-next-workbench__vertical-ruler {top:var(--office-writer-rail);bottom:0}
  & .writer-next-workbench__ruler-corner {top:0;height:var(--office-writer-rail)}
}
/* At zero indent the 10px markers cover the entire 7px margin handle.
   Extend each native hit area into the grey margin, leaving the markers on top. */
.editor-h-ruler :is(.editor-ruler__margin-handle--left,.editor-ruler__margin-handle--right):enabled::before {
  content:"";position:absolute;inset-block:0;width:9px
}
.editor-h-ruler .editor-ruler__margin-handle--left::before {right:100%}
.editor-h-ruler .editor-ruler__margin-handle--right::before {left:100%}
`;

// Kit draws the interactive ruler for one page. At a page break keep that
// surface (including both native margin handles) intact. Fill other visible
// rows with display-only scales in the same coordinate space.
function adjacentPageScales(root,win,scroll) {
  const doc = root.ownerDocument;
  const layer = doc.createElement('div');
  layer.className = 'office-writer-adjacent-scales';
  layer.setAttribute('aria-hidden','true');
  layer.style.cssText = 'position:absolute;inset:0;pointer-events:none;overflow:hidden';
  const make = (parent,tag,cls) => {
    const el=doc.createElement(tag);
    el.className=cls;
    parent.appendChild(el);
    return el;
  };
  const rows = new Map();
  const clear = () => { layer.remove(); rows.clear(); layer.replaceChildren(); };
  function build(height,top,bottom,zoom) {
    const row = make(layer,'div','office-writer-page-scale');
    row.style.cssText = 'position:absolute;left:0;right:0;overflow:hidden;height:'+height+'px';
    make(row,'div','editor-ruler__page-region editor-ruler__page-region--vertical').style.cssText='top:0;height:100%';
    make(row,'div','editor-ruler__margin editor-ruler__margin--top').style.cssText='top:0;height:'+top+'px';
    make(row,'div','editor-ruler__margin editor-ruler__margin--bottom').style.cssText='top:'+bottom+'px;height:'+(height-bottom)+'px';
    const ticks = make(row,'div','editor-ruler__tick-layer');
    // Writer reports quarter centimetres in hundredths of a pt, painted at 96 dpi.
    const quarter = 96 / 2.54 / 4;
    const stride = quarter*zoom < 2 ? 4 : quarter*zoom < 3 ? 2 : 1;
    const numbering = quarter*zoom < 3.5 ? 8 : 4;
    for (let i=-Math.floor(top/(quarter*zoom*stride))*stride; i*quarter*zoom < height-top; i+=stride) {
      const type = i%4 === 0 ? 'major' : i%2 === 0 ? 'half' : 'quarter';
      const tick = make(ticks,'span','editor-ruler__tick editor-ruler__tick--vertical editor-ruler__tick--'+type);
      tick.style.top = top + Math.round(i*quarter*150)/150*zoom + 'px';
      if (i%numbering === 0) make(tick,'span','editor-ruler__tick-label').textContent=String(Math.abs(i/4));
    }
    return row;
  }
  function render() {
    const ruler=root.querySelector('[data-role="v-ruler"]');
    const native=ruler?.querySelector('[data-role="v-ruler-page-region"]')?.getBoundingClientRect();
    const zoom=Number(ruler?.dataset.zoomScale);
    if (!native?.height || !Number.isFinite(zoom) || zoom < .05) return clear();
    const rail=ruler.getBoundingClientRect();
    const area=scroll.getBoundingClientRect();
    if (!rail.width || !rail.height || !area.width) return clear();
    const used=new Set(), bands=[native];
    for (const svg of scroll.querySelectorAll('svg[data-paint-key^="page:"]')) {
      const box=svg.getBoundingClientRect();
      if (!box.height || box.bottom<=rail.top || box.top>=rail.bottom || box.right<=area.left || box.left>=area.right) continue;
      // Two sheets next to one another share a single ruler.
      if (bands.some(b=>box.top < b.bottom-1 && box.bottom > b.top+1)) continue;
      bands.push(box);
      const key=svg.dataset.paintKey;
      // Page corner strokes straddle the content boundary. Read this page's
      // own margins so a section break need not have the preceding page's setup.
      const upper=svg.querySelector('[data-paint-key$=":corner:top-left"]');
      const lower=svg.querySelector('[data-paint-key$=":corner:bottom-left"]');
      const edge = (node,side) => node.getBoundingClientRect()[side] - box.top + Number(node.getAttribute('stroke-width'))*zoom/2;
      const start=upper ? edge(upper,'bottom') : Number(ruler.dataset.contentOffsetPx);
      const end=lower ? edge(lower,'top') : box.height-(Number(ruler.dataset.pageLengthPx)-Number(ruler.dataset.contentOffsetPx)-Number(ruler.dataset.contentLengthPx));
      if (!(start>=0 && end>start && end<=box.height+1)) continue;
      used.add(key);
      const signature=[box.height,start,end,zoom].map(v=>v.toFixed(4)).join('/');
      let row=rows.get(key);
      if (row?.dataset.layout !== signature) {
        row?.remove();
        row=build(box.height,start,Math.min(end,box.height),zoom);
        row.dataset.layout=signature;
        rows.set(key,row);
      }
      row.style.transform='translateY('+(box.top-rail.top)+'px)';
    }
    for (const [key,row] of rows) if (!used.has(key)) { row.remove(); rows.delete(key); }
    if (rows.size && layer.parentElement!==ruler) ruler.appendChild(layer);
    if (!rows.size) layer.remove();
  }
  let scheduled;
  const schedule=()=>{scheduled ??= win.requestAnimationFrame(()=>{scheduled=undefined;render();});};
  scroll.addEventListener('scroll',schedule,{passive:true});
  const changes=new win.MutationObserver(schedule);
  changes.observe(root,{subtree:true,attributes:true,attributeFilter:['data-page-offset-px','data-zoom-scale','data-content-length-px','data-writer-surface-visibility']});
  return {schedule,dispose(){
    changes.disconnect();
    scroll.removeEventListener('scroll',schedule);
    if (scheduled!==undefined) win.cancelAnimationFrame(scheduled);
    clear();
  }};
}

// Writer horizontally recenters after its viewport changes width. Preserve
// the last horizontal origin across panel reflow, never the vertical offset.
// Zoom, navigation and direct scrolling are owned by the native editor.
function keepHorizontalOrigin(win,scroll){
  let width=scroll.clientWidth,left=scroll.scrollLeft,timer;
  const release=()=>{
    win.clearTimeout(timer);timer=undefined;
    if(scroll.clientWidth===width)left=scroll.scrollLeft;
  };
  const settle=()=>{
    if(!scroll.clientWidth||scroll.clientWidth!==width)return;
    if(timer===undefined)left=scroll.scrollLeft;
    else if(scroll.scrollLeft!==left)scroll.scrollLeft=left;
  };
  const resize=new win.ResizeObserver(()=>{
    const current=scroll.clientWidth;
    if(!current||current===width)return;
    width=current;
    win.clearTimeout(timer);
    timer=win.setTimeout(release,230);
    settle();
  });
  const inputs=['wheel','touchstart','pointerdown','keydown'];
  for(const name of inputs)win.addEventListener(name,release,true);
  scroll.addEventListener('scroll',settle,{passive:true});
  resize.observe(scroll);
  return ()=>{
    win.clearTimeout(timer);resize.disconnect();
    for(const name of inputs)win.removeEventListener(name,release,true);
    scroll.removeEventListener('scroll',settle);
  };
}

// The native grid can show up to eight pages across. Limit its measured viewport
// to two paper widths. Writer still owns pagination, zoom, scrolling and selection.
export function installWriterPageLayout(root, win, onMeasure, fillAdjacent = false) {
  const scroll = root.querySelector('.writer-document-preview__scroll');
  if (!scroll) return () => {};
  // The ruler reports offsets relative to the scrollport, not the full workspace.
  const region = scroll.closest('.writer-next-workbench__document-region') ?? root;
  const body = region.closest('.writer-next-workbench__body');
  const releaseOrigin=fillAdjacent ? keepHorizontalOrigin(win,scroll) : undefined;
  const scales=fillAdjacent ? adjacentPageScales(root,win,scroll) : undefined;
  const pageSelector = 'svg[data-paint-key^="page:"]';
  let scheduled;
  const measure = () => {
    scheduled = undefined;
    scales?.schedule();
    const paper = Array.from(scroll.querySelectorAll(pageSelector)).find(el => el.getBoundingClientRect().width > 0);
    if (!paper) return;
    const width = paper.getBoundingClientRect().width;
    const gap = Math.max(12, 24 * (parseFloat(root.querySelector('.editor-statusbar__zoom-value')?.textContent) || 100) / 100);
    // Use the whole editor, not the scrollport constrained for two sheets.
    // Opening the outline must not reduce its own available width a second time.
    if (body && width > 0) {
      const right = body.querySelector('.writer-next-workbench__right-panel')?.offsetWidth ?? 0;
      const rail = parseFloat(win.getComputedStyle(body).getPropertyValue('--office-writer-rail')) || 0;
      onMeasure?.(body.clientWidth - right - rail, width);
    }
    const limit = Math.ceil(width * 2 + gap + 16);
    if (region.style.getPropertyValue('--office-writer-limit') !== limit + 'px') {
      region.style.setProperty('--office-writer-limit', limit + 'px');
    }
  };
  const schedule = () => { scheduled ??= win.requestAnimationFrame(measure); };
  const mutations = new win.MutationObserver(schedule);
  mutations.observe(scroll, {childList:true,subtree:true,attributes:true,attributeFilter:['width','viewBox']});
  const sizes = new win.ResizeObserver(schedule);
  sizes.observe(scroll.parentElement);
  if (body) sizes.observe(body);
  measure();
  return () => {
    releaseOrigin?.();
    scales?.dispose();
    mutations.disconnect();
    sizes.disconnect();
    if (scheduled !== undefined) win.cancelAnimationFrame(scheduled);
    region.style.removeProperty('--office-writer-limit');
  };
}
