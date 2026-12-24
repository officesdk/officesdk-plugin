import {withZoomMenu} from './file-zoom.mjs';

// Host font sizes and document zoom are both expressed in CSS pixels, independent of display density.
export function clientFontPixels(doc, hostValue) {
  const win=doc.defaultView, root=doc.documentElement;
  const style=win.getComputedStyle(root);
  const paragraphs=doc.querySelectorAll('[data-chat-turn] [data-chat-node-key] p,[data-chat-flow] [data-markdown] p');
  const reply=[...paragraphs].reverse().find(el=>el.getClientRects().length&&el.textContent.trim()&&!el.closest('button,blockquote,pre'));
  if(!hostValue&&reply)return parseFloat(win.getComputedStyle(reply).fontSize);
  const size=hostValue || style.getPropertyValue('--office-client-font') || style.getPropertyValue('--dsh-content-font-size') || style.getPropertyValue('--font-text-md-size');
  const probe=doc.createElement('span');
  probe.style.fontSize=size?.trim() || 'inherit';
  (doc.querySelector('[data-composer-seat] [contenteditable=true]')?.parentElement || doc.body).append(probe);
  const px=parseFloat(win.getComputedStyle(probe).fontSize);probe.remove();
  return px;
}

// Writer mounts offscreen measurement copies. Sample only painted runs from the document page.
function writerReadingSizes(doc,allowEmpty,bodyPoints) {
  const win=doc.defaultView;
  const tab=doc.querySelector('.toolbar-ribbon-header__tabs [data-tab-key="home"],.toolbar-ribbon-header__tabs [role="tab"]');
  if(!tab?.getBoundingClientRect().width)return;
  const label=[...tab.querySelectorAll('*')].find(el=>!el.children.length && el.textContent.trim()) || tab;
  const target=parseFloat(win.getComputedStyle(label).fontSize);
  if(bodyPoints>0 && target>0){
    const zoom=parseFloat(doc.querySelector('.editor-statusbar__zoom-value')?.textContent);
    if(zoom>0)return {target,body:bodyPoints*96/72*zoom/100};
  }
  const scroll=doc.querySelector('.writer-document-preview__scroll') || doc.querySelector('.writer-next-workbench__viewport');
  if(!scroll)return;
  const runs=[...scroll.querySelectorAll('text[data-writer-document-content]')];
  const sizes=new Map(), fallback=new Map(),seen=new Set();
  for(const run of runs){
    const key=run.getAttribute('data-paint-key');
    const rect=run.getBoundingClientRect();
    if(!rect.width||!rect.height||seen.has(key))continue;
    if(win.getComputedStyle(run).visibility!=='visible')continue;
    const matrix=run.getScreenCTM();
    const scale=matrix && Math.hypot(matrix.c,matrix.d);
    if(!(scale>0))continue;
    if(key)seen.add(key);
    const children=[...run.querySelectorAll('tspan')].filter(el=>!el.children.length);
    for(const el of children.length?children:[run]){
      const px=parseFloat(win.getComputedStyle(el).fontSize)*scale;
      const weight=el.textContent.trim().length;
      if(!weight||!(px>0))continue;
      const bucket=Math.round(px*100)/100;
      fallback.set(bucket,(fallback.get(bucket)||0)+weight);
      if(key?.startsWith('fragment:0/'))sizes.set(bucket,(sizes.get(bucket)||0)+weight);
    }
  }
  if(allowEmpty && !fallback.size && target>0){
    const pt=parseFloat(doc.querySelector('input[aria-label="字号"],input[aria-label="Font Size" i]')?.value) || 10.5;
    const zoom=parseFloat(doc.querySelector('.editor-statusbar__zoom-value')?.textContent);
    if(zoom>0)return {target,body:pt*96/72*zoom/100};
  }
  const body=[...(sizes.size?sizes:fallback)].sort((a,b)=>b[1]-a[1])[0]?.[0];
  if(target>0&&body>0)return {target,body};
}

const pendingOrigin = new WeakMap();

// Writer may replace or recenter the scroll surface after zoom and sidebar
// layout. Follow only the initial layout and yield to the first user action.
export function releaseWriterOrigin(doc) {
  pendingOrigin.get(doc)?.();
}

export function alignFirstWriterPage(doc) {
  const surface=()=>doc.querySelector('.writer-document-preview__scroll') ?? doc.querySelector('.writer-next-workbench__viewport');
  const scroll=surface();
  if(!scroll)return;
  pendingOrigin.get(doc)?.();
  // Paper that fits is centered by Writer's grid. Scrolling to the middle
  // of an overflowing page would hide the left margin and the ruler origin.
  const reset=el=>el.scrollTo({left:0,top:0,behavior:'instant'});
  reset(scroll);
  const win=doc.defaultView;
  if(!win || !doc.addEventListener)return;
  const lifetime=new AbortController();
  const options={capture:true,passive:true,signal:lifetime.signal};
  let timer;
  const correct=()=>{
    const el=surface();
    if(el && (el.scrollLeft || el.scrollTop))reset(el);
  };
  const stop=event=>{
    // Enter commits the SDK percentage and the following synthetic body
    // pointerdown dismisses its dropdown. Neither is a user takeover.
    if(event && !event.isTrusted && (
      (event.type==='keydown' && event.target?.matches?.('input.ui-input-number__input')) ||
      (event.type==='pointerdown' && event.target===doc.body)
    ))return;
    lifetime.abort();
    win.clearTimeout(timer);
    pendingOrigin.delete(doc);
  };
  pendingOrigin.set(doc,stop);
  for(const event of ['pointerdown','wheel','touchstart','keydown','pagehide'])win.addEventListener(event,stop,options);
  doc.addEventListener('scroll',event=>{if(event.target===surface())correct();},options);
  const settle=()=>{
    win.clearTimeout(timer);
    if(doc.hidden)return;
    correct();
    timer=win.setTimeout(()=>{correct();stop();},1500);
  };
  doc.addEventListener('visibilitychange',settle,options);
  settle();
}

// A virtualized cover can consist entirely of titles. Ask Writer for a
// bounded sample of prose from the document, independent of the visible page.
// Keep only numeric sizes. Never change the caret, style or document.
export async function writerBodyPoints(Word){
  let value;
  try{
    await Word.run(async ctx=>{
      const ps=ctx.document.body.paragraphs;
      ps.load('items/text,items/style,items/tableNestingLevel,items/isListItem');
      await ctx.sync();
      const prose=[],all=Array.from(ps.items);
      for(const p of all){
        const style=String(p.style??'').trim();
        if(p.tableNestingLevel>0 || p.isListItem || /^(?:heading|title|subtitle|caption|toc|header|footer|目录|标题|副标题|题注|页眉|页脚|shimo)/i.test(style))continue;
        const length=String(p.text??'').trim().length;
        if(length || all.length===1)prose.push({p,length});
      }
      // Sample across the body, with a cap on the influence of any one run.
      const rows=[];
      const substantial=prose.filter(row=>row.length>=18);
      const pool=substantial.length>=2?substantial:prose;
      const count=Math.min(pool.length,32);
      for(let i=0;i<count;i++){
        const row=pool[Math.floor((i+.5)*pool.length/count)];
        row.p.load('font/size');
        rows.push(row);
      }
      if(!rows.length)return;
      await ctx.sync();
      const weights=new Map();
      for(const {p,length} of rows){
        const pt=p.font?.size;
        if(Number.isFinite(pt)&&pt>=4&&pt<=96)
          weights.set(pt,(weights.get(pt)??0)+Math.min(160,Math.max(1,length)));
      }
      value=[...weights].sort((a,b)=>b[1]-a[1])[0]?.[0];
    });
  }catch{/* Older Kit builds can still measure visible text. */}
  return value;
}

export async function applyCompletedView(doc,suite,fontPx,sheetPoints,menuZoom=false,Word) {
  const win=doc.defaultView, q=selector=>doc.querySelector(selector);
  const layout=()=>new Promise(resolve=>win.requestAnimationFrame(()=>win.requestAnimationFrame(resolve)));
  async function enter(input,value) {
    const setter=Object.getOwnPropertyDescriptor(win.HTMLInputElement.prototype,'value').set;
    input.focus({preventScroll:true});setter.call(input,String(value));
    input.dispatchEvent(new win.Event('input',{bubbles:true}));
    if(input.closest('.sm-quick-jump'))await layout();
    if(!input.closest('.sm-quick-jump'))input.dispatchEvent(new win.KeyboardEvent('keydown',{key:'Enter',code:'Enter',keyCode:13,bubbles:true}));
    if(input.closest('.sm-quick-jump'))input.dispatchEvent(new win.KeyboardEvent('keypress',{key:'Enter',code:'Enter',keyCode:13,charCode:13,which:13,bubbles:true}));
    input.blur();
  }
  if(suite==='presentation') {
    const handle=q('.ppt-shell__navigator [role=separator][aria-orientation=vertical]');
    if(!handle)return false;
    const x=handle.getBoundingClientRect().left;
    handle.dispatchEvent(new win.MouseEvent('mousedown',{bubbles:true,button:0,clientX:x}));
    win.dispatchEvent(new win.MouseEvent('mousemove',{buttons:1,clientX:x-doc.documentElement.clientWidth}));
    await layout();
    win.dispatchEvent(new win.MouseEvent('mouseup',{button:0}));
    await layout();
    q('button[aria-label="适应窗口"],button[aria-label="Fit to window" i]')?.click();
    return true;
  }
  const word=suite==='document',sheet=suite==='sheet';
  if(!word&&(!sheet||!Number.isFinite(fontPx)||fontPx<=0))return false;
  if(sheet){
    const first=[...doc.querySelectorAll('.sm-sheet-tab,.sm-sheet-tab-item,[role=tab][data-sheet-id]')].find(el=>el.offsetWidth);
    first?.click();

    await layout();
  }
  if(word)alignFirstWriterPage(doc);
  const entry=word && menuZoom && pendingOrigin.get(doc);
  const userTookOver=()=>entry && entry!==pendingOrigin.get(doc);
  await layout();
  const control=q(word?'.editor-statusbar__zoom-value':'.text-zoom-scale');
  if(!control)return false;
  let ratio;
  const bodyPoints=word && menuZoom && Word ? await writerBodyPoints(Word) : undefined;
  if(word){
    if(userTookOver())return true;
    const sizes=writerReadingSizes(doc,menuZoom,bodyPoints);
    if(!sizes)return false;
    ratio=sizes.target/sizes.body;
    if(Math.abs(sizes.target-sizes.body)<.25){
      alignFirstWriterPage(doc);
      return true;
    }
  }else{
    const fontInput=q('input[aria-label="字号"],input[aria-label="Font Size" i]');
    const bodyPx=(sheetPoints || parseFloat(fontInput?.value))*96/72;
    if(!(bodyPx>0))return false;
    ratio=fontPx/bodyPx;
  }
  const applied=await withZoomMenu(doc,control,async()=>{
    await layout();
    const input=[...doc.querySelectorAll('input.ui-input-number__input')].find(el=>el.offsetWidth && el.value.includes('%'));
    if(!input)return false;
    const current=word?parseFloat(input.value):100;
    if(!(current>0))return false;
    const percent=Math.min(Number(input.max)||500,Math.max(Number(input.min)||10,Math.round(current*ratio)));
    await enter(input,percent);await layout();
    return true;
  });
  if(!applied)return false;
  if(sheet){const address=q('.sm-quick-jump input');if(address)await enter(address,'A1');}
  if(!word)return true;
  // Closing the zoom menu can recenter a wide page on the next paint.
  await layout();
  if(userTookOver())return true;
  alignFirstWriterPage(doc);
  const painted=writerReadingSizes(doc,menuZoom,bodyPoints);
  return Boolean(painted && Math.abs(painted.target-painted.body)<.6);
}
