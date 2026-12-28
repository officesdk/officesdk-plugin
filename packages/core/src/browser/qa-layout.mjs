const pause=ms=>new Promise(resolve=>setTimeout(resolve,ms));
const encoded=new TextEncoder();
async function digest(data) {
  const hash=await crypto.subtle.digest('SHA-256',typeof data==='string'?encoded.encode(data):data);
  return Array.from(new Uint8Array(hash),v=>v.toString(16).padStart(2,'0')).join('');
}
const visible=el=>el.getBoundingClientRect().width>0 && el.getBoundingClientRect().height>0;

// The SVG rectangle includes the font's extra leading. For horizontal native
// text, measure the drawn glyphs using the same font and baseline as the SVG.
function glyphBox(run,ctx){
  const rect=run.getBoundingClientRect();
  if(!ctx || !run.matches('text[data-mop-svg-text="true"][x="0"][y="0"]') ||
    run.children.length || run.hasAttribute('dy'))return rect;
  const m=run.getScreenCTM(),s=run.ownerDocument.defaultView.getComputedStyle(run);
  if(!m || m.b || m.c || m.a<=0 || m.d<=0 || s.writingMode!=='horizontal-tb' ||
    !['auto','alphabetic'].includes(s.dominantBaseline))return rect;
  ctx.font=[s.fontStyle,s.fontWeight,s.fontSize,s.fontFamily].join(' ');
  const metrics=ctx.measureText(run.textContent);
  const top=m.f-m.d*metrics.actualBoundingBoxAscent;
  const bottom=m.f+m.d*metrics.actualBoundingBoxDescent;
  if(!(top<bottom && top>=rect.top-1 && bottom<=rect.bottom+1))return rect;
  return {left:rect.left,right:rect.right,top,bottom};
}

// Bind bounds to complete text runs by content and position. Only the fingerprint
// and geometry travel back to the local checker, never the slide text.
async function textBounds(svg) {
  const bodies=[...svg.querySelectorAll('[data-mop-svg-text-body="true"]')];
  const rect=svg.getBoundingClientRect(),box=svg.viewBox?.baseVal;
  if(!box?.width || !box.height || !rect.width || !rect.height || bodies.length>300)return [];
  const x=v=>Math.round((box.x+(v-rect.left)*box.width/rect.width)/1270);
  const y=v=>Math.round((box.y+(v-rect.top)*box.height/rect.height)/1270);
  const ctx=svg.ownerDocument.createElement('canvas').getContext('2d');
  const result=await Promise.all(bodies.map(async body=>{
    const runs=[...body.querySelectorAll('text')].filter(t=>t.textContent?.trim());
    if(!runs.length || runs.length>500 || !runs.every(visible))return;
    const text=runs.map(t=>t.textContent).join('').replace(/\s+/gu,'');
    const boxes=runs.map(t=>glyphBox(t,ctx));
    return [await digest(text),x(Math.min(...boxes.map(r=>r.left))),y(Math.min(...boxes.map(r=>r.top))),
      x(Math.max(...boxes.map(r=>r.right))),y(Math.max(...boxes.map(r=>r.bottom)))];
  }));
  return result.filter(Boolean);
}

async function vectorPage(svg,writer){
  const runs=[...svg.querySelectorAll(writer?'text[data-writer-document-content]':'text')];
  const text=runs.map(item=>item.textContent).join('');
  // The editor paints a sheet of paper and trim marks on an otherwise empty page.
  // Keep authored vector art and pictures, even when there is no text.
  const shapes=[...svg.querySelectorAll('image,path,polygon,rect,line,polyline,ellipse,circle,foreignObject')]
    .filter(n=>!n.closest('defs,clipPath,mask,[data-mop-svg-background="true"],[data-z-layer="page-background"],[data-z-layer="page-chrome"],[data-paint-key^="page-chrome:"]'));
  const layout=runs.concat(shapes).map(el=>{
    const box=el.getBBox();
    // Group transforms position text bodies on the slide. Ignore the viewer's
    // own zoom and per-session ids, but detect movement of a complete group.
    const parents=[];
    if(!writer)for(let p=el.parentElement;p && p!==svg;p=p.parentElement){
      if(p.hasAttribute('transform'))parents.push(p.getAttribute('transform'));
    }
    return [el.localName, ...[box.x,box.y,box.width,box.height].map(n=>Math.round(n*10)),
      el.getAttribute('transform'),parents,el.getAttribute('font-size'),el.getAttribute('fill')?.replace(/^url\(.+$/,'paint'),
      el.localName==='text'?el.ownerDocument.defaultView.getComputedStyle(el).fontSize:null];
  });
  const frame=await digest(JSON.stringify([svg.getAttribute('viewBox'),text,layout]));
  return {text:writer?text:'',blank:!text.trim()&&!shapes.length,frame};
}

const writerTile='svg[data-paint-key^="page:"][data-surface-kind="tile"]';
async function slides(doc,editor,expected,signal) {
  const {PowerPoint}=editor.api.presentation.getJsApi();
  let ids;
  await PowerPoint.run(async ctx=>{
    const all=ctx.presentation.slides;
    all.load('items/id');
    await ctx.sync();
    ids=all.items.map(s=>s.id);
  });
  if(ids.length!==expected || new Set(ids).size!==expected)throw Error('幻灯片清单不完整。');
  const pages=[];
  for(const id of ids){
    signal.throwIfAborted();
    await PowerPoint.run(async ctx=>{
      ctx.presentation.setSelectedSlides([id]);
      await ctx.sync();
    });
    let last;
    for(let j=0;j<40;j++){
      signal.throwIfAborted();
      const surface=doc.querySelector('svg.ppt-slide-surface[data-mop-svg-definition-namespace^="mop-main-"]');
      if(surface?.getAttribute('data-mop-svg-slide')===String(id) && visible(surface) &&
          doc.fonts.status==='loaded' && !surface.querySelector('text[font-family*="mop-pending-font"]')){
        const page=await vectorPage(surface,false);
        page.ink=await textBounds(surface);
        // The first canvas measurement can use fallback glyphs even after
        // the slide SVG exists. Wait for both measurements to settle.
        const sample=JSON.stringify([page.frame,page.ink]);
        if(sample===last && doc.fonts.status==='loaded'){
          pages.push(page);break;
        }
        last=sample;
      }else last=undefined;
      await pause(90);
    }
    if(pages.length!==ids.indexOf(id)+1)throw Error('幻灯片第 '+(pages.length+1)+' 页未绘制。');
  }
  return pages;
}

async function writerPages(doc,signal){
  const viewport=doc.querySelector('.writer-document-preview__scroll');
  const pages=new Map();
  const pageCount=()=>{
    const text=doc.querySelector('.editor-statusbar__page-trigger .editor-statusbar__stat-value')?.textContent;
    return Number(text?.match(/\/\s*(\d+)\s*$/u)?.[1])||undefined;
  };
  let stalled=0;
  // Writer virtualizes pages. Retain rendered text and geometry only for the duration of this inspection.
  if(viewport?.scrollTop){viewport.scrollTop=0;await pause(120);}
  for(let step=0;step<=320;step++){
    signal.throwIfAborted();
    for(const tile of doc.querySelectorAll(writerTile)){
      if(!visible(tile))continue;
      const id=Number(tile.getAttribute('data-paint-key').slice(5));
      if(!id || pages.has(id))continue;
      pages.set(id,await vectorPage(tile,true));
      if(pages.size>200)throw Error('文档超过 200 页，需要分段复核。');
    }
    const count=pageCount();
    if(count>200)throw Error('文档超过 200 页，需要分段复核。');
    if(count===pages.size || !viewport || viewport.scrollTop+viewport.clientHeight>=viewport.scrollHeight-1)break;
    const old=viewport.scrollTop;
    viewport.scrollTop+=Math.max(60,Math.floor(viewport.clientHeight*0.85));
    await pause(100);
    // The initial caret placement may restore the scroll position once.
    stalled=old===viewport.scrollTop?stalled+1:0;
    if(stalled>=4 || step===320)throw Error('预览页未全部绘制。');
  }
  const count=pageCount();
  if(!pages.size || (count && count!==pages.size) ||
     [...pages.keys()].some(id=>!Number.isSafeInteger(id)||id<1||id>pages.size))
    throw Error('无法完整读取页面，请复核文档。');
  return Array.from({length:pages.size},(_,i)=>pages.get(i+1));
}

async function canvasFrame(doc){
  const area=c=>c.width*c.height;
  const surface=[...doc.querySelectorAll('.sm-sheet-canvas-wrapper canvas')].filter(c=>visible(c) && area(c)>40000 && area(c)<16e6)
    .sort((a,b)=>area(b)-area(a))[0];
  if(!surface)return;
  const image=surface.getContext('2d')?.getImageData(0,0,surface.width,surface.height);
  if(!image || !image.data.some((v,i)=>i%4===3 && v))return;
  return digest(image.data);
}

async function sheets(doc,expected,signal){
  const tabs=()=>[...doc.querySelectorAll('.sm-sheet-tab-item')];
  if(tabs().length!==expected)throw Error('部分工作表隐藏或未能载入，需核对。');
  const pages=[];
  for(let i=0;i<expected;i++){
    signal.throwIfAborted();
    const tab=tabs()[i];
    if(!tab?.classList.contains('active-tab')){
      const label=tab?.querySelector('.sm-sheet-tab-name')??tab;
      for(const type of ['mousedown','mouseup','click'])label?.dispatchEvent(new doc.defaultView.MouseEvent(type,
        {bubbles:true,cancelable:true,button:0,view:doc.defaultView}));
      await pause(150);
    }
    let last;
    for(let j=0;j<12;j++){
      signal.throwIfAborted();
      if(tabs()[i]?.classList.contains('active-tab')){
        const frame=await canvasFrame(doc);
        if(frame && frame===last){pages.push({text:'',blank:false,frame});break;}
        last=frame;
      }
      await pause(90);
    }
    if(pages.length!==i+1)throw Error('第 '+(i+1)+' 张工作表画面未就绪。');
  }
  return pages;
}

export async function measureOfficePreview(doc,editor,suite,expected,signal){
  await Promise.race([doc.fonts.ready,pause(2500)]);
  await pause(400);
  signal.throwIfAborted();
  if(suite==='document')return writerPages(doc,signal);
  if(suite==='presentation')return slides(doc,editor,expected,signal);
  if(suite==='sheet')return sheets(doc,expected,signal);
  throw Error('不支持此文件的版面检查。');
}
