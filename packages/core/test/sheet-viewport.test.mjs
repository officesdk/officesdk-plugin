import test from 'node:test';
import assert from 'node:assert/strict';
import { sheetViewport, viewportGrowth, viewportDelta, fitSheetBody } from '../src/browser/sheet-viewport.mjs';

function sample({zoom=.89, width=1040, height=700, columns=18, rows=35}={}) {
  const grid = {
    zoom: () => zoom,
    FU: () => ({ Fi: (r,c) => r===1 && c===1 && { x:47, y:24, width, height } }),
    _getViewportColumnLayout: () => ({data:[{col:columns-1, x:47+17*49, width:49}]}),
    _getViewportRowLayout: () => ({data:[{row:rows-1, y:24+34*17, height:17}]}),
  };
  return { fs:{_AGS:grid}, id:'test', index:0, rowCount:rows, columnCount:columns };
}

test('89% fills both exposed axes from the last painted edge, at the current zoom', () => {
  const s=sample();
  assert.deepEqual(viewportGrowth(s), {cols:5, rows:8});
  assert.equal(s.fs._AGS.zoom(), .89);
  assert.deepEqual(viewportGrowth(sample({width:860})), {cols:0, rows:8});
  assert.equal(viewportGrowth(sample({width:850,height:580})), undefined);
});

test('sheet growth never shrinks or exceeds Excel limits, even on a large display', () => {
  assert.deepEqual(viewportGrowth(sample({columns:16383,rows:1048575,zoom:.2})), {cols:1,rows:1});
  assert.equal(viewportGrowth(sample({columns:16384,rows:1048576})), undefined);
  assert.equal(viewportGrowth({}), undefined);
  const s=sample();
  s.columnCount+=100;
  s.rowCount+=100;
  assert.equal(viewportGrowth(s), undefined);
});

test('layout changes target the active tab, without formatting cells or shifting existing data', () => {
  const s=sample();
  const change=viewportDelta(s,{cols:4,rows:0});
  assert.deepEqual(change,[{action:'retain',attributes:{id:s.id},data:{table:{
    rows:null, cols:[{action:'retain',data:18},{action:'insert',data:4}],
  }}}]);
  s.index=2;
  assert.deepEqual(viewportDelta(s,{cols:4,rows:0}), [{action:'retain',data:2}, ...change]);
});

test('viewer-only growth does not forward changes and releases its watchers', async () => {
  let tick, stop=0;
  const win={requestAnimationFrame:fn=>{tick=fn;return 1;},cancelAnimationFrame(){},clearTimeout(){},setTimeout(){},console};
  const root={isConnected:true,querySelector(){},addEventListener(){},removeEventListener(){}};
  const sheet=sample();
  const changes=[];
  Object.assign(sheet.fs._AGS, {C_setColumnCount:n=>changes.push(n), C_setRowCount:n=>changes.push(n)});
  const instance={activeSheet:sheet,eventSubscription:{addViewportSizeChangedListener:()=>()=>stop++}};
  const controller=new AbortController();
  const watcher=sheetViewport(win,instance,{root,signal:controller.signal,editable:false,forward:()=>changes.push('write')});
  watcher.start();
  await tick();
  controller.abort();
  await tick();
  assert.deepEqual(changes,[23,43]);
  assert.equal(stop,1);
});

test('a restored ribbon height is corrected against the actual footer and adapts on resize', () => {
  let top=80, bottom=753, height=639;
  const attrs={};
  const body={
    style:{}, getAttribute:k=>attrs[k], setAttribute:(k,v)=>{attrs[k]=v;},
    getBoundingClientRect:()=>({top,width:1150,height,bottom:top+height}),
  };
  const footer={getBoundingClientRect:()=>({height:36,top:bottom})};
  const root={querySelector:()=>({querySelector:key=>key.endsWith('.s-body')?body:key.endsWith('.sm-sheet-footer')?footer:null})};
  fitSheetBody(root,()=>{});
  assert.equal(body.style.height,'673px');
  top=114;bottom=680;height=673;
  fitSheetBody(root,()=>{});
  assert.equal(body.style.height,'566px');
  body.style.height='100%';
  fitSheetBody(root,()=>{});
  assert.equal(body.style.height,'100%');
});
