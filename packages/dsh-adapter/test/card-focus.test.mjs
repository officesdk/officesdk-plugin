import assert from 'node:assert/strict';
import test from 'node:test';
import {bindCardPreview,createCardFocus} from '../src/client/deck-chat.mjs';
import {fileAddress} from '../src/client/address.mjs';

function surface(paths) {
  const layout={mode:'push',tabs:{}};
  const tab=(id,p)=>({id,contentId:fileAddress('chat',p)});
  paths.forEach((p,i)=>{layout.tabs[i]=tab(String(i),p);});
  const sidebar={
    session:'chat',selected:'0',opens:0,focusRequests:0,expanded:true,
    mounted:{getSnapshot:()=>sidebar.session},mountedSurface:()=>({layout}),
    active:()=>layout.tabs[sidebar.selected],isExpanded:()=>sidebar.expanded,
    toggleExpanded:()=>{sidebar.expanded=!sidebar.expanded;},
    focus:id=>{sidebar.selected=id;},
    openResource:address=>{
      sidebar.opens++;
      const id=String(Object.keys(layout.tabs).length);
      layout.tabs[id]={id,contentId:address}; sidebar.selected=id;
    },
    commandTarget:()=>({sessionId:sidebar.session,tabId:sidebar.selected}),
    toggleFullscreen:()=>{sidebar.focusRequests++;layout.mode='fullscreen';}
  };
  return {sidebar,layout};
}
test('an absolute card reuses its relative native tab, across all formats and repeated focus',async()=>{
  for(const ext of ['docx','xlsx','pptx']){
    const {sidebar,layout}=surface(['another/report.'+ext,'nested/report.'+ext]);
    const focus=createCardFocus(()=>sidebar);
    const entry={sessionId:'chat',cwd:'/project',path:'/project/nested/report.'+ext};
    await focus(entry);await focus(entry);
    assert.equal(sidebar.selected,'1');assert.equal(sidebar.opens,0);
    assert.equal(sidebar.focusRequests,1);assert.equal(Object.keys(layout.tabs).length,2);
  }
});
test('a native card without cwd uses real paths, keeping same-name originals distinct',async()=>{
  const {sidebar}=surface(['a/报告.docx','b/报告.docx']);
  const focus=createCardFocus(()=>sidebar,async(_,file)=>({realPath:file.startsWith('/')?file:'/work/'+file}));
  await focus({sessionId:'chat',path:'/work/b/报告.docx'});
  assert.equal(sidebar.selected,'1');assert.equal(sidebar.opens,0);
});
test('an unopened file opens once, and a collapsed sidebar expands',async()=>{
  const {sidebar,layout}=surface([]);sidebar.expanded=false;
  const focus=createCardFocus(()=>sidebar);
  const entry={sessionId:'chat',cwd:'/project',path:'new.docx'};
  await focus(entry);await focus(entry);
  assert.equal(sidebar.opens,1);assert.ok(sidebar.expanded);assert.equal(layout.mode,'fullscreen');
});
test('an old card lookup cannot select a tab after a session change',async()=>{
  const {sidebar}=surface(['a/报告.docx']);
  const focus=createCardFocus(()=>sidebar,async()=>({realPath:'/p/a/报告.docx'}));
  const pending=focus({sessionId:'chat',path:'/p/a/报告.docx'});sidebar.session='other';await pending;
  assert.equal(sidebar.opens,0);assert.equal(sidebar.focusRequests,0);
});

test('native DSH floating reuses the tab and drops stale cross-session requests',async()=>{
  const {placement,moveDocument}=await import('../src/client/document-actions.mjs');
  const {sidebar,layout}=surface(['a.docx']);
  const calls=[];
  layout.nodes={p:{kind:'pane',id:'p',host:'dock',tabs:['0']}};
  assert.equal(placement(sidebar,'chat','0'),undefined);
  sidebar.float=id=>calls.push(['float',id]);
  sidebar.dock=id=>calls.push(['dock',id]);
  const intent=placement(sidebar,'chat','0');
  assert.equal(moveDocument(sidebar,'chat','0',intent),true);
  layout.nodes.p.host='float';
  assert.equal(moveDocument(sidebar,'chat','0',intent),false);
  const dock=placement(sidebar,'chat','0');
  assert.equal(moveDocument(sidebar,'chat','0',dock),true);
  sidebar.session='other';
  assert.equal(moveDocument(sidebar,'chat','0',dock),false);
  assert.deepEqual(calls,[['float','0'],['dock','p']]);
});

test('float measures only the clicked tab at open time and leaves docking and invalid bounds to DSH', async () => {
  const {placement,moveDocument}=await import('../src/client/document-actions.mjs');
  const {sidebar,layout}=surface(['a.docx','b.xlsx']);
  layout.nodes={p:{kind:'pane',id:'p',host:'dock',tabs:['0']},q:{kind:'pane',id:'q',host:'dock',tabs:['1']}};
  const calls=[];
  sidebar.float=(...args)=>calls.push(args);
  sidebar.dock=(...args)=>calls.push(args);
  let measured=0;
  const rect={x:720.5,y:24,width:518.5,height:814};
  const anchor={closest:selector=>{
    assert.equal(selector,'[data-dockkit-pane]');
    return {getBoundingClientRect(){ measured++;return rect; }};
  }};
  const move=()=>moveDocument(sidebar,'chat','1',placement(sidebar,'chat','1'),anchor);
  move();
  layout.nodes.q.host='float';
  move();
  assert.equal(measured,1);
  layout.nodes.q.host='dock';
  rect.width=700;
  move();
  rect.height=0;
  move();
  rect.height=NaN;
  move();
  assert.deepEqual(calls,[
    ['1',{x:720.5,y:24,width:518.5,height:814}],['q'],
    ['1',{x:720.5,y:24,width:700,height:814}],['1'],['1'],
  ]);
});

test('card edit reuses a tab without entering fullscreen or crossing sessions',async()=>{
  const {sidebar}=surface(['a.docx','b.xlsx']);
  const open=createCardFocus(()=>sidebar);
  for(const path of ['b.xlsx','slides.pptx','slides.pptx','a.txt'])
    await open({sessionId:'chat',cwd:'/project',path,fullscreen:false});
  await open({sessionId:'another',path:'other.docx',fullscreen:false});
  assert.equal(sidebar.opens,1);
  assert.equal(sidebar.focusRequests,0);
  assert.equal(sidebar.selected,'2');
});

test('a normal delivery card reuses the original tab and delegates new files to the host viewer', async()=>{
  const {sidebar}=surface(['a.docx','b.xlsx']);
  const open=createCardFocus(()=>sidebar);
  const files=[];
  for(const path of ['b.xlsx','slides.pptx','a.docx'])
    await open({sessionId:'chat',cwd:'/project',path,fullscreen:false,openFile:value=>files.push(value)});
  assert.deepEqual(files,['slides.pptx']);
  assert.equal(sidebar.opens,0);
  assert.equal(sidebar.focusRequests,0);
  assert.equal(sidebar.selected,'0');
});

function nativeCard(sidebar, path, {canWrite, probe}={}) {
  // Node's EventTarget needs an options object to remove capturing listeners.
  class Preview extends EventTarget {
    removeEventListener(type, fn, options) {
      super.removeEventListener(type, fn, options === true ? {capture:true} : options);
    }
  }
  const preview = new Preview();
  preview.title = path;
  const native = [], errors = [];
  const actions = {closest: selector => selector === '[data-presented-file]' ?
    {querySelector: button => button === ':scope > button' ? preview : null} : null};
  const focus = createCardFocus(()=>sidebar, probe, canWrite);
  const dispose = bindCardPreview(actions, 'chat', '/project', ()=>sidebar, focus, message=>errors.push(message));
  preview.click = (options={}) => {
    const event = Object.assign(new Event('click', {cancelable:true}), {button:0, ...options});
    if (preview.dispatchEvent(event)) native.push(preview.title);
  };
  return {preview, native, errors, dispose};
}

test('native mouse and keyboard activation reuse the writable original, including when a read-only alias is active', async()=>{
  for (const ext of ['docx','xlsx','pptx']) {
    const path = '/project/report.' + ext;
    const {sidebar} = surface([path, 'report.' + ext, 'other/report.' + ext]);
    const {preview,native,errors,dispose} = nativeCard(sidebar,path,{canWrite:id=>id==='1'});
    preview.click({detail:1});
    assert.equal(sidebar.selected,'1');
    sidebar.selected='2';
    preview.click({detail:0});
    await new Promise(resolve=>setImmediate(resolve));
    assert.equal(sidebar.selected,'1');
    assert.deepEqual([native,errors,sidebar.opens,sidebar.focusRequests],[[],[],0,0]);
    dispose();
    preview.click();
    assert.deepEqual(native,[path]);
  }
});

test('a distinct original, modifier keys, non-Office files and an empty sidebar retain native handling',async()=>{
  const {sidebar} = surface(['a/report.xlsx']);
  const path='/project/b/report.xlsx';
  const {preview,native,errors,dispose}=nativeCard(sidebar,path,{probe:async(_,p)=>({realPath:p})});
  preview.click();
  await new Promise(resolve=>setImmediate(resolve));
  assert.deepEqual(native,[path]);
  preview.title='/project/a/report.xlsx';
  preview.click({metaKey:true});
  preview.title='/project/note.txt';
  preview.click();
  assert.deepEqual(native,[path,'/project/a/report.xlsx','/project/note.txt']);
  assert.deepEqual(errors,[]);
  dispose();
  const empty=nativeCard(surface([]).sidebar,path);
  empty.preview.click();
  assert.deepEqual(empty.native,[path]);
  empty.dispose();
});

test('a pending native card does not forward a stale click after navigation, unmount or a change of file',async()=>{
  for (const action of ['switch','dispose','replace']) {
    const {sidebar}=surface(['a.docx']);
    const {preview,native,errors,dispose}=nativeCard(sidebar,'/project/b.docx',{probe:async()=>({})});
    preview.click();
    if (action==='switch') sidebar.session='new';
    if (action==='dispose') dispose();
    if (action==='replace') preview.title='/project/c.docx';
    await new Promise(resolve=>setImmediate(resolve));
    assert.deepEqual([native,errors,sidebar.opens],[[],[],0]);
    dispose();
  }
});

function windowAnchor(){
  const rect={left:850,top:20,x:850,y:20,width:450,height:750};
  const win={innerWidth:1300,innerHeight:800,screenX:30,screenY:100,
    getComputedStyle:()=>({getPropertyValue:()=>'dark'})};
  return {ownerDocument:{defaultView:win},closest:()=>({getBoundingClientRect:()=>rect})};
}

test('native float uses absolute coordinates and the fallback visibly offsets the document',async()=>{
  const {initialWindow}=await import('../src/client/document-window.mjs');
  const {placement,moveDocument}=await import('../src/client/document-actions.mjs');
  const anchor=windowAnchor();
  assert.deepEqual(initialWindow(anchor),{width:450,height:750,originX:880,originY:120,screenX:1105,screenY:495,dark:true});
  const {sidebar,layout}=surface(['a.docx']);
  layout.nodes={p:{kind:'pane',id:'p',host:'dock',tabs:['0']}};
  let next;
  sidebar.float=(id,rect)=>{next=rect;};
  moveDocument(sidebar,'chat','0',placement(sidebar,'chat','0'),anchor);
  assert.ok(next.x<850 && next.y>20 && next.x+next.width<1300 && next.y+next.height<800);
});

test('a window cannot open with a pending edit, a failed flush or a stale lease',async()=>{
  const {floatEditor}=await import('../src/client/document-window.mjs');
  const anchor=windowAnchor();
  let calls=0,fallbacks=0;
  const c={platform:'darwin',lease:{id:'doc'},state:{backend:'kit',ready:true},
    set(p){Object.assign(this.state,p);},call(){calls++;return {unsupported:true};}};
  const open=()=>floatEditor(c,anchor,()=>{fallbacks++;});
  c.flushEditor=async()=>{throw Error('failed flush');};
  await assert.rejects(open,/failed flush/);
  assert.ok(!c.state.locked && !c.movingWindow);
  c.flushEditor=async()=>{c.state.unstaged=true;};
  await assert.rejects(open,/未同步/);
  c.state.unstaged=false;
  c.flushEditor=async()=>{c.lease={id:'other'};};
  await open();
  assert.deepEqual([calls,fallbacks],[0,0]);
  c.flushEditor=async()=>{};
  await open();
  assert.deepEqual([calls,fallbacks],[1,1]);
});

test('a document window requires its own view, peer and open token to dock',async()=>{
  const {DocumentWindows}=await import('../src/host/document-window.mjs');
  const native=new DocumentWindows('',{}),view={id:'example'},peer={id:'p'};
  native.windows.set(view.id,{view,peer:peer.id,key:'current',commands:{close(){}},events:{close(){}}});
  const dock=(v,p,key)=>native.handle(v,p,{float:'dock',key},new AbortController().signal);
  await assert.rejects(dock(view,peer,'old'));
  await assert.rejects(dock({...view},peer,'current'));
  await assert.rejects(dock(view,{id:'other'},'current'));
  assert.equal(native.windows.size,1);
  await dock(view,peer,'current');
  assert.equal(native.windows.size,0);
});

test('floating Kit uses the full window, with native save and dock and no duplicate toolbar',async()=>{
  const {documentWindowPage}=await import('../src/host/document-window.mjs');
  for(const dark of [false,true])for(const en of [false,true]){
    const html=documentWindowPage('fixture',8,dark,en);
    assert.doesNotMatch(html,/<header|<strong|<button|id="(?:save|dock)"/);
    assert.match(html,/html,body,iframe\{[^}]*height:100%/);
    assert.match(html,/window\.requestDocumentSave=.*!frame\.inert.*kind:'save'/);
    assert.match(html,/window\.returnToDesk=.*kind:'dock'/);
    assert.match(html,/event\.origin!==location\.origin/);
  }
});
