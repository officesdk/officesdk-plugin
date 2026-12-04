import assert from 'node:assert/strict';
import test from 'node:test';
import {createCardFocus} from '../src/client/deck-chat.mjs';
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
