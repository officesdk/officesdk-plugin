import assert from 'node:assert/strict';
import test from 'node:test';
import {wordTemplate,pptTemplate} from '../src/host/template-match.mjs';
import { install } from '../src/client/plugin.mjs';
import { createComposerRegistry } from '../src/client/selection-bridge.mjs';
import { AgentBridge } from '../src/client/agent.mjs';

test('a script output is reported open only after its own native editor is ready', async () => {
  let ready;
  const rendered = new Promise(resolve => { ready = resolve; });
  const controller = { whenReady: () => rendered };
  const bridge = new AgentBridge({
    controllers: {byAddress:new Map(), wait:async () => controller},
    openResource:async () => {},
  });
  let finished = false;
  const opening = bridge.run('s',{kind:'read',path:'target.pptx',previewPhase:'ready'},new AbortController().signal)
    .then(result => { finished = true; return result; });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(finished,false);
  ready();
  assert.deepEqual(await opening,{opened:true});
});

test('the requested deliverable selects an installed, compatible template',()=>{
  const ids=['blank','gongwen','weekly-report','meeting-minutes','product-requirements','project-plan','project-proposal','formal-letter'];
  for(const [intent,expected] of [['整理本周的产品需求','product-requirements'],['例会记录','meeting-minutes'],['立项建议书','project-proposal'],['随手记','blank'],['董事会致函','formal-letter'],['周报','weekly-report'],['实施计划','project-plan'],['下发通知','gongwen']]) {
    assert.equal(wordTemplate(intent,'draft.docx',ids),expected);
  }
  for (const intent of ['给我生成一个介绍咖啡历史的word', '介绍会议纪要怎么写', '把会议纪要改写成一篇科普文章', 'An article about official notices', '普通文章，不要公文', '写个发到群里的活动通知', '写一篇关于公文的文章']) {
    assert.equal(wordTemplate(intent, '公文.docx', ids), 'blank', intent);
  }
  assert.equal(wordTemplate('根据咖啡活动资料，整理成一份机关通知', 'draft.docx', ids), 'gongwen');
  const packs=[{id:'slide-002',count:8,terms:[]},{id:'slide-008',count:7,terms:[]},{id:'slide-000',count:1,terms:[]},{id:'design',terms:['活动策划']}];
  assert.equal(pptTemplate('员工培训','季度汇报.pptx',packs,7),'slide-008');
  assert.equal(pptTemplate('团队汇报','draft.pptx',packs,8),'slide-002');
  assert.equal(pptTemplate('空白幻灯片','draft.pptx',packs,1),'slide-000');
  assert.equal(pptTemplate('员工培训','draft.pptx',packs,4),undefined);
  assert.equal(pptTemplate('把季度复盘改写成员工培训','季度汇报.pptx',packs,7),'slide-008');
  assert.equal(pptTemplate('历史科普','季度汇报.pptx',packs,8),undefined);
  assert.equal(pptTemplate('社区活动策划','draft.pptx',packs,4),'design');
});

test('preparation never opens a sidebar resource or waits for the editor', async () => {
  const bridge = new AgentBridge({});
  assert.deepEqual(await bridge.run('s',{kind:'read',path:'武汉.pptx',previewPhase:'prepare'},new AbortController().signal),{preparing:false});
});

test('submitting Wuhan PPT in the mounted conversation leaves the sidebar closed while planning', async t => {
  const composers = createComposerRegistry();
  const resources = [], disposers = [];
  const sidebar = {mounted:{getSnapshot:()=>'wuhan',subscribe:()=>()=>{}}, openResource:address=>resources.push(address)};
  const ctx = {
    effect:setup=>disposers.push(setup()), locale:{register(){}}, slots:{inject(){}}, documentPreviews:{register(){}},
    get:key=>key === 'sidebarRightTabs' ? {register(){}} : undefined,
    connection:{rpc:{call:(_peer,_method,_args,signal)=>new Promise((_,reject)=>signal.addEventListener('abort',()=>reject(signal.reason),{once:true}))}},
  };
  t.after(()=>{for (const dispose of disposers.reverse()) if (typeof dispose === 'function') dispose();});
  install(ctx, {}, {document:{}, sidebarRight:sidebar, composers});
  composers.set('wuhan', {}, {running:true,chat:{nodes:[{kind:'user',turn:1,time:Date.now(),content:[{type:'text',text:'给我生成一个介绍武汉的ppt'}]}]}});
  await new Promise(resolve=>setImmediate(resolve));
  assert.deepEqual(resources, []);
});
