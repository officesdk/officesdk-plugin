import test from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {createOfficeWorkspace} from '../src/host/office-workspace.mjs';
import {AgentBridge} from '../src/client/agent.mjs';
import {owner,setup,code} from '../../kit-host/test/helpers.mjs';

function lab(t) {
  const {scope,docs,commands}=setup(t);
  const peer=owner(),opened=[],released=[];
  const service={
    kitDocs:docs,
    async scopeOf(id){assert.equal(id,scope.sessionId);return scope},
    writer:{accessFor:async()=> 'allowed'},
    suite:{source:{stat:docs.stat},authorize:async()=>{}},
    agents:{
      notify(_sid,message){released.push(message)},
      async request(sid,command){
        assert.equal(scope.sessionId,sid);
        if (command.kind==='workspace-open') {
          opened.push(command);
          const view=[...docs.views.values()].find(v=>v.realPath===command.path)??await docs.open(scope,command.path,peer);
          return {viewId:view.id};
        }
        assert.equal(command.kind,'workspace-read');
        return {revision:0,data:{paragraphs:[{text:'Live note'}]}};
      }
    }
  };
  const dispatch=createOfficeWorkspace(service);
  return {peer,scope,docs,commands,service,opened,released,run:args=>dispatch(scope.sessionId,args,AbortSignal.timeout(5000))};
}
const select={action:'select',files:[{path:'report.docx',role:'source'}]};

test('DSH pins the existing draft before opening other tabs and rejects all implicit saves',async t=>{
  const {scope,docs,peer,commands,opened,released,run}=lab(t);
  const {id}=await docs.open(scope,'report.docx',peer);
  await docs.change(id,peer,{seq:0,format:'mow-v1',body:'draft'});
  const selected=await run(select);
  assert.equal(selected.files[0].unsaved,true);
  assert.deepEqual(opened[0].holdViews,[id]);
  assert.equal(selected.files[0].permissions.write,false);
  await assert.rejects(docs.save(id,peer),code('busy'));
  await run({action:'close',workspaceId:selected.workspaceId});
  assert.equal(released[0].keepDraft,true);
  assert.equal(docs.view(id,peer).workspaceReservation,undefined);
  await docs.close(id,peer);
  assert(!commands().some(c=>c.op==='save'));
});

test('DSH rejects outside roots, aliases, duplicates and unauthorized targets before revealing any tab',async t=>{
  const {scope,service,opened,run}=lab(t);
  const source=path=>({path,role:'source'});
  const choose=(...files)=>run({action:'select',files});
  await assert.rejects(choose(source('../far.docx')),/LOCAL_WORKSPACE_REQUIRED/);
  await assert.rejects(choose(source('link.pptx')),/AMBIGUOUS_FILE_PATH/);
  await assert.rejects(choose(source('report.docx'),source(join(scope.workspaceRoot,'report.docx'))),/DUPLICATE_FILE/);
  service.writer.accessFor=async()=> 'denied';
  await assert.rejects(choose(source('report.docx'),{path:'deck.pptx',role:'target'}),/TARGET_NOT_WRITABLE/);
  assert.equal(opened.length,0);
});

test('DSH releases every reserved view after failed selection',async t=>{
  const {scope,docs,peer,service,run}=lab(t);
  const {id}=await docs.open(scope,'report.docx',peer);
  service.agents.request=async()=>{throw Error('NO_EDITOR')};
  await assert.rejects(run(select),/NO_EDITOR/);
  assert.equal(docs.view(id,peer).workspaceReservation,undefined);
  assert.equal((await run({action:'list'})).workspaceId,undefined);
});

test('DSH refuses a changed lease or an ordinary edit dispatched to a selected tab',async()=>{
  const bridge=new AgentBridge({});
  const controller={lease:{id:'new'},workspaceHold:'selected'};
  bridge.document=async()=>({controller,format:'docx'});
  await assert.rejects(bridge.run('one',{kind:'workspace-read',workspaceView:'old'}),/VIEW_CHANGED/);
  for (const kind of ['edit','rewrite','undo','table-fill'])
    await assert.rejects(bridge.run('one',{kind}),/WORKSPACE_PROTECTED/);
});
