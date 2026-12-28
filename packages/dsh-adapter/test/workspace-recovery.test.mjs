import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'node:fs/promises';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {workspaceRecovery,recoveryRoot} from '../src/host/workspace-recovery.mjs';
import {refreshIntent} from '../src/tools/workspace-turn.mjs';
import {digest} from '../src/host/workspace-links.mjs';

async function lab(t,states=['saved','save-uncertain']){
  const base=await fs.realpath(await fs.mkdtemp(join(tmpdir(),'office-recover-')));
  t.after(()=>fs.rm(base,{recursive:true,force:true}));
  const root=join(base,'project'),dataRoot=join(base,'private');
  await fs.mkdir(root);await fs.mkdir(dataRoot);
  const scope={sessionId:'chat',workspaceRoot:root},views=new Map(),writes=[];
  const atomic={withFileLock:(_,f)=>f(),writeFileAtomic:(p,body,opts)=>fs.writeFile(p,body,opts)};
  const signal=new AbortController();
  const s={dataRoot,kitDocs:{views},scopeOf:async()=>scope,suite:{source:{stat:async(_,path)=>({
    absolutePath:resolve(root,path),version:s.version??'v2'
  })}},writer:{accessFor:async()=>s.denied?'denied':'allowed',async replace(_,path,bytes,{beforeWrite,expectedVersion}){
    assert.equal(expectedVersion,'v2');
    const target=resolve(root,path);
    await s.interrupt?.(target);
    await beforeWrite(target);
    writes.push(path);
    await fs.writeFile(target,bytes);
    return {absolutePath:target,version:'v3'};
  }}};
  const task={id:'op',files:[]},report={status:'stopped',targets:[]};
  for(const [i,status] of states.entries()){
    const file={fileId:String(i),path:join(root,'目标'+i+'.docx')};
    task.files.push(file);
    const folder=await fs.mkdtemp(join(await recoveryRoot(dataRoot,file),'sync-'));
    const backup=join(folder,'original.docx.bak');
    await fs.writeFile(backup,'before'+i);
    await fs.writeFile(file.path,'after'+i);
    report.targets.push({...file,status,original:{path:backup,sha256:digest('before'+i)},
      diskHash:status==='saved'?digest('after'+i):undefined,version:status==='saved'?'v2':undefined});
  }
  const start=()=>workspaceRecovery(s,atomic,scope,()=>!s.expired,signal.signal);
  const get=()=>fs.readFile(task.files[0].path,'utf8');
  const state=await start();
  return {root,dataRoot,scope,s,task,report,views,signal,writes,start,state,get};
}

test('restore is scoped to literal user instructions only, including the active editor suffix',()=>{
  for(const text of ['撤销上次同步','恢复到上次同步前','请处理上次未完成的同步','撤回上次同步\n\n> 编辑目标：/a/m.docx'])
    assert.deepEqual(refreshIntent(text),{recover:true});
  for(const text of ['如何撤销上次同步？','不要撤回上次同步','不要处理上次未完成的同步','“撤销上次同步”','撤销上次同步\n同时清空其他文件'])
    assert(!refreshIntent(text)?.recover);
});

test('after reopening, offer a choice before restoring verified originals only',async t=>{
  const l=await lab(t);
  await l.state.checkpoint(l.task,l.report);
  const next=await l.start();
  const q=await next.resolvePrior();
  assert.equal(q.status,'choose');
  assert.match(q.summary,/保存结果待核对/);
  assert(!q.summary.includes(l.dataRoot));
  assert.deepEqual(l.writes,[]);
  assert.equal((await next.resolvePrior(async()=>null)).status,'stopped');
  assert.deepEqual(l.writes,[]);
  const result=await next.resolvePrior(async()=>0);
  assert.equal(result.status,'restored');
  assert.deepEqual(l.writes,['目标0.docx']);
  assert.equal(await l.get(),'before0');
  assert.equal(await fs.readFile(l.task.files[1].path,'utf8'),'after1');
  assert.equal((await (await l.start()).resolvePrior(async()=>0,true)).status,'stopped');
  assert.equal(l.writes.length,1);
});

for(const change of ['disk','permission','dirty','other-window','version','backup','during-lock','linked-target','ambiguous-view']){
  test('restore stops on '+change+' without overwriting a later edit',async t=>{
    const l=await lab(t);
    await l.state.checkpoint(l.task,l.report);
    const path=l.task.files[0].path,backup=l.report.targets[0].original.path;
    if(change==='disk')await fs.writeFile(path,'hand-edited');
    if(change==='backup')await fs.writeFile(backup,'changed-backup');
    if(change==='permission')l.s.denied=true;
    if(change==='version')l.s.version='same bytes, new version';
    if(change==='linked-target')await fs.link(path,join(l.root,'alias'));
    if(change==='during-lock')l.s.interrupt=p=>fs.writeFile(p,'hand-edited');
    if(['dirty','other-window','ambiguous-view'].includes(change)){
      const view={realPath:path,writer:true,unsaved:change==='dirty',
        scope:change==='other-window'?{sessionId:'other'}:l.scope};
      l.views.set('v',view);
      if(change==='ambiguous-view')l.views.set('v2',{...view});
    }
    const result=await l.state.resolvePrior(async()=>0);
    assert.equal(result.status,'stopped');
    assert.deepEqual(l.writes,[]);
    assert.equal(await l.get(),['disk','during-lock'].includes(change)?'hand-edited':'after0');
  });
}

test('a compromised second backup blocks recovery before the first replacement',async t=>{
  const l=await lab(t,['saved','saved']);
  await l.state.checkpoint(l.task,l.report);
  await fs.writeFile(l.report.targets[1].original.path,'tamper');
  const result=await l.state.resolvePrior(async()=>0);
  assert.equal(result.status,'stopped');
  assert.deepEqual(l.writes,[]);
});

test('a new file is never reset to its initial blank template and keeping a partial batch writes nothing',async t=>{
  const l=await lab(t,['saved','saved']);
  l.task.files[1].createdInBatch=true;
  await l.state.checkpoint(l.task,l.report);
  const result=await l.state.resolvePrior(async(q,options)=>{
    assert(!options[0].description.includes('目标1'));
    return 1;
  });
  assert.equal(result.status,'stopped');
  assert(!l.state.pending());
  assert.deepEqual(l.writes,[]);
});

for (const [phase,message] of [['pending','尚未写入正文'],['save-uncertain','保存结果待核对'],['saved','已保存']]) {
  test('partial recovery names the new file and its actual content state: '+phase,async t=>{
    const l=await lab(t,['saved',phase]);
    l.task.files[1].createdInBatch=true;
    await l.state.checkpoint(l.task,l.report);
    const question=await l.state.resolvePrior();
    assert(question.summary.includes('已新建，'+message));
    const result=await (await l.start()).resolvePrior(async()=>0,true);
    assert.equal(result.partial,true);
    assert.deepEqual(result.restored,['目标0.docx']);
    assert.deepEqual(result.kept,[{path:'目标1.docx',status:phase,created:true}]);
    assert(result.summary.includes('以下文件没有回退'));
    assert(result.summary.includes('已新建，'+message));
    assert(!result.summary.includes(l.dataRoot));
    assert.deepEqual(l.writes,['目标0.docx']);
  });
}

test('partial recovery after a lost restore receipt still reports an unresolved document',async t=>{
  const l=await lab(t,['saved','save-uncertain']);
  l.task.files[1].createdInBatch=true;
  await l.state.checkpoint(l.task,l.report);
  const orig=l.s.writer.replace;
  l.s.writer.replace=async(...args)=>{await orig(...args);throw Error('lost result')};
  assert.equal((await l.state.resolvePrior(async()=>0)).status,'stopped');
  const resumed=await (await l.start()).resolvePrior(async()=>assert.fail('must not replay'));
  assert.equal(resumed.partial,true);
  assert.match(resumed.summary,/已新建，保存结果待核对 · 目标1.docx/);
  assert.deepEqual(l.writes,['目标0.docx']);
});

test('a new manual sync cannot race an older decision or inherit its original grant',async t=>{
  const l=await lab(t);
  await l.state.checkpoint(l.task,l.report);
  const late=await l.start();
  await l.state.resolvePrior(async()=>1);
  await assert.rejects(late.resolvePrior(async()=>0),/CONCURRENT_SYNC/);
  assert.deepEqual(l.writes,[]);
  const reopened=await l.start();
  await reopened.checkpoint({...l.task,id:'op2'},l.report);
  l.s.expired=true;
  await assert.rejects(reopened.resolvePrior(async()=>0),/SYNC_TURN_EXPIRED/);
  assert.deepEqual(l.writes,[]);
});

test('a stopped recovery reconciles a prior disk write and never replays it',async t=>{
  const l=await lab(t,['saved','saved']);
  await l.state.checkpoint(l.task,l.report);
  const orig=l.s.writer.replace;
  l.s.writer.replace=async(...args)=>{
    const result=await orig(...args);
    if(l.writes.length===1)throw Error('lost result');
    return result;
  };
  assert.equal((await l.state.resolvePrior(async()=>0)).status,'stopped');
  assert.equal(await l.get(),'before0');
  const resumed=await (await l.start()).resolvePrior(async()=>0);
  assert.equal(resumed.status,'restored');
  assert.equal(resumed.partial,false);
  assert.deepEqual(resumed.restored,['目标0.docx','目标1.docx']);
  assert.deepEqual(l.writes,['目标0.docx','目标1.docx']);
});

test('successful sync does not force a recovery choice on a normal subsequent refresh',async t=>{
  const l=await lab(t,['saved']);
  await l.state.checkpoint(l.task,{...l.report,status:'saved'});
  assert.equal(await l.state.resolvePrior(async()=>assert.fail('unexpected choice')),undefined);
  l.signal.abort(Error('cancelled'));
  await assert.rejects(l.state.resolvePrior(async()=>0,true),/cancelled/);
  assert.deepEqual(l.writes,[]);
});
