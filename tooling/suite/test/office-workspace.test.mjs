import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {officeWorkspace} from '../../../packages/core/src/agent/office-workspace.mjs';
import {viewOperation} from '../../../adapters/native/codex/src/view-transport.mjs';
import {inspectRecords,prepareEdits,resolveFacts,verifyEdits} from '../../../packages/core/src/agent/workspace-facts.mjs';
import {inspectWorkbook} from '../../../packages/core/src/browser/sheet-agent.mjs';
import {owner,setup,code} from '../../../packages/kit-host/test/helpers.mjs';

const cell=(number,ref)=>({text:String(number),number,ref,location:{sheet:'Sales',address:ref}});
const fact=(records,method='sum')=>resolveFacts([{role:'source',fileId:'s',records}],
  [{key:'n',method,refs:records.map(r=>r.ref)}]);
const ref=(method,...values)=>fact(values.map((n,i)=>cell(n,'B'+(i+1))),method).get('n').value;

test('Excel decimal inputs use raw values, preserve zero and handle exponents',()=>{
  assert.equal(ref('sum',0.1,0.2,0),'0.3');
  assert.equal(ref('difference',0.1,0.2),'-0.1');
  assert.equal(ref('sum',1e-7,0.01),'0.0100001');
  assert.equal(ref('min',0,-2),'-2');
  assert.equal(ref('max',0,-2),'0');
  assert.equal(fact([{...cell(1250.5,'B2'),text:'$1,251'}]).get('n').value,'1250.5');
});

test('reject missing, repeated, text, uncalculated, errored and disagreeing sources',()=>{
  assert.throws(()=>fact([cell(1,'A1'),cell(1,'A1')]),/DUPLICATE/);
  assert.throws(()=>fact([{text:'12',ref:'r'}]),/NUMERIC/);
  for (const item of [{pending:true},{error:true},{text:'#REF!'},{text:''}])
    assert.throws(()=>fact([{...cell(0,'B2'),...item}]),/SOURCE_NOT_READY/);
  assert.throws(()=>fact([cell(2,'C1'),cell(3,'D1')],'value'),e=>e.conflicts[1].location.address==='D1');
  assert.throws(()=>resolveFacts([{role:'target',records:[cell(1,'A1')]}],[{key:'x',method:'value',refs:['A1']}]),/UNKNOWN_SOURCE/);
});

test('explicit Excel areas retain offsets and never inspect other sheets',()=>{
  const api={workbook:{getWorksheets:()=>[{name:'Skip',getUsedRange(){assert.fail()}},
    {id:'b',name:'Budget',rowCount:5000,columnCount:50,getRange:spec=>({...spec,
      getData:()=>[[{text:'9.50',value:{value:9.5}},{text:'',formula:'SUM(A1)'}]]})}]}};
  const read=range=>inspectWorkbook(api,{workspace:true,area:{sheet:'Budget',range}});
  const {records}=inspectRecords('sheet',read('AA3000:AB3000'));
  assert.equal(records[0].label,'Budget!AA3000');
  assert.equal(records[0].number,9.5);
  assert.equal(records[1].pending,true);
  for (const range of ['A1:F5000','XFD3','F0','A5001']) assert.throws(()=>read(range),/INVALID_WORKSPACE_RANGE/);
});

test('a clipped sheet is visible as such and formula cells cannot be overwritten',()=>{
  const range={row:1,column:2,rowCount:1,columnCount:1};
  const data={sheets:[{name:'S',rowCount:20,columnCount:4,cells:{
    used:{...range,rowCount:2},range,rows:[[{text:'12',formula:'A1+1'}]]}}]};
  const {records,clipped}=inspectRecords('sheet',data);
  assert.ok(clipped);
  const file={data,records,role:'target',writable:true,suite:'sheet'};
  records[0].ref='at';
  const edit=(text,facts=fact([cell(1,'a')]))=>prepareEdits(file,[{at:'at',text}],facts);
  assert.throws(()=>edit('{{n}}'),/PROTECTED/);
  delete records[0].formula;
  assert.throws(()=>edit('={{n}}'),/UNSAFE/);
  assert.throws(()=>edit('999 {{n}}'),/PLACEHOLDERS/);
  assert.throws(()=>edit('{{other}}'),/UNKNOWN_FACT/);
  assert.throws(()=>edit('plain'),/MISSING_CITATION/);
  assert.equal(edit('{{n}}').ops[0].values[0][0],1);
});

test('one computed fact targets only the named paragraph and slide object',()=>{
  const facts=fact([cell(10,'a'),cell(7,'b')]);
  for (const [suite,data] of [
    ['document',{paragraphs:[{text:'unchanged'},{text:'old'}]}],
    ['presentation',{slides:[{id:'page',shapes:[{id:'title',text:'unchanged'},{id:'target',text:'old'}]}]}]
  ]) {
    const {records}=inspectRecords(suite,data);
    records.at(-1).ref='at';
    const file={suite,data,records,role:'target',writable:true};
    const {ops}=prepareEdits(file,[{at:'at',text:'Sales {{n}}'}],facts);
    assert.equal(ops[0].text,'Sales 17');
    if (suite==='presentation') assert.equal(ops[0].shapeId,'target');
    else assert.equal(ops[0].paragraph,1);
    assert.throws(()=>verifyEdits(file,file,ops),/MISMATCH/);
    const after=structuredClone(data);
    const items=suite==='document'?after.paragraphs:after.slides[0].shapes;
    items[1].text=ops[0].text;
    const verify=()=>verifyEdits(file,{data:after,...inspectRecords(suite,after)},ops);
    verify();
    items[0].text='manual';
    assert.throws(verify,/MISMATCH/);
  }
});

async function fixture(t) {
  const base=await fs.realpath(await fs.mkdtemp(path.join(os.tmpdir(),'office-workspace-unit-')));
  t.after(()=>fs.rm(base,{recursive:true,force:true}));
  const views=[];
  const commands=[];
  const files=[];
  for (const id of ['source','target','another']) {
    const folder=path.join(base,id);
    await fs.mkdir(folder);
    const file=path.join(folder,'same.docx');
    await fs.writeFile(file,'disk-'+id);
    const view={writer:true,nextSeq:0,accepted:0,unsaved:false};
    const s={id,file,name:path.basename(file),writable:true,suite:'document',revision:0,
      data:{paragraphs:[{text:'live-'+id}],tables:[]},view,docs:{
        views:new Map([[id,view]]),view:()=>view,whenIdle:async()=>{},checkDisk:async()=>({version:'v1'})
      }};
    views.push(s);
    files.push({viewId:id,role:id==='source'?'source':'target'});
  }
  const get=id=>views.find(s=>s.id===id);
  const engine={get,views:()=>views,checked:async p=>fs.realpath(p),command:async(id,op,args)=>{
    const s=get(id);
    commands.push([id,op]);
    if (op==='read') return {revision:s.revision,data:structuredClone(s.data)};
    if (op==='edit') {
      assert.equal(args.guard.revision,s.revision);
      assert.match(args.readToken,/^d[0-9a-f]+$/);
      s.data.paragraphs[0].text=args.ops[0].text;
      s.revision++;
      s.view.accepted++;
      s.view.nextSeq++;
      s.view.unsaved=true;
      s.afterEdit?.();
    }
    if (op==='save') {
      assert.equal(s.workspaceSave.permit,args.guard.permit);
      await s.workspaceSave.check();
      await fs.writeFile(s.file,s.data.paragraphs[0].text);
      s.view.unsaved=false;
      return {saved:s.file};
    }
  }};
  const execute=officeWorkspace(engine,id=>get(id)?.owner??'chat',s=>s.file);
  const run=(args,thread='chat')=>execute(args,thread,engine.signal);
  const select=()=>run({action:'select',files});
  async function planned() {
    const {workspaceId,files:manifest}=await select();
    const request=(action,args={})=>run({action,workspaceId,...args});
    const {hits}=await request('search');
    const {planId}=await request('plan',{facts:[{key:'quote',method:'value',refs:[hits[0].ref]}],
      targets:manifest.slice(1).map(({fileId},i)=>({fileId,edits:[{at:hits[i+1].ref,text:'{{quote}}'}]}))});
    return {request,manifest,apply:()=>request('apply',{planId,confirmed:true})};
  }
  return {engine,views,files,commands,select,planned,run};
}

test('same basename is allowed, snapshot refs bind exact locations, backups survive close',async t=>{
  const {planned,views,run}=await fixture(t);
  const {manifest,request,apply}=await planned();
  assert.equal(new Set(manifest.map(f=>f.fileId)).size,3);
  assert.equal(manifest[0].permissions.write,false);
  assert.equal((await request('search',{query:'source'})).total,1);
  const report=await apply();
  assert.equal(report.completed.length,2);
  assert.equal(await fs.readFile(report.targets[0].original.path,'utf8'),'disk-target');
  assert.equal(await fs.readFile(views[1].file,'utf8'),'live-source');
  assert.equal(await fs.readFile(views[0].file,'utf8'),'disk-source');
  await assert.rejects(apply(),/TASK_FINISHED/);
  await request('close');
  assert(!views[0].workspace);
  await assert.rejects(run({action:'status'}),/NOT_IN_THIS_CHAT/);
});

test('duplicate views, aliases and cross-thread selection fail closed without retaining locks',async t=>{
  const {select,run,files,views}=await fixture(t);
  await assert.rejects(run({action:'select',files:[files[0],files[0]]}),/DUPLICATE/);
  views[1].owner='other';
  await assert.rejects(select(),/VIEW_NOT/);
  views[1].owner='chat';
  views[1].file=views[0].file;
  await assert.rejects(select(),/DUPLICATE_OPEN/);
  assert(!views.some(s=>s.workspace));
});

test('read-only target and multiple hard links are rejected',async t=>{
  const {select,views}=await fixture(t);
  views[1].writable=false;
  await assert.rejects(select(),/TARGET_NOT_WRITABLE/);
  views[1].writable=true;
  await fs.link(views[1].file,views[1].file+'.alias');
  await assert.rejects(select(),/UNSAFE/);
});

for (const mode of ['source','target','disk','permission']) test('preflight rejects drift in '+mode+' before any write',async t=>{
  const {planned,views,commands}=await fixture(t);
  const {apply}=await planned();
  if (mode==='source') views[0].data.paragraphs[0].text='changed';
  if (mode==='target') views[2].revision++;
  if (mode==='disk') await fs.writeFile(views[2].file,'external');
  if (mode==='permission') views[2].view.writer=false;
  const report=await apply();
  assert.equal(report.unfinished.length,2);
  assert.match(report.error,/CHANGED|NOT_WRITABLE/);
  assert(commands.every(([,op])=>op==='read'));
});

test('source changed during target edit stops save and later destinations',async t=>{
  const {planned,views,commands}=await fixture(t);
  const {apply}=await planned();
  views[1].afterEdit=()=>{views[0].revision++};
  const report=await apply();
  assert.match(report.error,/SOURCE_CHANGED/);
  assert.equal(report.targets[0].status,'not-saved');
  assert.equal(report.targets[1].status,'pending');
  assert.equal(await fs.readFile(views[1].file,'utf8'),'disk-target');
  assert.equal(commands.filter(([,op])=>op==='save').length,0);
});

test('private view save requires a single-use grant and refuses automatic save after failure',async()=>{
  const view={accepted:1,nextSeq:1};
  const s={workspace:{},file:'demo.docx',writable:true,docs:{view:()=>view,checkDisk:async()=>{},save:async()=>assert.fail()}};
  const save=data=>viewOperation(s,'save',data,{checked:async()=>{}});
  await assert.rejects(save({}),/PLAN_REQUIRED/);
  s.workspaceSave={permit:'x',accepted:0,sequence:0,check:async()=>{}};
  await assert.rejects(save({permit:'x'}),/LIVE_VERSION_CHANGED/);
  await assert.rejects(save({permit:'x'}),/PLAN_REQUIRED/);
  delete s.workspace;
  s.workspaceDraft=true;
  await assert.rejects(save({automatic:true}),/REVIEW_UNSAVED/);
});

test('Kit rejects a change admitted while the save permission was pending',async t=>{
  const {docs,scope,commands}=setup(t);
  const peer=owner();
  const {id}=await docs.open(scope,'deck.pptx',peer);
  docs.writeAccess=async()=>{
    await docs.change(id,peer,{seq:0,format:'mop-v1',body:'user-edit'});
    return 'allowed';
  };
  await assert.rejects(docs.save(id,peer,{expectedSequence:0}),code('source-changed'));
  assert(!commands().some(c=>c.op==='save'));
  await docs.close(id,peer,{autosave:false});
});

test('a bounded Excel aggregate returns one verifiable range and refuses a partial area',()=>{
  const f={fileId:'s',role:'source',area:{sheet:'Sales',range:'B2:B3'},records:[cell(0.1,'B2'),cell(0.2,'B3')]};
  const resolve=()=>resolveFacts([f],[{key:'net',areaFileId:'s',method:'sum'}]).get('net');
  assert.equal(resolve().value,'0.3');
  assert.equal(resolve().inputs[0].location.range,'B2:B3');
  f.records.pop();
  assert.throws(resolve,/INCOMPLETE_RANGE/);
  assert.equal(fact([{...cell(12.55,'B2'),text:'13'}],'value').get('n').value,'12.55');
});

test('paraphrases bind to selected evidence, with no free numeric literals',()=>{
  const facts=fact([cell(14,'a')]);
  const file={role:'target',writable:true,suite:'document',records:[],data:{paragraphs:[{text:'start'}]}};
  const plan=(text,key)=>prepareEdits(file,[{at:'append',text,cite:[key]}],facts);
  assert.deepEqual(plan('Sales increased','n').preview[0].keys,['n']);
  assert.throws(()=>plan('Sales increased','unknown'),/UNKNOWN_FACT/);
  assert.throws(()=>plan('Sales increased 15','n'),/PLACEHOLDER/);
});

test('search detects editor changes and never returns a stale citation as current',async t=>{
  const {planned,views}=await fixture(t);
  const {request}=await planned();
  views[0].revision++;
  await assert.rejects(request('search'),/SOURCE_CHANGED/);
});

test('all backups must succeed before the first edit, even on a later disk failure',async t=>{
  const {engine,commands,views,planned}=await fixture(t);
  engine.recoveryRoot=async f=>{
    if(f.path===views[2].file)throw Error('SECOND_BACKUP_FULL');
    return path.dirname(f.path);
  };
  const {apply}=await planned();
  const result=await apply();
  assert.equal(result.status,'stopped');
  assert.equal(result.error,'SECOND_BACKUP_FULL');
  assert.ok(!commands.some(([,op])=>op==='edit'||op==='save'));
  assert.equal(await fs.readFile(views[1].file,'utf8'),'disk-target');
});

for(const mode of ['cancel','save-failure','lost-receipt','later-edit','changed-source']){
  test('a multi-target write preserves a precise partial result on '+mode,async t=>{
    const {engine,commands,views,planned}=await fixture(t);
    const ctl=new AbortController();
    engine.signal=ctl.signal;
    const saved=[];
    engine.checkpoint=async(_,r)=>saved.push(structuredClone(r));
    const original=engine.command;
    engine.command=async(id,op,...rest)=>{
      if(id==='another' && op==='save' && mode==='save-failure')throw Error('FAILED_SECOND_SAVE');
      const value=await original(id,op,...rest);
      if(id==='another' && op==='save' && mode==='lost-receipt')throw Error('RCP_LOST');
      if(id==='another' && op==='edit'){
        if(mode==='later-edit')await fs.writeFile(views[1].file,'newer-manual');
        if(mode==='changed-source')await fs.writeFile(views[0].file,'source-edited');
        if(mode==='cancel')ctl.abort(Error('CANCELLED'));
      }
      return value;
    };
    const {apply,request}=await planned();
    const result=await apply();
    assert.equal(result.status,'stopped');
    assert.equal(result.completed.length,1);
    assert.equal(result.unfinished.length,1);
    assert.equal(result.targets[0].status,'saved');
    assert.equal(result.targets[1].status,['save-failure','lost-receipt'].includes(mode)?'save-uncertain':'not-saved');
    assert.ok(saved[0].targets.every(row=>row.original?.sha256));
    assert.equal(saved.at(-1).status,'stopped');
    assert.equal(await fs.readFile(views[1].file,'utf8'),mode==='later-edit'?'newer-manual':'live-source');
    assert.equal(await fs.readFile(views[2].file,'utf8'),mode==='lost-receipt'?'live-source':'disk-another');
    assert.equal(await fs.readFile(result.targets[0].original.path,'utf8'),'disk-target');
    assert.equal(await fs.readFile(result.targets[1].original.path,'utf8'),'disk-another');
    assert.equal(commands.filter(([id,op])=>id==='another' && op==='save').length,mode==='lost-receipt'?1:0);
    assert(!commands.some(([id,op])=>id==='source' && op!=='read'));
    await request('close');
    assert(views.every(v=>!v.workspace && !v.workspaceSave));
  });
}
