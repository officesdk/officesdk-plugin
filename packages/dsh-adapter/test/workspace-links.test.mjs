import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,readFile,readdir,realpath,stat,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {digest,pick,resolveNames,workspaceLinks} from '../src/host/workspace-links.mjs';
import {askChoice,registerOfficeWorkspace} from '../src/tools/office-workspace.mjs';
import {refreshIntent,workspaceTurn,initialSync,syncMode} from '../src/tools/workspace-turn.mjs';
import {generationQA} from '../src/qa/generation.mjs';
import {directSync} from '../src/client/workspace-approval.mjs';
import {syncWorkspace} from '../src/host/workspace-sync.mjs';
import {resolveFacts,prepareEdits} from '../../core/src/agent/workspace-facts.mjs';

const msg='帮我把门店周报做完。用营业明细.xlsx 算出这周一共卖了多少钱，把总额和晨会行动.docx 里的安排填到周会看板.pptx 里，再整理一份周会纪要.docx。看板和纪要都帮我保存好。';
const files={workbook:'营业明细.xlsx',notes:'晨会行动.docx',presentation:'周会看板.pptx',newDocument:'周会纪要.docx'};
const args=initialSync(msg,files);

test('only a fresh short user request can replay a link, including the editor suffix',async()=>{
  for(const t of ['同步更新一下','请帮我同步一下！','把「采购」同步更新一下','同步更新一下「采购」'])assert(refreshIntent(t));
  assert.equal(refreshIntent('同步更新一下\n\n> 编辑目标：/root/a.docx').active,'/root/a.docx');
  for(const t of ['别同步更新一下','如何同步更新一下？','同步更新一下？','同步更新一下，只预览','“同步更新一下”',
    '同步更新一下\n\n> 编辑目标：a.docx\n先别写入','同步更新一下「甲」「乙」'])assert(!refreshIntent(t));
  assert.equal(syncMode(msg,args),'user_request');
  assert.equal(initialSync(msg,{...files,unit:'元'}).unit,'');
  assert.equal(initialSync(msg+'单位用元',{...files,unit:'元'}).unit,'元');
  assert.throws(()=>syncMode(msg,{...args,oldTotalText:'随意'}),/MISMATCH/);
  assert.throws(()=>syncMode(msg+'不要写入',args),/PREVIEW_ONLY/);
  let tool,called=0,live;
  const hooks={},ctx={on:(name,f)=>hooks[name]=f,tools:{register:t=>{tool=t}}};
  const agent={session:{id:'s',header:{}}};
  const turn=workspaceTurn(ctx);
  registerOfficeWorkspace(ctx,{officeWorkspace:async(s,a,signal,current,options)=>{
    assert.deepEqual(a,{action:'refresh'});
    assert.equal(options.refresh.selector,undefined);
    live=current;called++;return {status:'unchanged'};
  }},turn);
  const call=()=>tool.execute({action:'refresh',folder:'invented',presentation:'wrong.pptx'},{agent});
  await assert.rejects(call(),/REQUEST_REQUIRED/);
  const claim=(kind,text)=>hooks['agent/inbox/claimed']({agent,message:{source:{kind},content:[{type:'text',text}]}});
  claim('tool','同步更新一下');await assert.rejects(call(),/REQUEST_REQUIRED/);
  claim('user','同步更新一下');await call();assert(live());
  await assert.rejects(call(),/ALREADY_ATTEMPTED/);
  hooks['agent/status']({agent,status:'idle'});assert(!live());
  await assert.rejects(call(),/REQUEST_REQUIRED/);assert.equal(called,1);
});

test('native choices map only an explicit single answer, paging, skipped and free text are safe',async()=>{
  const opts=['甲','乙','丙','丁'].map(label=>({label,description:'具体路径'}));
  async function ask(answers){
    const ask=async({questions:[q]})=>{
      assert(q.options.length<=4);
      return {answers:[{id:q.id,...answers.shift()}]};
    };
    return askChoice({get:()=>({ask})},{},()=>true,'选择文件',opts);
  }
  assert.equal(await ask([{selected:['查看下一组']},{selected:['丁']}]),3);
  for(const a of [{},{selected:[]},{selected:['甲','乙']},{selected:['丁']},{selected:['甲'],custom:'甲'}])
    assert.equal(await ask([a]),null);
  assert.equal((await pick(opts,x=>x,'选择文件')).status,'choose');
  assert.equal((await pick(opts,x=>x,'选择文件',()=>null)).status,'stopped');
});

test('native name search never guesses across folders or on incomplete results',async()=>{
  const scope={workspaceRoot:'/project',roots:[{host:{kind:'local'},rootDir:'/project'}]};
  let truncated=false;
  const service={ctx:{workspaceFiles:{async search(s,loc,{query,includeHidden}){
    assert.equal(s,scope);assert.equal(loc.path,'/project');assert(!includeHidden);
    return {truncated,matches:['甲','乙','..'].map(folder=>({path:folder+'/'+query,type:'file'}))};
  }}}};
  const answer=fn=>resolveNames(service,scope,args,null,fn);
  const choice=await answer((q,options)=>{
    assert.equal(options.length,2);assert.match(options[1].description,/读取.*更新.*新建/);return options.findIndex(o=>o.label==='乙');
  });
  for(const [key,path] of Object.entries(files))assert.equal(choice.item[key],'乙/'+path);
  assert.equal((await answer(()=>null)).status,'stopped');
  truncated=true;assert.equal((await answer(()=>0)).status,'stopped');
});

test('reopen private links by workspace and session, reject stale or incomplete commits',async()=>{
  const root=await realpath(await mkdtemp(join(tmpdir(),'office-links-')));
  const dataRoot=join(root,'settings'),scope={workspaceRoot:root};
  const atomic={withFileLock:(_f,fn)=>fn(),writeFileAtomic:writeFile};
  const open=(sid,id='a')=>workspaceLinks({dataRoot,ctx:{get:()=>({list:()=>[{id,sessionIds:[sid]}]})}},atomic,scope,sid);
  function entry(folder){
    const r=Object.fromEntries(Object.entries(files).map(([k,p])=>[k,folder+'/'+p]));
    const output=[r.presentation,r.newDocument].map(p=>({status:'saved',path:join(root,p),diskHash:digest(p)}));
    return [{...r,layout:digest('成本'),bindings:[digest('100 元'),digest('下周交付')]},output,()=>true];
  }
  const first=await open('s1'),stale=await open('s1');
  await first.save(...entry('甲'));
  await assert.rejects(stale.save(...entry('甲')),/CHANGED/);
  const later=await open('s2');
  await assert.rejects(later.save(entry('乙')[0],[],()=>true),/NOT_VERIFIED/);
  await assert.rejects(later.save(...entry('乙').slice(0,2),()=>false),/CHANGED/);
  await later.save(...entry('乙'));
  const fresh=await open('s3');
  assert.equal((await fresh.select({})).status,'choose');
  assert.equal((await fresh.select({},()=>null)).status,'stopped');
  assert.equal((await fresh.select({},()=>1)).item.workbook,'甲/营业明细.xlsx');
  assert.equal((await fresh.select({selector:'乙'})).item.workbook,'乙/营业明细.xlsx');
  assert.equal((await fresh.select({active:join(root,'甲/周会看板.pptx')})).item.workbook,'甲/营业明细.xlsx');
  assert.equal((await (await open('s2')).select({})).item.workbook,'乙/营业明细.xlsx');
  assert.equal((await (await open('s2','different')).select({})).status,'stopped');
  const folder=join(dataRoot,'office-links'),file=join(folder,(await readdir(folder))[0]);
  assert.equal((await stat(file)).mode&0o777,0o600);
  assert.doesNotMatch(await readFile(file,'utf8'),/100 元|下周交付|成本|s1"|s2"/);
});

test('only final on-disk verification of every target commits the association',async()=>{
  for(const failure of ['none','quality','hash','readback','store','stopped']){
    let commits=0,tool;
    const hooks={},ctx={on:(name,f)=>(hooks[name]??=[]).push(f),tools:{register:t=>{tool=t}}};
    const agent={session:{id:'s',header:{}}};
    const service=ctx.shimoPreview={scopeOf:async()=>({workspaceRoot:'/tmp'}),officeWorkspace:async()=>{
      const result={status:failure==='stopped'?'stopped':'saved',approval:'user_request',directlyApplied:2,
        targets:['a.pptx','b.docx'].map(path=>({path,diskHash:digest(path),status:'saved'}))};
      Object.defineProperty(result,'finishLink',{value:async()=>{commits++;if(failure==='store')throw Error('IO')}});
      return result;
    }};
    const wrap=generationQA(ctx,{generated:async file=>({passed:file==='a.pptx'||failure!=='quality',
      recheckedOnDisk:file==='a.pptx'||failure!=='readback',final:{sha256:digest(failure==='hash'?'wrong':file)}})});
    const turn=workspaceTurn(ctx);
    registerOfficeWorkspace(ctx,service,turn,wrap);
    for(const hook of hooks['agent/inbox/claimed'])hook({agent,message:{source:{kind:'user'},content:[{type:'text',text:'同步更新一下'}]}});
    const output=await tool.execute({action:'refresh'},{agent});
    assert.equal(commits,['none','store'].includes(failure)?1:0);
    assert.equal(output.association==='remembered',failure==='none');
    assert.equal(output.status,failure==='stopped'?'stopped':'saved');
  }
});

function playback(){
  const old=['100','原行动'];
  const link={...files,unit:'',slide:1,outputs:['ppt','doc'],layout:digest(JSON.stringify(['销售','B2','金额'])),bindings:old.map(digest)};
  const cells=['金额',120].map((value,i)=>({location:{sheet:'销售',address:'B'+(i+1)},label:'销售!B'+(i+1),
    text:String(value),...(i?{number:value}:{}),ref:'r'+i}));
  const rows=[
    {fileId:'a',role:'source',sheets:[{name:'销售'}],records:cells},
    {fileId:'b',role:'source',records:[{ref:'note',label:'¶1',text:'新行动'}]},
    {fileId:'c',diskHash:'ppt',role:'target',suite:'presentation',writable:true,records:old.map((text,i)=>({
      text,location:{page:1,slideId:'page',shapeId:'reopen'+i},ref:'s'+i}))},
    {fileId:'d',diskHash:'doc',role:'target',suite:'document',writable:true,records:old.map((text,i)=>({
      text,location:{paragraph:i},ref:'p'+i}))}
  ];
  rows[2].data={slides:[{id:'page',shapes:old.map((text,i)=>({id:'reopen'+i,text,canSetText:true,kind:'text'}))}]};
  rows[3].data={paragraphs:old.map(text=>({text}))};
  const calls=[],edits=[];
  const run=async p=>{
    calls.push(p.action);
    if(p.action==='select'){
      assert.deepEqual(p.files.map(x=>x.role),['source','source','target','target']);
      return {workspaceId:'w',files:rows.map(r=>({...r,records:r.records.length}))};
    }
    if(p.action==='search')return {hits:rows.find(r=>r.fileId===p.fileId).records};
    if(p.action==='plan'){
      const facts=resolveFacts(rows,p.facts);
      const targets=p.targets.map(t=>{
        const prepared=prepareEdits(rows.find(r=>r.fileId===t.fileId),t.edits,facts);
        edits.push(prepared.ops);return {edits:prepared.preview};
      });
      return {planId:'plan',targets,facts:[...facts.values()]};
    }
    if(p.action==='apply')return {status:'saved',targets:link.outputs.map(()=>({status:'saved'}))};
    assert.equal(p.action,'close');
  };
  return {rows,calls,edits,go:()=>syncWorkspace({action:'refresh'},run,()=>assert.fail('unexpected creation'),{link})};
}
test('rereads source and rebinds fresh views, replaces existing paragraphs instead of appending',async()=>{
  const {go,edits,calls}=playback();
  assert.equal((await go()).status,'saved');
  for(const ops of edits)assert.deepEqual(ops.map(o=>o.text),['120','新行动']);
  assert.deepEqual(edits[1].map(o=>o.paragraph),[0,1]);
  assert(directSync({workspaceView:'v',workspaceEdit:{revision:0,direct:true,refresh:true},ops:edits[1]},{},{state:{}},'docx'));
  assert.equal(calls.at(-1),'close');
});
test('no writes on unchanged data, manual target change, changed header or ambiguous shape',async()=>{
  const {go,rows,calls}=playback();
  Object.assign(rows[0].records[1],{number:100,text:'100'});rows[1].records[0].text='原行动';
  assert.equal((await go()).status,'unchanged');assert(!calls.includes('apply'));
  for(const modify of [r=>r[3].diskHash='manual',r=>r[0].records[0].text='支出',
    r=>r[2].records.push(r[2].records[0]),r=>r[3].records[1].text='手改']){
    const play=playback();modify(play.rows);
    await assert.rejects(play.go(),/SYNC_.*CHANGED/);
    assert(!play.calls.includes('apply'));assert.equal(play.calls.at(-1),'close');
  }
});
test('first-turn duplicate file resolution is native on Flash too, never falling back to unrelated tools',async()=>{
  let tool,release=0,allowed;
  const hooks={},ctx={on:(name,f)=>hooks[name]=f,tools:{register:t=>{tool=t}}};
  const agent={session:{id:'s',header:{}},model:{current:()=>({provider:'deepseek-account'})},
    ctx:{tools:{restrict:({allow})=>{allowed=allow;return ()=>{release++}}}}};
  const turn=workspaceTurn(ctx);
  registerOfficeWorkspace(ctx,{officeWorkspace:async(s,a,signal,current,opts)=>{
    assert(current());assert.equal(typeof opts.choose,'function');assert.equal(a.oldNoteText,'待同步');
    return {status:'stopped'};
  }},turn);
  const claim=text=>hooks['agent/inbox/claimed']({agent,message:{source:{kind:'user'},content:[{type:'text',text}]}});
  claim(msg);assert.deepEqual(allowed,['skill','office_workspace']);
  await assert.rejects(tool.execute({action:'select',files:[]},{agent}),/USE_SYNC/);
  await assert.rejects(tool.execute({action:'sync',...files,unit:'USD'},{agent}),/MISMATCH/);
  assert.equal((await tool.execute({action:'sync',...files,unit:'元'},{agent})).status,'stopped');
  await assert.rejects(tool.execute({action:'sync',...files},{agent}),/ALREADY_ATTEMPTED/);
  claim(msg+'请先让我确认。');assert.equal(release,1);assert(!turn(agent));
  claim('只预览。'+msg);assert(!turn(agent));
});
