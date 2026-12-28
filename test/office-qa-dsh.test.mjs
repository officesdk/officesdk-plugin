import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {tmpdir} from 'node:os';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {readFile,writeFile,copyFile,realpath,mkdtemp,rm,stat,symlink,readdir} from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {createQA,inspect} from '../packages/dsh-adapter/src/qa/audit.mjs';
import {focusQA} from '../packages/dsh-adapter/src/qa/focus.mjs';
import {project,forModel,summary} from '../packages/dsh-adapter/src/qa/report.mjs';

const digest=data=>createHash('sha256').update(data).digest('hex');
const script=fileURLToPath(new URL('../packages/office-qa/scripts/office_qa.py',import.meta.url));
function host(root) {
  const ctx={views:new Map(),allowed:true,choice:'确认另存副本',questions:[],writes:[]};
  const scopeOf=async sessionId=>({sessionId,workspaceRoot:root,roots:[{host:{kind:'local'},rootDir:root}]});
  const source={
    async stat(scope,path) {
      const absolutePath=await realpath(resolve(scope.workspaceRoot,path));
      const s=await stat(absolutePath);
      return {absolutePath,bytes:s.size,version:String(s.mtimeMs)};
    },
    async readBytes(scope,path,options){
      assert.deepEqual(options,{});
      const info=await this.stat(scope,path);
      return {...info,data:await readFile(info.absolutePath)};
    }
  };
  ctx.shimoPreview={scopeOf,suite:{source},kitDocs:{views:ctx.views},writer:{
    accessFor:async()=>ctx.allowed?'allowed':'denied',
    async create(_,dest,data){await writeFile(dest,data,{flag:'wx'});ctx.writes.push(dest);},
    async replace(scope,path,data,{expectedVersion,beforeWrite}){
      const dest=resolve(root,path);
      assert.equal((await source.stat(scope,path)).version,expectedVersion);
      await ctx.interrupt?.();
      await beforeWrite(dest);
      await writeFile(dest+'.tmp',data,{flag:'wx'});
      await (await import('node:fs/promises')).rename(dest+'.tmp',dest);
      ctx.writes.push(dest);return source.stat(scope,path);
    }
  }};
  ctx.get=k=>k==='userQuestions'?{async ask({questions}){
    ctx.questions.push(questions);
    if(ctx.beforeConfirm)await ctx.beforeConfirm();
    return {answers:[{id:'repair',selected:[ctx.choice]}]};
  }}:undefined;
  ctx.exec={agent:{session:{id:'test',header:{}}},signal:new AbortController().signal};
  return ctx;
}
async function setup(t,kind) {
  const root=await realpath(await mkdtemp(join(tmpdir(),'dsh-qa-test-')));
  t.after(()=>rm(root,{recursive:true,force:true}));
  const path='交付文件.'+kind;
  const target=join(root,path);
  await copyFile(new URL('./office-qa/fixtures/issues.'+kind,import.meta.url),target);
  const ctx=host(root);
  return {ctx,root,path,target,exec:ctx.exec};
}
test('Local Qwen QA tool visibility is per turn, per model and per agent',()=>{
  const events={};const permissions=[];
  const ctx={on:(k,cb)=>{events[k]=cb;},effect:cb=>cb()};
  const agent={ctx:{tools:{restrict({allow}){permissions.push(allow);return ()=>permissions.pop();}}},
    model:{current:()=>({provider:'office-mlx'})},session:{id:'l',header:{}}};
  const instruction=focusQA(ctx,'# Office QA\n当前的技能正文');
  const claim=text=>events['agent/inbox/claimed']({agent,message:{source:{kind:'user'},content:[{type:'text',text}]}});
  claim('用 Office QA 检测，只读，等我授权');assert.deepEqual(permissions[0],['office_qa_check']);
  assert.match(instruction(agent),/当前的技能正文/);
  events['agent/status']({agent,status:'idle'});assert.equal(permissions.length,0);
  claim('同意修复并打开，不要修改原件');assert.ok(permissions[0].includes('office_qa_repair'));assert.ok(permissions[0].includes('office_qa_open'));
  assert.match(instruction(agent),/office_qa_repair/);
  claim('只读打开修复版');assert.deepEqual(permissions[0],['office_qa_check','office_qa_open']);
  claim('只检查是否能修复 R1');assert.deepEqual(permissions[0],['office_qa_check']);
  events['agent/status']({agent,status:'idle'});claim('帮我写报告');assert.equal(permissions.length,0);
  claim('给 OfficeQA/周报.pptx 加一页内容');assert.equal(permissions.length,0);
  agent.model.current=()=>({provider:'someone-else'});claim('Office QA 质检');assert.equal(permissions.length,0);
});
test('Refuse missing approval, stale sources, collisions, IM, dirty editors, unsafe paths and unrelated sessions',async t=>{
  const {ctx,root,path,target,exec}=await setup(t,'docx');
  const qa=createQA(ctx,async src=>({report:{sha256:src.sha256,summary:{repairable:1},render:{status:'rendered'},
    findings:[{id:'word.fixedRow-1',repair:'row-minimum',location:{table:1,row:2},evidence:{heightPt:6}}]}}));
  await assert.rejects(qa.repair({path,ids:['R1']},exec));
  await assert.rejects(qa.check({path:'../test.docx'},exec));
  const link='link.docx';await symlink(target,join(root,link));await assert.rejects(qa.check({path:link},exec));
  await assert.rejects(qa.check({path},{...exec,agent:{session:{id:'im-test'}}}));
  ctx.views.set('x',{realPath:target,unsaved:true});await assert.rejects(qa.check({path},exec));
  ctx.views.clear();await qa.check({path,render:true},exec);
  const apply=()=>qa.repair({path,ids:['R1']},exec);
  await assert.rejects(qa.repair({path,ids:['R1']},{...exec,agent:{session:{id:'other'}}}));
  await assert.rejects(qa.repair({path,ids:['R1','word.fixedRow-1']},exec));
  ctx.allowed=false;await assert.rejects(apply());ctx.allowed=true;assert.equal(ctx.questions.length,0);
  ctx.choice='不修改';assert.equal((await apply()).status,'cancelled');
  ctx.choice='确认另存副本';ctx.beforeConfirm=()=>writeFile(target,'new revision');
  await assert.rejects(apply(),/变化/);assert.equal(ctx.writes.length,0);
  await qa.check({path,render:true},exec);
  await writeFile(join(root,'交付文件-修复版.docx'),'preserve');await assert.rejects(apply(),/已存在/);
  assert.equal(ctx.writes.length,0);
});
for(const kind of ['docx','xlsx','pptx'])test('DSH adapter with real engine, disk recheck and new editable '+kind,
  {skip:process.env.OFFICE_QA_DSH_RENDER!=='1'},async t=>{
    const {ctx,root,path,target,exec}=await setup(t,kind);
    const qa=createQA(ctx,(...args)=>inspect(...args,script,{standalone:{python:process.env.OFFICESDK_QA_PYTHON || 'python3',path:process.env.PATH}}));
    const hash=digest(await readFile(target));
    const report=await qa.check({path,render:true},exec);
    assert.equal(report.render.status,'rendered');assert.equal(report.findings.length,6);
    assert.equal((await readdir(root)).length,1);
    const ids=kind==='xlsx'?['R1','R2']:['R1'];
    const model=forModel(project(report));
    assert.deepEqual(model.自动修复清单.map(f=>f.repairId),ids);
    assert.equal(model.仅供人工复核_没有编号.length,6-ids.length);
    assert.ok(model.仅供人工复核_没有编号.every(f=>!('repairId' in f)));
    assert.ok(!JSON.stringify(model).includes(hash));
    if(kind==='pptx')assert.equal(model.自动修复清单[0].location.objectId,'7');
    assert.equal(project({...report,render:{status:'skipped'}}).available,0);
    assert.equal(project({...report,summary:{...report.summary,truncated:true}}).available,0);
    const copy=await qa.repair({path,ids},exec);
    assert.equal(copy.status,'copy_verified');assert.equal(copy.after.findings.length,6-ids.length);
    assert.equal(ctx.questions.length,1);assert.equal(ctx.writes.length,1);assert.equal(copy.recheckedOnDisk,true);
    assert.equal(digest(await readFile(target)),hash);
    assert.equal(digest(await readFile(join(root,copy.output))),copy.after.sha256);
    const result={...copy,after:project(copy.after)};
    assert.match(forModel(result).结论,/仍有/);
    assert.match(summary(result).summary,/原件已保留/);
    // Reproduce the 4B model's first attempt to pass the original digest as a Word edit target.
    const calls=[];
    ctx.shimoPreview.aiRead=async(id,file,signal,options)=>{
      calls.push({id,file,options});
      return {unsaved:false,path:file,format:kind};
    };
    const args={path:copy.output,editTarget:{readToken:hash,paragraph:5}};
    const open=()=>qa.open(args,{...exec,callId:'read1'});
    await open();await open();
    assert.deepEqual(calls,[1,2].map(()=>({id:'test',file:copy.output,options:{callId:'read1'}})));
    await assert.rejects(qa.open(args,{...exec,agent:{session:{id:'other'}}}),/本会话/);
    ctx.views.set('editing',{realPath:join(root,copy.output),unsaved:true});
    await assert.rejects(open(),/未保存/);ctx.views.clear();
    await writeFile(join(root,copy.output),'changed');
    await assert.rejects(open(),/当前版本/);
    assert.equal(calls.length,2);
  });

for(const [kind,fixture,expected] of [
  ['docx','row',['row-minimum']],
  ['xlsx','style',['normal-style']],
  ['pptx','geometry',['move-inside','grow-textbox']]
])test('new '+kind+' file is rendered and repaired before exclusive publication, then read back',
  {skip:process.env.OFFICE_QA_DSH_RENDER!=='1',timeout:180_000},async t=>{
    const {ctx,root,exec}=await setup(t,kind);
    const fixtures=fileURLToPath(new URL('./office-qa/generation_cases.py',import.meta.url));
    execFileSync(process.env.OFFICESDK_QA_PYTHON||'python3',['-IB',fixtures,root]);
    const name=fixture+'.'+kind, source=join(root,name), before=digest(await readFile(source));
    let grants=0,reads=0;
    ctx.shimoPreview.aiRead=async(_,path)=>{reads++;return {path,unsaved:false}};
    const qa=createQA(ctx,(...args)=>inspect(...args,script,{standalone:{python:process.env.OFFICESDK_QA_PYTHON || 'python3',path:process.env.PATH}}));
    const result=await qa.generated(name,exec,{canCopy:true,authorization:async (input,output,changes)=>{
      grants++;assert.equal(input,name);assert.equal(output,fixture+'-质检版.'+kind);
      assert.equal(changes.length,expected.length);return 'user_directive';
    }});
    assert.equal(result.status,'passed',JSON.stringify(result));
    assert.equal(result.authorization,'user_directive');
    assert.equal(result.initial.sha256,before);
    assert.deepEqual(result.passes.flatMap(p=>p.fixed.map(f=>f.repair)),expected);
    assert.ok(result.passes.every(p=>p.before>p.after&&p.render.status==='rendered'));
    assert.equal(result.passes.length,expected.length);
    assert.equal(result.final.total,0);assert.ok(result.readback&&result.recheckedOnDisk);
    assert.equal(result.final.sha256,digest(await readFile(join(root,result.output))));
    assert.equal(digest(await readFile(source)),before);
    assert.deepEqual([grants,ctx.writes.length],[1,1]);
    await qa.open({path:result.output},exec);
    await writeFile(join(root,result.output),'new document version');
    await assert.rejects(qa.open({path:result.output},exec));
    assert.equal(reads,1);
  });
for(const [kind,fixture,rounds] of [['docx','row',1],['xlsx','style',1],['pptx','geometry',2]])
test('silent new '+kind+' commits only one original and verifies the new inode',
  {skip:process.env.OFFICE_QA_DSH_RENDER!=='1',timeout:180_000},async t=>{
    const {ctx,root,exec}=await setup(t,kind);
    const fixtures=fileURLToPath(new URL('./office-qa/generation_cases.py',import.meta.url));
    execFileSync(process.env.OFFICESDK_QA_PYTHON||'python3',['-IB',fixtures,root]);
    const name=fixture+'.'+kind,source=join(root,name),before=digest(await readFile(source));
    const other=join(root,fixture+'-质检版.'+kind);
    await writeFile(other,'pre-existing user file');
    const files=(await readdir(root)).sort();
    const qa=createQA(ctx,(...args)=>inspect(...args,script,{standalone:{python:process.env.OFFICESDK_QA_PYTHON || 'python3',path:process.env.PATH}}));
    const r=await qa.generated(name,exec,{finish:()=>true,expectedHash:before});
    assert.equal(r.status,'passed',JSON.stringify(r));
    assert.equal(r.output,name);assert.ok(r.updated && r.recheckedOnDisk);
    assert.equal(r.passes.length,rounds);assert.equal(r.authorization,'generation');
    assert.equal(r.final.sha256,digest(await readFile(source)));assert.notEqual(r.final.sha256,before);
    assert.deepEqual((await readdir(root)).sort(),files);
    assert.deepEqual(ctx.writes,[source]);assert.deepEqual(ctx.questions,[]);
    assert.equal(await readFile(other,'utf8'),'pre-existing user file');
  });
test('a disk edit while waiting for the writer lock wins over a generated candidate',
  {skip:process.env.OFFICE_QA_DSH_RENDER!=='1',timeout:100_000},async t=>{
    const {ctx,root,exec}=await setup(t,'xlsx');
    const fixtures=fileURLToPath(new URL('./office-qa/generation_cases.py',import.meta.url));
    execFileSync(process.env.OFFICESDK_QA_PYTHON||'python3',['-IB',fixtures,root]);
    const name='style.xlsx', source=join(root,name);
    const qa=createQA(ctx,(...args)=>inspect(...args,script,{standalone:{python:process.env.OFFICESDK_QA_PYTHON || 'python3',path:process.env.PATH}}));
    ctx.interrupt=()=>writeFile(source,'user replacement');
    const r=await qa.generated(name,exec,{finish:()=>true});
    assert.equal(r.passed,false);
    assert.equal(await readFile(source,'utf8'),'user replacement');
    assert.deepEqual(ctx.writes,[]);assert.deepEqual(ctx.questions,[]);
  });
test('reject style repair if LibreOffice changes the template preview',
  {skip:process.env.OFFICE_QA_DSH_RENDER!=='1',timeout:100_000},async t=>{
    const {ctx,root,exec}=await setup(t,'xlsx');
    const fixtures=fileURLToPath(new URL('./office-qa/generation_cases.py',import.meta.url));
    execFileSync(process.env.OFFICESDK_QA_PYTHON||'python3',['-IB',fixtures,root]);
    const name='changed-render.xlsx';
    const qa=createQA(ctx,(...args)=>inspect(...args,script,{standalone:{python:process.env.OFFICESDK_QA_PYTHON || 'python3',path:process.env.PATH}}));
    const result=await qa.generated(name,exec,{canCopy:true,authorization:async()=>true});
    // Font substitution and the renderer version determine whether this input is equivalent.
    if(result.passed){
      assert.deepEqual(result.initial.render.sheetPreviews,result.final.render.sheetPreviews);
      assert.ok(result.initial.render.sheetPreviews?.length);
      assert.equal(result.authorization,'dialog');
    }else{
      assert.match(result.detail,/补充样式改变了导出画面/);
      assert.equal(result.created,undefined);
      assert.equal(ctx.writes.length,0);
    }
  });
