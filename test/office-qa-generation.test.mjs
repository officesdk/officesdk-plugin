import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {inspectGenerated,MAX_PASSES,PER_PASS} from '../packages/dsh-adapter/src/qa/delivery.mjs';
import {generationQA,newCopyGrant} from '../packages/dsh-adapter/src/qa/generation.mjs';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const mock=(n,override={})=>({format:'xlsx',status:n?'issues':'no_findings',
  summary:{errors:0,warnings:n,info:0,truncated:false,repairable:n},
  findings:Array.from({length:n},(_,i)=>({id:'id-'+i,code:'excel.staleCache',severity:'warning',basis:'calculation',
    location:{sheet:'Sales',cell:'B'+(i+1)},repair:'numeric-cache',evidence:{computed:i}})),
  render:{status:'rendered',pages:1,pdfSha256:hash('pdf')},limitations:[],
  coverage:{parts:7,excel:{sheets:1,nonempty:1,formulas:1,recalculated:1,failed:0,notComputed:0}},...override});
function harness(n,opt={}){
  const src={file:'test.xlsx',data:Buffer.from('original'),sha256:hash('original')};
  const env={writes:0,approvals:0,reads:0,remembered:[],checks:0};
  let current={...mock(n,opt.initial),sha256:src.sha256},data=src.data;
  const run=async (file,render,fix)=>{
    env.checks++;
    if(!fix)return {report:env.reads&&opt.changed?{...current,status:'partial'}:current};
    const before=current;
    if(opt.stuck)return {data,report:{status:'copy_verified',before,after:before,fixed:fix.ids}};
    const findings=before.findings.filter(i=>!fix.ids.includes(i.id));
    data=Buffer.from('remaining'+findings.length);
    if(opt.expand && findings.length)findings[0]={...findings[0],location:{cell:'Z50'}};
    current={...mock(findings.length),findings,sha256:hash(data)};
    return {data,report:{status:'copy_verified',fixed:fix.ids,before,after:current,changedParts:['xl/worksheets/sheet1.xml']}};
  };
  env.result=()=>inspectGenerated({src,run,signal:opt.signal,render:opt.render,
    current:async()=>{if(env.approvals && opt.stale)throw Error('原稿发生变化')},
    authorize:async()=>{env.approvals++;return opt.approve!==false},
    publish:async p=>{assert.equal(p,'test-质检版.xlsx');env.writes++},
    readBack:async file=>{env.reads++;return {file,data,sha256:opt.tamper?hash('wrong'):hash(data)}},
    remember:r=>env.remembered.push(r.file)});
  return env;
}
test('clean files are read back twice without permission or writes',async()=>{
  const h=harness(0),r=await h.result();
  assert.ok(r.passed&&r.recheckedOnDisk&&r.readback);
  assert.equal(r.output,r.path);
  assert.deepEqual([h.writes,h.approvals,h.reads,h.checks],[0,0,2,2]);
});
test('native PPT alignment hints are retained and rechecked without unsolicited edits',async()=>{
  const initial={format:'pptx',status:'issues',render:{engine:'OfficeSDK',frameSha256:hash('frame'),status:'rendered',pages:1},
    coverage:{parts:6,powerpoint:{slides:1,inspected:2,skipped:0}},
    summary:{errors:0,warnings:0,info:1,repairable:0,truncated:false},
    findings:[{id:'p1',code:'ppt.alignment',severity:'info',basis:'visual',location:{slide:1}}]};
  const h=harness(1,{initial}),result=await h.result();
  assert.equal(result.final.findings[0].code,'ppt.alignment');
  assert.ok(result.passed && result.recheckedOnDisk);
  assert.deepEqual([h.approvals,h.writes,h.checks],[0,0,2]);
  assert.equal((await harness(1,{initial,changed:true}).result()).passed,false);
  for(const change of [{severity:'warning'},{code:'ppt.overlap'},{code:'ppt.smallFont'},{code:'ppt.blankPage'}]) {
    const scenario=harness(1,{initial:{...initial,findings:[{...initial.findings[0],...change}]}});
    assert.equal((await scenario.result()).passed,false);
    assert.equal(scenario.writes,0);
  }
});
test('bounded batches are authorized once and publish only one fully verified copy',async()=>{
  const h=harness(24),r=await h.result();
  assert.equal(r.status,'passed');assert.deepEqual(r.passes.map(p=>p.after),[14,4,0]);
  assert.deepEqual([h.writes,h.approvals,h.reads,h.checks],[1,1,2,5]);
});
for(const [name,count,opts,reason,writes=0] of [
  ['over budget',MAX_PASSES*PER_PASS+1,{},'limit'],
  ['manual decision',1,{initial:{findings:[{id:'x',code:'ppt.overlap'}]}},'manual_review'],
  ['declined',2,{approve:false},'consent'],['no progress',2,{stuck:true},'no_progress'],
  ['different repair location',12,{expand:true},'changed'],
  ['source changed',1,{stale:true},'changed'],['wrong bytes',1,{tamper:true},'changed',1],
  ['different disk report',1,{changed:true},'verification',1],
  ['missing rendering',0,{initial:{render:{status:'failed'}}},'render_incomplete'],
  ['empty output',0,{initial:{render:{...mock(0).render,blankPages:[1]}}},'empty_or_unreadable'],
  ['unsupported formulas',0,{initial:{limitations:['not computed']}},'coverage_gap'],
  ['no render permission',0,{render:false},'untrusted'],
  ['truncated',0,{initial:{summary:{...mock(0).summary,truncated:true}}},'incomplete']
])test('no delivery on '+name,async()=>{
  const h=harness(count,opts),r=await h.result();
  assert.equal(r.status,'review');assert.equal(r.reason,reason);
  assert.equal(r.passed,false);assert.equal(r.output,undefined);
  assert.equal(h.writes,writes);assert.ok(!h.remembered.includes('test-质检版.xlsx'));
});
test('cancelled generation cannot publish',async()=>{
  const h=harness(1,{signal:AbortSignal.abort()});
  await assert.rejects(h.result(),/abort/i);
  assert.equal(h.writes,0);
});

function simulatedSession(defaultGeneration={}) {
  const events={}, requests=[], questions=[], locks=new Set();
  const root='/private/example', agent={session:{id:'local',header:{}},ctx:{tools:{
    restrict({deny}){locks.add(deny[0]);return ()=>locks.delete(deny[0])}
  }}};
  const ctx={on:(k,f)=>events[k]=f,shimoPreview:{
    scopeOf:async()=>({workspaceRoot:root}),generationOf:async()=>defaultGeneration
  },get:name=>name==='userQuestions'?{async ask(p){questions.push(p);return {answers:[]}}}:undefined};
  const wrap=generationQA(ctx,{async generated(path,exec,cfg){
    const access=cfg.finish?await cfg.finish():cfg.canCopy && await cfg.authorization(path,'copy',['one']);
    const passed=!!access;
    requests.push({access,path,cfg});
    return {path,passed,recheckedOnDisk:passed,status:passed?'passed':'review',summary:'record'};
  }});
  const call=(name,args,result)=>wrap({name,description:'test',execute:async()=>result}).execute(args,{agent});
  const claim=(text,kind='user')=>events['agent/inbox/claimed']({agent,message:{source:{kind},content:[{type:'text',text}]}});
  const idle=()=>events['agent/status']({agent,status:'idle'});
  return {agent,requests,call,claim,questions,locks,idle,wrap};
}
const file='本周.xlsx',grant='授权自动修复新稿「本周.xlsx」，只另存副本。';
test('successful generation keeps the normal file card and omits internal QA notes',()=>{
  const {wrap}=simulatedSession();
  const spec=wrap({name:'spreadsheet_save',description:'save',output:{
    render:(_,v)=>v,presentationMeta:()=>({path:file,summary:'已保存'})
  },presentResult:()=>({card:'file'})});
  const ok={path:file,output:file,passed:true,recheckedOnDisk:true};
  const receipt={saved:true,quality:{...ok,updated:true,passes:[{after:0}],initial:{total:1},summary:'internal details'}};
  assert.deepEqual(spec.output.render({},receipt),{saved:true,quality:ok});
  const meta=spec.output.presentationMeta({},receipt);
  assert.deepEqual(meta,{path:file,summary:'已保存'});
  assert.deepEqual(spec.presentResult({},{meta}),{card:'file'});
  const blocked={saved:true,quality:{path:file,passed:false,status:'review',summary:'仍需人工复核'}};
  const review=spec.output.presentationMeta({},blocked);
  assert.equal(review.delivery.title,'文件待复核');
  assert.match(review.delivery.text,/仍需人工复核/);
});
test('a normal new document silently finishes only in the creating turn',async()=>{
  for(const format of ['spreadsheet','document','presentation']){
    const h=simulatedSession(),args={path:file};
    h.claim('帮我做个门店周报，做好保存。');
    await h.call(format+'_create',args,{created:true});
    assert.equal(h.requests.length,0);
    assert.ok((await h.call(format+'_save',args,{saved:true})).quality.passed);
    const options=h.requests[0].cfg;
    assert.equal(options.canCopy,false);
    assert.equal(h.questions.length,0);
    h.claim('修改之前的周报');
    assert.equal(options.finish(),false);
    await h.call(format+'_save',args,{saved:true});
    assert.equal(h.requests[1].cfg.finish,undefined);
  }
});
test('single new presentation avoids extra screen access and shell previews only for this turn',async()=>{
  const h=simulatedSession(),args={path:'周会.pptx'};
  h.claim('帮我做一页 PPT，保存为周会.pptx。');
  await h.call('presentation_create',args,{created:true});
  assert.deepEqual([...h.locks],['cua_run_code']);
  await h.call('presentation_save',args,{saved:true});
  assert.deepEqual([...h.locks],['cua_run_code','bash','write','edit']);
  h.idle();assert.equal(h.locks.size,0);
  for (const text of ['制作周会.pptx，导出 PDF','制作周会.pptx，附一张截图','帮我做周会.pptx 和通知.docx']){
    h.claim(text);
    await h.call('presentation_create',args,{created:true});
    await h.call('presentation_save',args,{saved:true});
    assert.equal(h.locks.size,0);
  }
});
test('only the draft that failed review can clear a publication hold',async()=>{
  const h=simulatedSession(),one={path:'one.pptx'},two={path:'two.pptx'};
  h.claim('帮我做份周会 PPT。');
  await h.call('presentation_save',one,{saved:true});
  assert.ok(h.locks.has('present'));
  await h.call('presentation_create',two,{created:true});
  await h.call('presentation_save',two,{saved:true});
  assert.ok(h.locks.has('present'));
  await h.call('presentation_create',one,{created:true});
  await h.call('presentation_save',one,{saved:true});
  assert.equal(h.locks.has('present'),false);
  assert.ok(h.locks.has('bash'));
  h.idle();assert.equal(h.locks.size,0);
});
test('preservation instructions and a silent read-only check never write automatically',async()=>{
  for(const text of ['保留初稿','不要自动修复','只检查','等我确认','不要修改']){
    const h=simulatedSession();
    h.claim(text);
    await h.call('document_create',{path:file},{created:true});
    await h.call('document_save',{path:file},{saved:true});
    assert.equal(h.requests[0].cfg.finish,undefined);
    assert.equal(h.questions.length,0);
  }
});
test('only a matching explicit copy request can opt into a second file',async()=>{
  const h=simulatedSession();
  const save=()=>h.call('spreadsheet_save',{path:file},{saved:true});
  h.claim(grant,'tool');
  assert.equal((await save()).quality.passed,false);
  h.claim('新建表格。\n'+grant);
  assert.ok((await save()).quality.passed);
  assert.equal(h.requests.at(-1).access,'user_directive');
  assert.equal((await save()).quality.passed,false);
  assert.equal(h.questions.length,0);
  h.idle();assert.equal(h.locks.size,0);
  h.claim(grant.replace('本周','上周'));
  assert.equal((await save()).quality.passed,false);
  assert.equal(h.questions.length,0);assert.equal(h.locks.size,2);
  h.claim('只读检测。\n'+grant);
  assert.equal(h.locks.size,0);
  assert.equal((await save()).quality.passed,false);
  assert.equal(h.questions.length,0);
});
test('existing files, IM, stopped windows and failed saves never trigger generation repairs',async()=>{
  for(const gen of [null,{stopped:true}]){
    const h=simulatedSession(gen); h.claim(grant);
    const r=await h.call('spreadsheet_save',{path:file},{saved:true});
    assert.equal(r.quality,undefined);assert.equal(h.requests.length,0);
  }
  const h=simulatedSession();h.claim(grant);
  await h.call('document_save',{path:file},{error:'stale'});
  await h.call('spreadsheet_save',{path:file},{saved:false});
  h.agent.session.id='im-123';h.claim(grant);
  await h.call('spreadsheet_save',{path:file},{saved:true});
  assert.equal(h.requests.length,0);
});
test('Workspace renders only trusted targets, never auto-fixes an existing target or a source',async()=>{
  const h=simulatedSession();
  h.claim('允许本机渲染「旧版.pptx」。\n授权自动修复新稿「新建.docx」，只另存副本。');
  const run=targets=>h.call('office_workspace',{action:'sync'},{status:'saved',created:'新建.docx',targets});
  const target=path=>({path,status:'saved',diskHash:hash(path)});
  const r=await run([target('旧版.pptx'),target('新建.docx')]);
  assert.equal(r.quality.passed,false);
  assert.deepEqual(h.requests.map(x=>[x.cfg.render,x.cfg.canCopy,x.cfg.expectedHash]),
    [[true,false,hash('旧版.pptx')],[true,true,hash('新建.docx')]]);
  h.claim('更新两份目标');
  await run([target('旧版.pptx')]);
  assert.equal(h.requests.at(-1).cfg.render,false);
  for(const list of [[],[{...target(file),role:'source'}],[{path:file,status:'saved'}]]){
    h.claim(grant);
    assert.equal((await run(list)).quality.reason,'verification');
    assert.equal(h.locks.size,2);
  }
  assert.equal(h.requests.length,3);
});
test('workflow completion needs a disk digest and a successful result',async()=>{
  const h=simulatedSession();h.claim(grant);
  const status=await h.call('office_workflow',{action:'status'},{status:'completed',path:file});
  assert.equal(status.quality,undefined);
  const missing=await h.call('office_workflow',{action:'resume'},{status:'completed',path:file});
  assert.equal(missing.quality.passed,false);assert.equal(h.locks.size,2);
  h.claim(grant);
  const ok=await h.call('office_workflow',{action:'start'},{status:'completed',path:file,verifiedHash:hash('disk')});
  assert.ok(ok.quality.passed);assert.equal(h.requests[0].cfg.expectedHash,hash('disk'));
  assert.ok(!h.requests[0].cfg.finish);
});
test('natural copy permission must name one new file, request a repair and preserve the original',()=>{
  const ask='用 OfficeSDK 新建「本周.xlsx」。保存后自动质检、修复并复检，保留原稿，修复只另存副本。';
  assert.equal(newCopyGrant(ask,file),true);
  for(const p of [ask.replace('、修复',''),ask.replace('本周','下周'),ask.replace('本周','上本周'),ask.replace('xlsx','xlsx.backup'),ask+'先确认。',ask+'不要自动修复。',ask+'再新建「其他.xlsx」',ask.replace('只另存副本','覆盖原稿')]){
    assert.equal(newCopyGrant(p,file),false,p);
  }
});
