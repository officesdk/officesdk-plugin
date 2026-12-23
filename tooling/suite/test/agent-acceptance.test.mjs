import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {codexRoots,creationPath} from '../../../adapters/native/codex/src/workspace.mjs';
import {resumeBlocker} from '../../../adapters/native/codex/src/live-tools.mjs';
import {materializeWasm} from '../../../packages/installer/bin/zcode.mjs';
import {retryWriterImport} from '../../../adapters/native/zcode/initial-import.mjs';
import {wordTemplate} from '../../../packages/dsh-adapter/src/host/template-match.mjs';
import {wordTemplate as miniTemplate} from '../../../adapters/native/minimax/miniapp/node/template-match.mjs';
import {finishProjectTable} from '../../../packages/dsh-adapter/src/host/project-plan-stage.mjs';
import {randomUUID} from 'node:crypto';
import {constants} from 'node:fs';

const root=fileURLToPath(new URL('../../../',import.meta.url));
function python(code){
  const r=spawnSync('python3',['-IBc',code],{cwd:root,encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
}
async function temp(t){
  const dir=await fs.realpath(await fs.mkdtemp(path.join(os.tmpdir(),'office-agent-')));
  t.after(()=>fs.rm(dir,{recursive:true,force:true}));
  return dir;
}

test('Kimi recognizes implicit deliverables and honors chat-only or other app requests',()=>python(`
import runpy
pref=runpy.run_path('adapters/native/personal/kimi-office-intent.py')['preference']
for s in ['把会上定的两件事留成一页会议纪要，小林周五交预算，小陈周一确认场地。两行即可。','一份能接着填的物料台账，胸牌入库20，领用3，结余自动算。','准备一份给新志愿者投屏逐页讲的材料，讲签到、分工和应急']:
 assert pref(s),s
for s in ['如何把消息留成一页会议纪要','别留成会议纪要','用 WPS 做一份能接着填的台账','留成纪要只要聊天文字','什么是会议纪要','库存还有多少','台账应该怎么做','把决定留成会议纪要，只用 Markdown','我今天看了会议纪要']:
 assert not pref(s),s
`));
for(const kind of ['adapters/native/hermes','catalog/hermes'])test(kind+' binds custom counts to the submitted question and original path',()=>python(`
import runpy
m=runpy.run_path('${kind}/native_questions.py')
args=dict(path='培训稿.pptx',pages=[dict(slideCount=n) for n in [5,4,3]])
for template in [False,True]:
 if template: args.update(designMode='template',styles=[{'style':'slide-002'}])
 qs,pages,styles=m['form'](args)
 entry=dict(questions=qs,pages=pages,styles=styles)
 def answer(value):
  return dict(outcome='submitted',responses=[dict(status='answered',question=q['question'],choices_offered=q['choices'],user_response=v) for q,v in zip(qs,[value,'团队汇报'])])
 for a,n in [('2','2'),(' 2 页 ','2'),(2,'2'),('5','5'),('1 slide','1'),('100','100')]:
  assert m['selected'](entry,answer(a))==dict(slideCount=n,**({'style':'slide-002'} if template else {}))
 for a in [0,-1,101,'',None,'2.5','2或3','1e1',True]:
  assert m['selected'](entry,answer(a)) is None
 r=answer(2);r['responses'][0]['choices_offered']=['2']
 assert m['selected'](entry,r) is None
 assert m['selected'](entry,dict(answer(2),outcome='cancelled')) is None
 m['prepare']('chat',args,None)
 m['observe']('clarify',{'questions':qs},answer('2页'),'chat')
 assert m['confirmed']('chat',args['path'])[1]['slideCount']=='2'
 assert not m['confirmed']('other',args['path']) and not m['confirmed']('chat','other.pptx')
 m['finish']('chat',args['path'])
 assert not m['confirmed']('chat',args['path'])
 if 'adapters/native' in m['__file__']:
  import sys, types
  agent=types.SimpleNamespace(clarify_callback=lambda: answer('2页'))
  sys.modules['tools.clarify_tool']=types.SimpleNamespace(clarify_tool=lambda questions, callback: callback())
  choices,wait=m['prepare']('direct',args,agent)
  assert not wait and choices['slideCount']=='2'
  assert m['confirmed']('direct',args['path'])[1] == choices
  m['finish']('direct',args['path'])
  def delayed():
   m['finish']('direct',args['path'])
   return answer('3页')
  agent.clarify_callback=delayed
  try: m['prepare']('direct',args,agent)
  except ValueError: pass
  else: raise AssertionError('A stale callback must not confirm a closed plan')
  assert not m['confirmed']('direct',args['path'])
`));
test('Qwen and Doubao imports retain explicit invocation and expose three independent Office skills',()=>python(`
from tempfile import TemporaryDirectory
from pathlib import Path
import runpy,json,zipfile
with TemporaryDirectory() as d:
 out=Path(d)
 runpy.run_path('adapters/native/personal/build-imports.py')['build'](out,'.officesdk/personal/versions/1.0.8-abc123456789abcd','1.0.8',Path('LICENSE'),['qwen','doubao'])
 with zipfile.ZipFile(out/'OfficeSDK-QwenWork-Skill-1.0.8.zip') as only:
  assert only.namelist()==['SKILL.md']
  main=only.read('SKILL.md').decode()
  assert main.startswith('---\\nname: officesdk-workbench\\n')
  assert all(x in main.splitlines()[2] for x in ['会议纪要','物料台账','投屏','聊天文字'])
  assert '1.0.8-abc123456789abcd/office.py' in main and 'outputs 文件夹' in main
 for brand in ['QwenWork','DoubaoWork']:
  with zipfile.ZipFile(out/f'OfficeSDK-{brand}-1.0.8.zip') as z:
   names=['officesdk','officesdk-word','officesdk-excel','officesdk-ppt']
   if brand=='QwenWork':assert json.loads(z.read('.claude-plugin/plugin.json'))['skills']==['skills/'+n for n in names]
   for name,word in zip(names,['OfficeSDK','会议纪要','物料台账','投屏']):
    body=z.read('skills/'+name+'/SKILL.md').decode()
    assert 'name: '+name in body and word in body.splitlines()[2] and 'office.py' in body
    assert 'template="blank"' in body and '省略 meetingDecisionCount' in body
    assert 'TOP LEVEL alongside args' in body and '"confirmedChoices":{"slideCount":2}' in body
    assert 'only when status is confirmed' in body and 'Stop on cancellation' in body
    if name=='officesdk-word': assert '每项一行' in body.splitlines()[2]
    assert ('officesdk_start' in body)==(brand=='QwenWork')
    if brand=='QwenWork':
     zh=next(line for line in body.splitlines() if line.startswith('description_zh: '))
     assert word in zh and '其他工具' in zh and 'version: 1.0.8' in body
     assert 'outputs 文件夹' in body and '同名文件' in body
     if name=='officesdk-word':assert '两行' in zh and 'Word' in zh
    else:assert '千问办公当前任务' not in body
`));
test('Codex only offers an inline retry for a pending view in the verified original conversation',()=>{
  assert.equal(resumeBlocker({},'a','a'),undefined);
  assert.match(resumeBlocker({},'a','b'),/打开此原件的对话/);
  for (const [owner,caller] of [[undefined,undefined],['a',undefined],[undefined,'a']]) {
    assert.match(resumeBlocker({},owner,caller),/无法核对对话标识/);
  }
  assert.match(resumeBlocker({hostFile:true},'a','a'),/原文件页签/);
  for(const view of [{ready:true},{resumed:true}]) assert.match(resumeBlocker(view,'a','a'),/原编辑器/);
});
test('Codex prefers host and configured roots, confines projectless drafts and refuses symlink substitution',async t=>{
  const home=await temp(t), local={getClientCapabilities:()=>({roots:{}}),listRoots:async()=>({roots:[]})};
  const roots=()=>codexRoots(local,home,'');
  const [draft]=await roots();
  assert.equal(draft,path.join(home,'.officesdk','codex','drafts'));
  assert.deepEqual(await codexRoots(local,home,home),[home]);
  const installed=path.join(home,'installed');
  await fs.writeFile(path.join(home,'.officesdk/codex/settings.json'),JSON.stringify({workspace:installed}));
  assert.deepEqual(await roots(),[installed]);
  assert.deepEqual(await codexRoots({...local,listRoots:async()=>({roots:[{uri:pathToFileURL(draft).href}]})},home,installed),[draft]);
  await assert.rejects(codexRoots({...local,listRoots:async()=>{throw Error('denied')}},home,''),/无法读取/);
  if(process.platform!=='win32'){
    await fs.unlink(path.join(home,'.officesdk/codex/settings.json'));
    await fs.rmdir(draft);await fs.symlink(home,draft);
    await assert.rejects(roots(),/无效/);
  }
});
test('ZCode verifies the whole data URI and rejects a missing or corrupt module',async t=>{
  const tmp=await temp(t),dest=path.join(tmp,'resources/editor');
  await fs.mkdir(dest,{recursive:true});
  const url='data:application/wasm;base64,AGFzbQEAAAA=';
  const digest=createHash('sha256').update(url).digest('hex');
  const wasm='mcp-'+digest+'.wasm';
  await fs.writeFile(path.join(dest,'zcode-editor.js'),wasm);
  await assert.rejects(materializeWasm(tmp,tmp),/Missing SHA-256/);
  await fs.writeFile(path.join(tmp,'sdk.js'),url);
  await materializeWasm(tmp,tmp);
  assert.equal(WebAssembly.validate(await fs.readFile(path.join(tmp,wasm))),true);
});


test('ZCode retries only a failed clean first Writer import',()=>{
  const view={suite:'document'},error=Error('文档快照无效。');
  assert.ok(retryWriterImport(view,error,false));
  assert.ok(retryWriterImport(view,{code:'161003'},false));
  for (const failure of [Error('文档运行失败。'), {publicCode:160001}, {code:'RUNTIME_UNCLASSIFIED_FAILURE'}]){
    assert.ok(retryWriterImport(view,failure,false));
    assert.equal(retryWriterImport(view,failure,true),false);
    assert.equal(retryWriterImport({...view,userInput:true},failure,false),false);
  }
  assert.equal(retryWriterImport(view,{code:160001,message:'Permission denied'},false),false);
  assert.equal(retryWriterImport(view,{code:160001,name:'AbortError'},false),false);
  assert.equal(retryWriterImport(view,error,true),false);
  for (const key of ['dirty','conflict','page','userInput','manualChanges'])
    assert.equal(retryWriterImport({...view,[key]:true},error,false),false);
  assert.equal(retryWriterImport({...view,suite:'sheet'},error,false),false);
  assert.equal(retryWriterImport(view,Error('permission denied'),false),false);
});
test('WorkBuddy genre-only minutes omit the table unless the caller requests it',async()=>{
  const source=await fs.readFile(path.join(root,'adapters/native/workbuddy/bin/creation.mjs'),'utf8');
  const fn=source.slice(source.indexOf('export function selectWordTemplate'),source.indexOf('export async function createWord'));
  const select=Function('wordTemplate','templateIds',fn.replace('export ','')+'\nreturn selectWordTemplate;')(wordTemplate,['blank','meeting-minutes','weekly-report']);
  const choose=(intent,args={})=>select('会议纪要.docx',{intent,...args});
  assert.equal(choose('会议纪要'),'blank');
  assert.equal(choose(' Meeting minutes '),'blank');
  assert.equal(choose('会议纪要',{template:'meeting-minutes'}),'meeting-minutes');
  assert.equal(choose('会议纪要',{meetingDecisionCount:2}),'meeting-minutes');
  assert.equal(choose('会议纪要，列明负责人'),'meeting-minutes');
  assert.equal(choose('周报'),'weekly-report');
  assert.throws(()=>choose('会议纪要',{template:'invalid'}));
});
test('Two-line minutes use a blank document while full minutes keep their table',()=>{
  for(const select of [wordTemplate,miniTemplate]){
    const choose=intent=>select(intent,'办公.docx',['blank','meeting-minutes']);
    assert.equal(choose('会议纪要，小林周五交预算，小陈周一确认场地。两行即可。'),'blank');
    assert.equal(choose('把会上定的事留成两行会议纪要。'),'blank');
    assert.equal(choose('按模板留成两行会议纪要'),'meeting-minutes');
    assert.equal(choose('把会上定的事写成纪要，每项一行'),'blank');
    assert.equal(choose('会议纪要，只写这两行'),'blank');
    assert.equal(choose('会议纪要，用纪要模板，每项一行'),'meeting-minutes');
    assert.equal(choose('会议纪要，列明负责人'),'meeting-minutes');
    assert.equal(choose('会议纪要，按模板，两行即可'),'meeting-minutes');
  }
});

for (const base of ['adapters/native/hermes','catalog/hermes'])test(base+' meeting-table writes reuse the same authorized workspace',async t=>{
  const dir=await temp(t),doc='纪要.docx';
  const source=await fs.readFile(path.join(root,base,'runtime/server.mjs'),'utf8');
  const code=source.slice(source.indexOf('const inside='),source.indexOf('let handler;'));
  const writer=Function('realpath','path',code+'\nreturn writer;')(fs.realpath,path);
  const scope={workspaceRoot:dir},generation={template:'meeting-minutes',decisionCount:2},events=[];
  const service={scopeOf:()=>scope,generationOf:()=>generation,writer,kitViewFor:()=>({writer:true,realPath:doc}),
    agents:{request:async(_,a)=>{events.push(a.kind);return {revision:3}}},
    kitDocs:{commitTable:(_id,_peer,run)=>run(),whenIdle:async()=>{},save:async()=>({version:'saved'})}};
  const milestones=[{decision:'交预算',owner:'小林',deadline:'周五'},{decision:'确认场地',owner:'小陈',deadline:'周一'}];
  const finish=(file,rows=milestones)=>finishProjectTable(service,'chat',{path:file,milestones:rows},undefined,'meeting');
  assert.equal((await finish(doc)).saved,true);
  assert.deepEqual(events,['table-freeze','table-fill','table-mark-saved','table-release']);
  await assert.rejects(finish(doc,milestones.slice(0,1)),/exactly 2/);
  await assert.rejects(finish('../outside.docx'),/writable/);
  scope.readOnly=true;
  await assert.rejects(finish(doc),/writable/);
  assert.equal(events.length,4);
});

test('Grok and Cursor retry a failed Webview without recreating or delivering a placeholder',async t=>{
  const dir=await temp(t),templates=path.join(dir,'templates');
  await fs.mkdir(templates);
  const file=path.join(dir,'物料.xlsx'),base=path.join(templates,'blank.xlsx');
  await fs.writeFile(base,'template');
  const source=await fs.readFile(path.join(root,'adapters/native/grok/extension.cjs'),'utf8');
  const code=source.slice(source.indexOf('function actions({ plugin,'),source.indexOf('// src/webview.mjs'));
  const actions=Function('tools','import_node_path2','import_promises4','import_node_fs4','import_node_crypto4',code+'\nreturn actions;')(
    ['office_open','office_save','office_edit'].map(name=>({name})),{default:path},{default:fs},{constants},{randomUUID});
  const doc={view:{suite:'sheet'},command:async()=>({applied:1}),check:async()=>{}};
  let open=0,saves=0;
  // Use the same get/set/delete interface as VS Code's persisted workspace state.
  const drafts=new Map();
  const pendingCreates={
    get:file=>drafts.get(file),
    set:async(file,value)=>{drafts.set(file,value)},
    delete:async file=>{drafts.delete(file)}
  };
  const load=()=>actions({plugin:dir,resolve:async value=>value,starts:new Map(),plans:new Map(),pendingCreates,
    open:async()=>{if(++open===1)throw Error('Webview failed');return doc},save:async()=>{saves++}});
  await assert.rejects(load()('office_open',{file,create:true}),/未完成草稿/);
  const perform=load();
  const before=await fs.stat(file);
  assert.ok((await perform('office_open',{file,create:true})).ready);
  assert.equal((await fs.stat(file)).ino,before.ino);
  await assert.rejects(perform('office_save',{file}),/没有内容/);
  assert.equal(saves,0);
  await perform('office_edit',{file,ops:[{op:'setValues',sheet:'Sheet1',range:'A1',values:[[12]]}]});
  assert.ok((await perform('office_save',{file})).saved);
  assert.equal(saves,1);
  await assert.rejects(perform('office_open',{file,create:true}),e=>e.code==='EEXIST');
  assert.equal(await fs.readFile(file,'utf8'),'template');
});

test('Codex checks planned subdirectories without creating them and never follows an outside link',async t=>{
  const dir=await temp(t),workspace=path.join(dir,'drafts'),outside=path.join(dir,'outside');
  await fs.mkdir(workspace);
  await fs.mkdir(outside);
  const file='例会/资料/培训.pptx';
  assert.equal(await creationPath([workspace],file,{planOnly:true}),path.join(workspace,file));
  assert.deepEqual(await fs.readdir(workspace),[]);
  assert.equal(await creationPath([workspace],file),path.join(workspace,file));
  assert.deepEqual(await fs.readdir(path.join(workspace,'例会/资料')),[]);
  await assert.rejects(creationPath([workspace],'../outside/培训.pptx'),/以外/);
  if (process.platform!=='win32'){
    await fs.symlink(outside,path.join(workspace,'link'));
    for(const planOnly of [true,false])
      await assert.rejects(creationPath([workspace],'link/资料/培训.pptx',{planOnly}),/普通目录/);
    assert.deepEqual(await fs.readdir(outside),[]);
  }
});

test('Personal workbench starts without a private bridge lock helper and allows a custom confirmed count',()=>python(`
import json,runpy,sys,types,shutil,tempfile
from pathlib import Path
with tempfile.TemporaryDirectory() as tmp:
 d=Path(tmp).resolve()
 p=d/'versions/test'
 (p/'editor/runtime').mkdir(parents=True)
 (p/'editor/package.json').write_text('{"version":"1.0.9"}')
 (p/'editor/runtime/tools.json').write_text('[{"name":"presentation_plan"},{"name":"spreadsheet_create"}]')
 shutil.copy('adapters/native/personal/office.py',p)
 shutil.copy('adapters/native/hermes/native_questions.py',p/'editor')
 def call(name,body):
  if name=='bind':return dict(ready=False,launch='test')
  return dict(slideCount=body['humanChoices']['slideCount'])
 sys.modules['bridge']=types.SimpleNamespace(call=call)
 execute=runpy.run_path(str(p/'office.py'))['execute']
 for site in ['doubao','qwen']:
  base=d/'profiles'/site
  base.mkdir(parents=True)
  (base/'settings.json').write_text(json.dumps(dict(workspace=str(d))))
  session=execute(site,'begin',{})['session']
  req=dict(session=session,tool='spreadsheet_create',args={})
  for i in range(2):
   assert execute(site,'call',req)['status']=='open_in_host_workbench'
  req.update(tool='presentation_plan',args=dict(path='培训稿.pptx',pages=[dict(slideCount=n) for n in [5,4,3]]))
  assert execute(site,'call',req)['status']=='awaiting_user'
  for value in [0,101,True,'2.5']:
   try: execute(site,'call',dict(req,confirmedChoices={'slideCount':value}))
   except ValueError: pass
   else: raise AssertionError('invalid count accepted')
  assert execute(site,'call',dict(req,confirmedChoices={'slideCount':2}))['slideCount']=='2'
`));

for(const kind of ['adapters/native/hermes','catalog/hermes'])test(kind+' confirms the workspace presentation once, even with absolute and relative forms',()=>python(`
import runpy,sys,types,tempfile,json
from pathlib import Path
sys.modules['gateway.session_context']=types.SimpleNamespace(get_session_env=lambda _: None)
sys.modules['hermes_constants']=types.SimpleNamespace(get_hermes_home=lambda: Path.cwd())
plugin=runpy.run_path('${kind}/__init__.py')
plugin['card_delivery'].observe=lambda *args: None
with tempfile.TemporaryDirectory() as tmp:
 d=Path(tmp).resolve()
 root=d/'project';root.mkdir()
 def call(name,data):
  if name=='bind':return dict(workspace=str(root))
  assert data['args']['path']==str(root/'培训稿.pptx')
  if data['name']=='presentation_plan':
   assert data['humanChoices']['slideCount']=='2'
   return dict(status='confirmed')
  assert data['args']['slideCount']==2
  return dict(created=True)
 plugin['bridge'].call=call
 plan=plugin['make_handler']('presentation_plan')
 create=plugin['make_handler']('presentation_create')
 args=dict(pages=[dict(slideCount=n) for n in [5,4,3]])
 for file in [str(d/'培训稿.pptx'),'../培训稿.pptx','培训稿.docx']:
  assert 'error' in json.loads(plan(dict(args,path=file),session_id='here'))
 assert not plugin['questions']._pending
 result=json.loads(plan(dict(args,path='培训稿.pptx'),session_id='here'))
 qs=result['arguments']['questions']
 answer=dict(outcome='submitted',responses=[dict(status='answered',question=q['question'],choices_offered=q['choices'],user_response='2页') for q in qs])
 plugin['questions'].observe('clarify',dict(questions=qs),answer,'here')
 assert json.loads(create(dict(path=str(root/'培训稿.pptx')),session_id='here'))['created']
 assert not plugin['questions']._pending
`));

test('Same-version WorkBuddy packages refresh changed files, preserve host state and support rollback',async t=>{
  const {refreshWorkBuddyCache}=await import('../../../packages/installer/bin/workbuddy.mjs');
  const dir=await temp(t),profile=path.join(dir,'profile'),target=path.join(dir,'local'),version='1.0.9';
  const cache=path.join(profile,'plugins/cache/officesdk/officesdk',version),source=path.join(target,'plugins/officesdk');
  for(const d of [cache,source])await fs.mkdir(path.join(d,'skills'),{recursive:true});
  const register=installPath=>fs.writeFile(path.join(profile,'plugins/installed_plugins.json'),JSON.stringify({
    plugins:{'officesdk@officesdk':[{scope:'user',version,installPath}]}}));
  await register(cache);
  const current=path.join(cache,'skills/SKILL.md'),marker=path.join(cache,'.in_use');
  await fs.writeFile(marker,'host');
  await fs.writeFile(current,'old');
  await fs.writeFile(path.join(source,'skills/SKILL.md'),'new');
  await fs.writeFile(path.join(source,'skills/example.md'),'added');
  const update=await refreshWorkBuddyCache(profile,target,version);
  assert.equal(update.count,2);
  assert.equal(await fs.readFile(current,'utf8'),'new');
  assert.equal((await refreshWorkBuddyCache(profile,target,version)).count,0);
  await update.rollback();
  assert.equal(await fs.readFile(current,'utf8'),'old');
  assert.deepEqual(await fs.readdir(path.join(cache,'skills')),['SKILL.md']);
  assert.equal(await fs.readFile(marker,'utf8'),'host');
  if(process.platform!=='win32'){
    await fs.symlink(marker,path.join(cache,'skills/example.md'));
    await assert.rejects(refreshWorkBuddyCache(profile,target,version),/Unexpected WorkBuddy cache file/);
    assert.equal(await fs.readFile(current,'utf8'),'old');
    assert.equal(await fs.readFile(marker,'utf8'),'host');
  }
  await register(dir);
  await assert.rejects(refreshWorkBuddyCache(profile,target,version),/cache path/);
});

test('Codex installs discoverable Office workflows with a single save and recovery policy',async()=>{
  const base=new URL('../../../adapters/native/codex/',import.meta.url);
  const read=file=>fs.readFile(new URL(file,base),'utf8');
  const manifest=JSON.parse(await read('.codex-plugin/plugin.json'));
  assert.equal(manifest.description,JSON.parse(await read('plugin.json')).description);
  assert.equal(manifest.skills,'./skills/');
  for (const [name,intent] of [['word-meeting-minutes','会议纪要'],['excel-inventory','台账'],['powerpoint-training','投屏']]){
    const file=await read('skills/'+name+'/SKILL.md');
    assert.equal(file.split('\n')[1],'name: '+name);
    assert.ok(file.split('\n')[2].includes(intent));
    assert.ok(file.includes('../officesdk/SKILL.md') && file.includes('officesdk_save') && file.includes('officesdk_deliver_files'));
  }
  assert.ok((await read('skills/officesdk/SKILL.md')).includes('officesdk_resume'));
});

test('Codex optional local hint recognizes ordinary file requests without relaying the prompt', async () => {
  const file = path.join(root, 'adapters/native/codex/hooks/office-intent.cjs');
  const {default: {hint}} = await import(pathToFileURL(file).href);
  const event = prompt => ({hook_event_name: 'UserPromptSubmit', prompt});
  for (const [prompt, skill] of [
    ['请把会上定的事留成一份可编辑的两行会议纪要。小林周五交预算。', 'word-meeting-minutes'],
    ['做份物料台账，胸牌入库20个、领用3个，以后每次登记自动算还剩多少，留一行续填。', 'excel-inventory'],
    ['给新志愿者做岗前培训，想现场投屏逐页讲签到、分工和应急。帮我准备一份讲解材料。', 'powerpoint-training'],
    ['Please create an inventory tracker.', 'excel-inventory'],
  ]) {
    const r = spawnSync(process.execPath, [file], {input:JSON.stringify(event(prompt+' 隐私标记꩜')), encoding:'utf8'});
    assert.equal(r.status, 0);
    assert.equal(r.stderr, '');
    assert.deepEqual(JSON.parse(r.stdout), hint(event(prompt)));
    assert.ok(JSON.parse(r.stdout).hookSpecificOutput.additionalContext.includes('officesdk:'+skill));
    assert.doesNotMatch(r.stdout,/标记|小林|胸牌|志愿者/);
  }
  for (const s of ['只在聊天里写两行会议纪要','别用 OfficeSDK，做份物料台账','用飞书做会议纪要',
    '用 Excel 做会议纪要','写一段 Python 自动生成培训课件','修复物料台账插件','怎么写会议纪要？',
    '不要创建文件，整理会议纪要','做会议纪要和物料台账','我想写诗','Create training slides in Canva',
    '帮我写会议纪要'+'文'.repeat(4096)]) assert.equal(hint(event(s)), undefined, s);
  assert.equal(hint({hook_event_name:'Stop',prompt:'请整理会议纪要'}), undefined);
  assert.equal(hint(null), undefined);
  const malformed = spawnSync(process.execPath, [file], {input:'{',encoding:'utf8'});
  assert.deepEqual([malformed.status, malformed.stdout, malformed.stderr],[0, '', '']);
});
