import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,realpath,readFile,rm,stat,writeFile} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {withFileLock,writeFileAtomic} from '@deepseek-ai/dsh-atomic-write';
import {defineTool} from '@deepseek-ai/dsh-tools';
import {listZip,readZipEntry} from '../../core/src/zip.mjs';
import {createSource} from '../src/host/source.mjs';
import {registerWorkflows} from '../src/tools/workflows.mjs';

async function setup(t){
  const root=await realpath(await mkdtemp(join(tmpdir(),'office-work-')));
  t.after(()=>rm(root,{recursive:true,force:true}));
  const keys={},listeners={},providers={},outputs=[],inputs=[],tools={},calls=[];
  const service={dataRoot:root,versions:{atomic:{withFileLock,writeFileAtomic}},
    scopeOf:async sessionId=>({workspaceRoot:root,sessionId}),
    writer:{create:async(_,path,data)=>{await writeFile(path,data,{flag:'wx'});outputs.push(path);}},
    suite:{source:createSource({stat:(_,path)=>stat(join(root,path)),
      readBytes:async(_,path)=>({data:await readFile(join(root,path))})}),authorize:async()=>{}},
    ctx:{get workspaceFiles(){throw Error('workspaceFiles requires host injection');}}};
  const ctx={get:name=>providers[name],on:(name,fn)=>{listeners[name]=fn;},
    tools:{register:tool=>{keys[tool.name]=tool;},get:name=>tools[name],guard:fn=>{ctx.guard=fn;},
      async execute({calls:[call],agent}){
        calls.push([call.name,JSON.parse(call.arguments),agent.session.id]);
        return {results:[{result:await tools[call.name]()}]};
      }}};
  const generate={next:({index,format})=>format==='xlsx'?{rows:[['=2+2',index]]}:{title:'Part '+index,lines:['<&> body '+index]}};
  function exec(id='local'){
    return {signal:new AbortController().signal,agent:{session:{id},model:{current:()=>({provider:'fixture',model:'test'})},
      ctx:{llm:{async *stream(request){
        const input=JSON.parse(request.messages[0].content[0].text);
        inputs.push(input);
        yield {type:'text-delta',text:JSON.stringify(generate.next(input))};
        yield {type:'finish',reason:{kind:'stop'}};
      }}}}};
  }
  const mount=()=>registerWorkflows(ctx,service,defineTool);
  mount();
  const run=(args,e=exec())=>keys.office_workflow.execute(args,e);
  return {root,service,keys,ctx,generate,mount,exec,run,listeners,inputs,outputs,providers,tools,calls};
}

async function inspect(path,part){
  const archive=listZip(await readFile(path));
  return readZipEntry(archive,archive.entries.find(e=>e.name===part),4e6).toString();
}

test('workflow uses the host source and refuses creation when the workspace denies stat',async t=>{
  const f=await setup(t),exec=f.exec();
  let checked=false;
  f.service.suite.source=createSource({async stat(scope,path,signal){
    assert.equal(scope.workspaceRoot,f.root);
    assert.equal(path,'blocked.docx');
    assert.equal(signal,exec.signal);
    checked=true;
    throw Object.assign(Error(),{code:'workspace-file/outside-workspace'});
  }});
  await assert.rejects(f.run({action:'start',path:'blocked.docx',goal:'draft',units:1},exec),{code:'forbidden'});
  assert.ok(checked);
  assert.deepEqual(f.inputs,[]);
  assert.deepEqual(f.outputs,[]);
});

test('20-slide draft stops after 12, continues at 13 after reloading and never writes twice',async t=>{
  const f=await setup(t), next=f.generate.next;
  f.generate.next=input=>{if(input.index===13)throw Error('interrupted');return next(input);};
  await assert.rejects(f.run({action:'start',path:'季度.pptx',units:20,goal:'quarter'}),/interrupted/);
  assert.equal(f.outputs.length,0);
  f.mount();
  assert.deepEqual(await f.run({action:'status'}),{path:'季度.pptx',status:'paused',completed:12,total:20,next:13});
  assert.equal((await f.run({action:'status',path:'季度.pptx'},f.exec('other'))).status,'missing');
  f.generate.next=next;
  f.inputs.length=0;
  const result=await f.run({action:'resume'});
  assert.equal(result.completed,20);
  assert.deepEqual(f.inputs.map(x=>x.index),[13,14,15,16,17,18,19,20]);
  const slides=await inspect(f.outputs[0],'ppt/presentation.xml');
  assert.equal(slides.match(/<p:sldId /g).length,20);
  assert.match(await inspect(f.outputs[0],'ppt/slides/slide13.xml'),/Part 13/);
  assert.equal((await f.run({action:'resume'})).status,'completed');
  assert.equal(f.outputs.length,1);
  await writeFile(f.outputs[0],'manual change');
  await assert.rejects(f.run({action:'resume'}),/目标文件/);
  assert.equal((await readFile(f.outputs[0])).toString(),'manual change');
});

test('recover lost write acknowledgement and preserve an existing file',async t=>{
  const f=await setup(t),create=f.service.writer.create;
  f.service.writer.create=async(...args)=>{await create(...args);throw Error('lost');};
  const spec={action:'start',path:'a.xlsx',units:2,goal:'table'};
  await assert.rejects(f.run({...spec,path:'../a.xlsx'}));
  await assert.rejects(f.run(spec),/lost/);
  assert.equal((await f.run({action:'resume'})).status,'completed');
  assert.equal(f.outputs.length,1);
  const sheet=await inspect(f.outputs[0],'xl/worksheets/sheet1.xml');
  assert.match(sheet,/A1:B2/);assert.match(sheet,/=2\+2/);assert.doesNotMatch(sheet,/<f>/);
  await assert.rejects(f.run(spec,f.exec('other')),/同名/);
});

test('four isolated roles receive prior work; the parent alone creates the document',async t=>{
  const f=await setup(t),roles=[],released=[];
  f.providers.subagents={async startActivation(spec){
    assert.equal(spec.provider,'spawn');assert.equal(spec.delivery,'caller');
    assert.match(f.ctx.guard({agent:f.exec(spec.childId).agent}),/read-only/);
    assert.equal(f.ctx.guard({agent:spec.parent}),undefined);
    roles.push(spec);
    return {childId:spec.childId,result:Promise.resolve({stopReason:'completed',output:[{type:'text',text:'report '+roles.length}]}),
      dispose:async()=>released.push(spec.childId)};
  }};
  const result=await f.run({action:'start',path:'计划.docx',units:2,goal:'teamwork',team:true});
  assert.equal(result.review,'report 4');assert.equal(roles.length,4);assert.equal(new Set(released).size,4);
  assert.match(roles[1].prompt[0].text,/report 1/);assert.match(roles[3].prompt[0].text,/Part 2/);
  assert.equal(f.inputs[0].plan.layout,'report 3');
  assert.match(await inspect(f.outputs[0],'word/document.xml'),/&lt;&amp;&gt; body 2/);
  assert.equal(f.outputs.length,1);
});

test('MCP runs under parent authority, loads Notion, reads Lark and resources, rejects unauthorized calls',async t=>{
  const f=await setup(t);
  f.tools.read_mcp_resource=()=>({value:{contents:[{text:'resource evidence'}]}});
  f.tools.mcp__notion__load_tools=()=>{
    f.tools['mcp__notion__notion-fetch']=()=>({content:[{type:'text',text:'notion evidence'}]});
    return {content:[]};
  };
  f.tools.mcp__lark__docx_v1_document_rawContent=()=>({value:{content:[{text:'lark evidence'}]}});
  const sources=[{kind:'resource',server:'docs',uri:'docs://brief'},
    {kind:'notion',server:'notion',uri:'abc01234567890123456789012345678'},{kind:'feishu',server:'lark',uri:'abc12'}];
  const result=await f.run({action:'start',path:'s.docx',goal:'report',units:1,sources});
  assert.equal(result.sources.length,3);
  assert.deepEqual(f.inputs[0].sources.map(s=>s.text),['resource evidence','notion evidence','lark evidence']);
  assert.deepEqual(f.calls[3],['mcp__lark__docx_v1_document_rawContent',{path:{document_id:'abc12'}},'local']);
  f.tools.read_mcp_resource=()=>({isError:true});
  await assert.rejects(f.keys.office_sources.execute({sources},f.exec()),/连接器/);
  await assert.rejects(f.keys.office_sources.execute({sources:[{kind:'feishu',server:'shell',uri:'abc12'}]},f.exec()));
  assert.equal(f.calls.length,5);
});

test('IM accepts only admitted addressed messages, deduplicates delivery, fixes name and capabilities',async t=>{
  const f=await setup(t), deliveries=[],sid='im-123';
  const source={id:'s',users:['u'],writable:false,dispatch:{cwd:f.root,model:'m',provider:'p',agentPreset:'general',output:'text'}};
  const message={key:'m',thread:{id:'thread'},sender:{id:'u'},via:'platform',addressed:true,chat:{source:'s',key:'c',bot:'b'},
    command:{name:'office',rawInput:' pptx 2 test'}};
  f.providers.im={sessions:{of:id=>id===sid?{owner:'officesdk'}:undefined,deliveredTo:()=>deliveries.length?sid:undefined,
    ensure:async spec=>{assert.deepEqual(spec.composition.restrict,{allow:['office_workflow']});assert.equal(spec.output,'none');assert.equal(spec.bindings[0].thread,'thread');return {sessionId:sid};}}};
  const deliver=async(...args)=>deliveries.push(args);
  const send=m=>f.listeners['im/message']({message:m,source,deliver},()=>null);
  assert.equal(await send({...message,command:{name:'other'}}),null);
  for(const patch of [{addressed:false},{sender:{self:true,id:'u'}},{via:'self'},{sender:{id:'v'}}])
    assert.equal((await send({...message,...patch})).kind,'ignored');
  source.dispatch.restrict={deny:['office_workflow']};
  assert.equal((await send(message)).kind,'ignored');
  delete source.dispatch.restrict;
  assert.equal((await send(message)).kind,'handled');
  await send(message);
  assert.equal(deliveries.length,1);assert.equal(deliveries[0][1].id,'m');
  const e=f.exec(sid);
  await assert.rejects(f.run({action:'start',path:'other.docx',goal:'override',units:1},e));
  await assert.rejects(f.keys.office_sources.execute({sources:[]},e));
  const result=await f.run({action:'inbox',path:'ignored.docx',units:6,team:true},e);
  assert.match(result.path,/^Office-[0-9a-f]{20}\.pptx$/);
  assert.equal(result.completed,2);
  await f.run({action:'inbox'},e);
  assert.equal(f.outputs.length,1);
});

test('cancel discards unfinished task and missing child host never silently downgrades',async t=>{
  const f=await setup(t);
  await assert.rejects(f.run({action:'start',path:'a.docx',goal:'draft',team:true,units:1}),/子智能体/);
  assert.equal((await f.run({action:'cancel'})).status,'cancelled');
  await assert.rejects(f.run({action:'resume'}),/续跑/);
  assert.equal(f.outputs.length,0);
});
