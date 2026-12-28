import test from 'node:test';
import assert from 'node:assert/strict';
import * as fs from 'node:fs/promises';
import {createHash} from 'node:crypto';
import {basename,dirname,join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {createQAPreview} from '../src/host/qa-preview.mjs';
import {runtimePaths,validatePreview,runInspection} from '../src/qa/runner.mjs';

async function lab(t) {
  const base=await fs.realpath(await fs.mkdtemp(join(tmpdir(),'qa-preview-test-')));
  t.after(()=>fs.rm(base,{recursive:true,force:true}));
  const dataRoot=join(base,'private'),project=join(base,'project'),file=join(base,'source.docx');
  await fs.mkdir(dataRoot);
  await fs.mkdir(project);
  const source={scope:{sessionId:'chat',workspaceRoot:project},target:join(project,'report.docx')};
  const bytes=Buffer.from('private test fixture');
  await fs.writeFile(file,bytes);
  const sha256=createHash('sha256').update(bytes).digest('hex');
  const peer={principal:'owner',remote:{principal:{kind:'owner'}}};
  const opened=[],closed=[];
  const service={
    dataRoot,agents:{},kitDocs:{
      async open(scope,path,who,options) {
        assert.equal(scope,source.scope);
        assert.equal(path,'report.docx');
        assert.equal(who,peer);
        assert.equal(options.mode,'view');
        const copy=options.checkedPreview;
        assert.equal(dirname(copy.absolutePath),join(dataRoot,'qa-render'));
        assert.equal(copy.version,sha256);
        assert.deepEqual(await fs.readFile(copy.absolutePath),bytes);
        const view={id:'view-'+opened.length,mode:'view'};
        opened.push(copy.absolutePath);
        return view;
      },
      async close(id,who,options){
        assert.equal(who,peer);
        assert.equal(options.autosave,false);
        closed.push(id);
      }
    },
    kitHandle(view,rev,access) {
      assert.equal(access,'denied');
      return {id:view.id,capabilities:{export:true}};
    }
  };
  const api=createQAPreview(service);
  const open=token=>api.open(source.scope,token,peer,1);
  const render=opts=>api.render({source,file,format:'docx',expected:null,sha256,...opts});
  const pages=[{text:'report',blank:false,frame:sha256}];
  service.agents.request=async(session,{token})=>({id:(await open(token)).id,pages});
  async function clean(){
    assert.deepEqual(await fs.readdir(project),[]);
    assert.deepEqual(await fs.readFile(file),bytes);
    const root=join(dataRoot,'qa-render');
    for (const item of await fs.readdir(root)) {
      assert(item.endsWith('.slot'));
      const st=await fs.stat(join(root,item));
      assert.equal(st.size,0);
      assert.equal(st.nlink,1);
    }
  }
  return {api,service,render,open,opened,closed,source,file,sha256,peer,pages,clean,base};
}

test('QA render is owner, workspace and session scoped, read only and single use',async t=>{
  const {service,api,source,render,peer,pages,closed,clean,open,sha256}=await lab(t);
  let key;
  service.agents.request=async(id,msg)=>{
    assert.equal(id,'chat');
    assert.deepEqual(Object.keys(msg).sort(),['expected','format','kind','token']);
    assert.equal(msg.kind,'qa-preview');
    key=msg.token;
    const denied=(scope,p)=>assert.rejects(api.open(scope,key,p,1),/失效/);
    await denied({...source.scope,sessionId:'other'},peer);
    await denied({...source.scope,workspaceRoot:tmpdir()},peer);
    await denied(source.scope,{...peer,principal:'guest'});
    await denied(source.scope,{...peer,remote:{principal:{kind:'guest'}}});
    const view=await open(key);
    assert.equal(view.capabilities.export,false);
    await denied(source.scope,peer);
    return {id:view.id,pages};
  };
  assert.deepEqual(await render(),{sha256,pages});
  await assert.rejects(open(key),/失效/);
  assert.deepEqual(closed,['view-0']);
  await clean();
});

test('QA does not leave copies, blank the source or grow the index per document',async t=>{
  const {render,opened,closed,clean}=await lab(t);
  for(let i=0;i<11;i++) await render();
  assert.equal(opened.length,11);
  assert.equal(closed.length,11);
  assert.equal(new Set(opened).size,1);
  await clean();
});

test('QA checks source scope, digest, format and page bounds before opening Kit',async t=>{
  const {render,source,opened,clean}=await lab(t);
  await assert.rejects(render({source:{...source,target:resolve(source.scope.workspaceRoot,'..','other.docx')}}),/失效/);
  await assert.rejects(render({sha256:'0'.repeat(64)}),/版本/);
  await assert.rejects(render({format:'pdf'}),/格式/);
  for(const expected of [0,-1,2.5,201])await assert.rejects(render({expected}),/页数/);
  assert.deepEqual(opened,[]);
  await clean();
});

test('QA refuses stale view replies and missing pages, closes failed views',async t=>{
  const {service,render,open,pages,closed,clean}=await lab(t);
  await assert.rejects(render({expected:2}),/失效/);
  service.agents.request=async(_,msg)=>{await open(msg.token);return {pages,id:'old'};};
  await assert.rejects(render(),/失效/);
  const orig=service.kitDocs.open;
  for(const state of [{diskChanged:true},{unsaved:true},{mode:'edit'}]) {
    service.kitDocs.open=async(...args)=>({...await orig(...args),...state});
    await assert.rejects(render(),/失效/);
  }
  assert.equal(closed.length,5);
  await clean();
});

test('QA cancellation during Kit open closes the lease before erasing its bytes',async t=>{
  const {service,render,open,closed,clean}=await lab(t);
  const controller=new AbortController();
  let opening;
  service.agents.request=async(_,msg)=>{
    opening=assert.rejects(open(msg.token),/失效/);
    controller.abort();
    throw controller.signal.reason;
  };
  await assert.rejects(render({signal:controller.signal}),{name:'AbortError'});
  await opening;
  assert.deepEqual(closed,['view-0']);
  await clean();
});

test('simultaneous isolated QA leases cannot overwrite each other',async t=>{
  const {service,render,open,opened,pages,clean}=await lab(t);
  const active=Promise.withResolvers(),release=Promise.withResolvers();
  service.agents.request=async(_,msg)=>{
    const view=await open(msg.token);
    if(opened.length===8)active.resolve();
    await release.promise;
    return {id:view.id,pages};
  };
  const group=Promise.all(Array.from({length:8},()=>render()));
  try {
    await Promise.race([group,active.promise]);
    await assert.rejects(render(),/稍后/);
    assert.equal(new Set(opened).size,8);
  } finally {release.resolve();await group;}
  await clean();
});

test('QA rejects linked, empty and oversized preview candidates',async t=>{
  const {file,base}=await lab(t);
  await validatePreview(file);
  const other=join(base,'other.docx');
  await fs.link(file,other);
  await assert.rejects(validatePreview(file),/无效/);
  const temp=join(base,'candidate.docx');
  await fs.writeFile(temp,'');
  await assert.rejects(validatePreview(temp),/无效/);
  await fs.truncate(temp,64*1024*1024+1);
  await assert.rejects(validatePreview(temp),/无效/);
});

test('QA Python lookup uses bundled runtimes only and deduplicates desktop CLI paths',()=>{
  const home=resolve(tmpdir(),'dsh-home'),resources=resolve(tmpdir(),'DSH','Resources');
  const runtime=join(resources,'runtime','primary-runtime');
  const cli=join(resources,'runtime','cli','bin','dsh');
  const exe=join(runtime,'dependencies','node','bin','node');
  const paths=runtimePaths({platform:'darwin',home,resources,cli,exe});
  assert.deepEqual(paths,[join(runtime,'dependencies/python/bin/python3'),
    join(home,'dsh-runtimes/dsh-primary-runtime/dependencies/python/bin/python3')]);
  assert.deepEqual(runtimePaths({home:'relative',resources:'',exe:process.cwd(),cli:join(tmpdir(),'folder','cli','dsh')}),[]);
  assert.equal(basename(runtimePaths({platform:'win32',home,resources,cli,exe})[0]),'python.exe');
});

test('QA subprocess honors cancellation before invocation and contains interpreter failures',async t=>{
  const {base}=await lab(t);
  const args={folder:base,args:[],standalone:{python:join(base,'missing-python')}};
  await assert.rejects(runInspection({...args,signal:AbortSignal.abort()}),{name:'AbortError'});
  await assert.rejects(runInspection(args),/宿主未完成/);
});
