// Run only against an isolated installation and the synthetic fixture directory.
import {spawn, execFileSync} from 'node:child_process';
import {createInterface} from 'node:readline';
import {createHash} from 'node:crypto';
import {readFileSync, realpathSync, existsSync} from 'node:fs';
import {join} from 'node:path';
import {once} from 'node:events';
import assert from 'node:assert/strict';
const home=realpathSync(process.argv[2]), workspace=realpathSync(process.argv[3]);
const env={PATH:process.env.PATH,LANG:'en_US.UTF-8',TMPDIR:process.env.TMPDIR,
           OFFICESDK_QA_PYTHON:process.env.OFFICESDK_QA_PYTHON, HOME:home,CODEX_HOME:join(home,'.codex'),
           OFFICESDK_WORKSPACE:workspace};
const mode=process.argv[4] || 'all';
const read=file=>JSON.parse(readFileSync(file,'utf8'));
const sha=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const installed=JSON.parse(execFileSync('codex',['plugin','list','--marketplace','officesdk','--json'],{env})).installed
  .find(m=>m.pluginId==='officesdk@officesdk' && m.enabled && m.version.includes('-qa.local.'));
assert.ok(installed, 'Missing isolated QA build');
const cached=join(env.CODEX_HOME,'plugins/cache/officesdk/officesdk',installed.version);
const skill=join(cached,'skills/office-qa');
assert.ok(existsSync(join(skill,'SKILL.md')));
const mcp=read(join(cached,'.mcp.json')).mcpServers.officesdk;
assert.equal(sha(mcp.args[0]),sha(join(cached,'server.mjs')));
const report={codex:execFileSync('codex',['--version'],{env,encoding:'utf8'}).trim(),
              plugin:installed.version,server:sha(mcp.args[0]),tests:[]};

async function server(command,args,cwd,body) {
  const proc=spawn(command,args,{cwd,env,stdio:['pipe','pipe','inherit']});
  const exited=once(proc,'exit');
  let id=0;
  const pending=new Map();
  const notify=(method,params)=>proc.stdin.write(JSON.stringify({jsonrpc:'2.0',method,params})+'\n');
  const call=(method,params)=>new Promise((resolve,reject)=>{
    const n=++id;
    const timer=setTimeout(()=>reject(Error('Timeout '+method)),95000);
    pending.set(n,r=>{clearTimeout(timer); if(r.error) reject(Error(JSON.stringify(r.error))); else resolve(r.result);});
    proc.stdin.write(JSON.stringify({jsonrpc:'2.0',id:n,method,params})+'\n');
  });
  createInterface({input:proc.stdout}).on('line',line=>{
    const r=JSON.parse(line);
    if(pending.has(r.id)){pending.get(r.id)(r);pending.delete(r.id);}
  });
  proc.on('exit',()=>{for(const fn of pending.values())fn({error:'host ended'});});
  try { await body(call,notify); }
  finally {
    proc.stdin.end();
    const kill=setTimeout(()=>proc.kill('SIGTERM'),5000);
    await exited;
    clearTimeout(kill);
  }
}

if (mode!=='mcp') await server('codex',['app-server','--stdio'],workspace,async(call,notify)=>{
  await call('initialize',{clientInfo:{name:'office_qa_test',title:'Office QA',version:'0.1.0'},capabilities:{experimentalApi:true}});
  notify('initialized',{});
  const result=await call('skills/list',{cwds:[workspace],forceReload:true});
  const matches=result.data.flatMap(r=>r.skills).filter(s=>s.name.endsWith('office-qa'));
  console.error('discovery',JSON.stringify(matches.map(s=>[s.name,s.enabled,s.scope,s.path])));
  assert.ok(matches.some(s=>s.enabled && s.path.includes('office-qa')));
  report.discovery=matches.map(s=>({name:s.name,enabled:s.enabled,scope:s.scope}));
  if(mode==='host'){
    // Exercise local Codex dispatch without a model turn, a user account or a foreground client.
    const {thread}=await call('thread/start',{cwd:workspace,ephemeral:true,sandbox:'read-only'});
    const threadId=thread.id;
    const inventory=await call('mcpServerStatus/list',{threadId});
    const entry=inventory.data.find(x=>x.tools?.officesdk_qa);
    assert.ok(entry,'Office QA unavailable: '+inventory.data.map(x=>x.name).join(','));
    report.serverName=entry.name;
    for (const ext of ['docx','xlsx','pptx']) for (const role of ['clean','issues','checked']) {
      const file=role+'.'+ext, full=join(workspace,file);
      const hash=sha(full);
      const response=await call('mcpServer/tool/call',{threadId,server:entry.name,
        tool:'officesdk_qa',arguments:{path:file,render:true}});
      assert.ok(!response.isError, response.content?.[0]?.text?.slice(0,350));
      const audit=response.structuredContent;
      assert.equal(audit.sha256,hash);
      assert.equal(sha(full),hash);
      assert.equal(audit.render.status,'rendered');
      assert.equal(audit.status,role==='clean'?'no_findings':'issues');
      assert.equal(audit.summary.repairable,role==='issues'?(ext==='xlsx'?2:1):0);
      report.tests.push({file,hash,summary:audit.summary,render:audit.render.status,pages:audit.render.pages});
      console.error('Codex host OK',file);
    }
  }
});
if(!['discovery','host'].includes(mode)) await server(mcp.command,mcp.args,mcp.cwd,async(call,notify)=>{
  await call('initialize',{protocolVersion:'2025-06-18',capabilities:{},clientInfo:{name:'office-qa-test',version:'0.1.0'}});
  notify('notifications/initialized',{});
  const tools=(await call('tools/list',{})).tools;
  report.tools=tools.map(t=>t.name);
  assert.ok(report.tools.includes('officesdk_qa'));
  assert.deepEqual(Object.keys(tools.find(t=>t.name==='officesdk_qa').inputSchema.properties).sort(),['path','render']);
  const invoke=(name,args)=>call('tools/call',{name,arguments:args});
  const checked=async(name,args)=>{
    const response=await invoke(name,args);
    assert.ok(!response.isError, name+' '+response.content?.[0]?.text?.slice(0,380));
    return response;
  };
  const denied=await invoke('officesdk_qa',{path:'../outside.docx'});
  assert.ok(denied.isError);
  report.outsideDenied=true;
  for(const ext of ['docx','xlsx','pptx']){
    for(const kind of ['clean','issues','checked']){
      const file=kind+'.'+ext, full=join(workspace,file);
      if(kind==='checked' && mode==='mcp' && !existsSync(full))continue;
      const hash=sha(full);
      if(kind==='clean') {
        const direct=(await checked('officesdk_qa',{path:file})).structuredContent;
        assert.equal(direct.render.status,'not_requested');
        assert.equal(direct.sha256,hash);
      }
      const result=(await checked('officesdk_qa',{path:file,render:true})).structuredContent;
      assert.equal(result.sha256,hash);
      assert.equal(result.render.status,'rendered');
      assert.equal(result.status,kind==='clean'?'no_findings':'issues');
      const row={file,hash,summary:result.summary,pages:result.render.pages,
                 findings:result.findings.map(x=>x.code)};
      if(kind==='issues')assert.ok(result.summary.repairable>0);
      if(kind==='checked'){
        assert.equal(result.summary.repairable,0);
        const opened=await checked('officesdk_open',{path:file});
        const {viewId,writable,suite}=opened.structuredContent;
        const {capability}=opened._meta;
        assert.ok(writable);
        const value=(await checked('office_view',{viewId,capability,action:'content'}))._meta.value;
        assert.ok(value.text.length>20);
        row.kit={suite,writable,contentLength:value.text.length,revision:value.revision};
        const delivery=(await checked('officesdk_deliver_files',{paths:[file]})).structuredContent;
        assert.equal(delivery.deliveryFiles[0].name,file);
        row.delivery=true;
      }
      assert.equal(sha(full),hash);
      report.tests.push(row);
      console.error('OK',file,row.pages,row.kit||'');
    }
  }
});
console.log(JSON.stringify(report,null,2));
