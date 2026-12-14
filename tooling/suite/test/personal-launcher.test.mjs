import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {existsSync} from 'node:fs';
import {mkdtemp, readFile, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import test from 'node:test';

const installer=new URL('../../../packages/installer/bin/personal.mjs',import.meta.url).href;
test('all personal hosts detect missing Python before touching the runtime or the network', async t => {
  const home=await mkdtemp(path.join(tmpdir(),'officesdk-missing-python-'));
  t.after(()=>rm(home,{recursive:true,force:true}));
  for (const host of ['qwen','doubao','kimi']) {
    const code='import {preparePersonalImports} from '+JSON.stringify(installer)+'; await preparePersonalImports({hosts:[process.argv[1]]});';
    const res=spawnSync(process.execPath,['--input-type=module','-e',code,host],{env:{HOME:home,PATH:home},encoding:'utf8'});
    assert.equal(res.status,1);
    assert.match(res.stderr,/requires Python 3\.8 or later/);
    assert.equal(existsSync(path.join(home,'.officesdk')),false);
  }
});

test('Kimi registers a package-local executable and Qwen records the Python used to build the import', async t => {
  const python=spawnSync('python3',['-IBc','import sys; print(sys.executable)'],{encoding:'utf8'});
  if (python.error?.code==='ENOENT') return t.skip('Python 3 is required to build personal imports');
  assert.equal(python.status,0);
  const home=await mkdtemp(path.join(tmpdir(),'officesdk-launchers-'));
  t.after(()=>rm(home,{recursive:true,force:true}));
  const script=fileURLToPath(new URL('../../../adapters/native/personal/build-imports.py',import.meta.url));
  const license=fileURLToPath(new URL('../../../LICENSE',import.meta.url));
  const res=spawnSync(python.stdout.trim(),[script,home,'.officesdk/personal/versions/1.0.5-abc123456789abcd','1.0.5',license,'--hosts','kimi','qwen'],{encoding:'utf8'});
  assert.equal(res.status,0,res.stderr);
  const kimi=JSON.parse(await readFile(path.join(home,'Kimi Work/kimi.plugin.json'),'utf8'));
  const command=kimi.mcpServers.officesdk.command;
  assert.match(command,/^\.\//);
  const wrapper=await readFile(path.join(home,'Kimi Work',command),'utf8');
  assert.ok(wrapper.includes(python.stdout.trim()));
  const qwen=JSON.parse(await readFile(path.join(home,'Qwen Work/.mcp.json'),'utf8'));
  assert.equal(qwen.mcpServers.officesdk.command,python.stdout.trim());
});

test('personal imports preserve test builds and reject malformed or mismatched runtime identifiers',async t=>{
  const python=spawnSync('python3',['--version']);
  if(python.error?.code==='ENOENT')return t.skip('Python 3 is required to build personal imports');
  const home=await mkdtemp(path.join(tmpdir(),'officesdk-personal-test-'));
  t.after(()=>rm(home,{recursive:true,force:true}));
  const script=fileURLToPath(new URL('../../../adapters/native/personal/build-imports.py',import.meta.url));
  const license=fileURLToPath(new URL('../../../LICENSE',import.meta.url));
  const version='1.0.10-test.12';
  const runtime='.officesdk/personal/versions/'+version+'-abc123456789abcd';
  const build=(dir,v)=>spawnSync('python3',['-IB',script,home,dir,v,license],{encoding:'utf8'});
  for(const [dir,v] of [[runtime,'1.0.10-test.11'],[runtime+'/..',version],[runtime.slice(0,-1),version],
    [runtime.replace('test.12','test.x'),'1.0.10-test.x']]){
    const bad=build(dir,v);
    assert.notEqual(bad.status,0);
    assert.match(bad.stderr,/Invalid OfficeSDK runtime identity/);
  }
  const result=build(runtime,version);
  assert.equal(result.status,0,result.stderr);
  for(const name of ['Kimi Work/kimi.plugin.json','Qwen Work/.claude-plugin/plugin.json'])
    assert.equal(JSON.parse(await readFile(path.join(home,name),'utf8')).version,version);
  for(const name of ['QwenWork','DoubaoWork'])
    assert.ok(existsSync(path.join(home,'OfficeSDK-'+name+'-'+version+'.zip')));
});
