import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtempSync,mkdirSync,writeFileSync,readdirSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {spawnSync} from 'node:child_process';
import {hosts} from '../../../packages/installer/bin/hosts.mjs';
import {guide} from '../../../packages/installer/bin/guidance.mjs';
const cli=fileURLToPath(new URL('../../../packages/installer/bin/install.mjs',import.meta.url));
function fixture(t){
  const home=mkdtempSync(path.join(tmpdir(),'guide-'));
  t.after(()=>rmSync(home,{recursive:true,force:true}));
  const profile=path.join(home,'.workbuddy');
  const run=(...args)=>spawnSync(process.execPath,[cli,...args],{encoding:'utf8',env:{...process.env,
    HOME:home,USERPROFILE:home,WORKBUDDY_CONFIG_DIR:profile,LC_ALL:'zh_CN.UTF-8',CODEBUDDY_DISABLE_PLUGIN_INSTALLS:'1'}});
  return {run,profile,home};
}
test('all native guides are read-only and contain editor checks in both languages',t=>{
  const {run,home}=fixture(t);
  for(const host of hosts){
    const r=run('--guide','--host',host);
    assert.equal(r.status,0,r.stderr);
    assert.ok(r.stdout.includes('--host '+host+'\n'));
    for (const line of guide(host,false).split('\n')) assert.ok(r.stdout.includes(line),host);
    assert.match(guide(host,true),/A1/);
  }
  assert.match(guide('doubao'),/无需解压/);
  assert.match(guide('qwen'),/专家套件/);
  assert.match(guide('hermes'),/Reload desktop plugins/);
  assert.deepEqual(readdirSync(home),[]);
});
test('registration check requires an enabled matching source and never claims editor verification',t=>{
  const {run,home,profile}=fixture(t);
  const check=()=>run('--host','workbuddy','--check');
  const empty=check();
  assert.equal(empty.status,1);assert.equal(JSON.parse(empty.stdout).registered,false);
  assert.deepEqual(readdirSync(home),[]);
  const version=run('--version').stdout.trim();
  const target=path.join(home,'.officesdk/workbuddy/marketplace'), installPath=path.join(target,'plugins/officesdk');
  const write=(file,data)=>{mkdirSync(path.dirname(file),{recursive:true});writeFileSync(file,JSON.stringify(data))};
  write(path.join(profile,'plugins/known_marketplaces.json'),{officesdk:{installLocation:target}});
  write(path.join(profile,'plugins/installed_plugins.json'),{plugins:{'officesdk@officesdk':[{scope:'user',version,installPath}]}});
  const office=process.platform==='win32'?{type:'stdio',command:process.execPath,args:[path.join(installPath,'src/mcp.mjs')]}:{type:'http',url:'http://127.0.0.1:3000/mcp'};
  write(path.join(installPath,'src/mcp.mjs'),{});
  write(path.join(installPath,'.workbuddy-plugin/plugin.json'),{name:'officesdk',version,mcpServers:{office}});
  assert.equal(check().status,1);
  write(path.join(profile,'settings.json'),{enabledPlugins:{'officesdk@officesdk':true}});
  const result=check(), value=JSON.parse(result.stdout);
  assert.equal(result.status,0);assert.equal(value.registered,true);assert.equal(value.editorVerified,false);
  assert.match(value.next,/A1/);
  assert.notEqual(run('--host','workbuddy','--check','--guide').status,0);
});
