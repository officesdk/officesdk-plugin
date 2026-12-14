#!/usr/bin/env node
// Exercise the installed profile layout and host loader without changing DSH_HOME.
// node tooling/suite/check-dsh-upgrade.mjs <unpacked-candidate> <old-runtime> <new-runtime> [unpacked-previous]
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdir,readFile,mkdtemp,rm,symlink,unlink,writeFile} from 'node:fs/promises';
import {join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import {checkDsh} from '../../packages/installer/bin/dsh-check.mjs';

const [candidate,oldHost,newHost,previous]=process.argv.slice(2).map(p=>resolve(p));
if(!newHost)throw Error('Pass an unpacked candidate and two DSH runtime roots.');
const rc=fileURLToPath(new URL('./check-dsh-compatibility.mjs',import.meta.url));
execFileSync(process.execPath,[rc,candidate,oldHost,newHost],{stdio:'inherit'});
const home=await mkdtemp(join(tmpdir(),'officesdk-dsh-check-'));
try{
  const profile=join(home,'profiles','desktop'),modules=join(profile,'node_modules');
  const name='@officesdk/officesdk-plugin-dsh',plugin=join(modules,name);
  await mkdir(join(modules,'@officesdk'),{recursive:true});
  const enable=enabled=>writeFile(join(profile,'package.json'),JSON.stringify({dsh:{profile:{bundles:enabled?[name]:[]}}}));
  for(const root of [oldHost,newHost]){
    const host=createRequire(join(root,'package.json'));
    const boot=await import(pathToFileURL(host.resolve('@deepseek-ai/dsh-app-boot')));
    const runtime=boot.getDshRuntimeVersion();
    const check=()=>checkDsh({home,runtime});
    const mount=async path=>{
      const pkg=JSON.parse(await readFile(join(path,'package.json'),'utf8'));
      assert.equal(pkg.name,name);
      await symlink(path,plugin,'junction');
      const result=check();
      assert.equal(result.installed,pkg.version);
      assert.equal(result.compatible,!boot.evaluatePluginCompatibility(pkg));
      assert.equal(result.editorVerified,false);
      return result;
    };
    await enable(true);
    assert.equal(check().status,'not-installed');
    const before=previous?await mount(previous):undefined;
    if(before)await unlink(plugin);
    const active=await mount(candidate);
    assert.equal(active.status,'configured');
    await enable(false);
    assert.equal(check().status,'disabled');
    await enable(true);
    await unlink(plugin);
    if(before){
      assert.deepEqual(await mount(previous),before);
      await unlink(plugin);
    }
    console.log(JSON.stringify({runtime,oldStatus:before?.status,upgrade:active.status,restored:before?.status,scope:'profile simulation'}));
  }
}finally{await rm(home,{recursive:true,force:true});}
