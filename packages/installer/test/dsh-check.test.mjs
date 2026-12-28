import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,mkdir,readFile,writeFile,rm} from 'node:fs/promises';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {checkDsh,inDshRange} from '../bin/dsh-check.mjs';
const old='>=0.2.1-rc.3 <0.3.0-0',both=old+' || >=0.3.0-rc.1 <0.4.0-0';
test('bounds include prereleases and fail closed on unknown grammar',()=>{
  for(const version of ['0.2.1-rc.3','0.2.2-rc.5','0.3.0-rc.1','0.3.0-rc.10','0.3.1'])assert.equal(inDshRange(version,both),true);
  for(const version of ['0.2.1-rc.2','0.3.0-rc.0','0.4.0-alpha.1'])assert.equal(inDshRange(version,both),false);
  assert.equal(inDshRange('0.3.0-rc.1','^0.3'),null);
  assert.equal(inDshRange(null,both),null);
});
test('DSH 0.4 admission matches the current plugin, advertised capabilities and runtime peers',async()=>{
  const read=async name=>JSON.parse(await readFile(new URL('../../dsh-adapter/'+name+'.json',import.meta.url),'utf8'));
  const manifest=await read('package');
  const range=manifest.engines.dsh;
  assert.equal((await read('capabilities')).requires.dsh,range);
  for(const [name,peer] of Object.entries(manifest.peerDependencies)){
    if(name.startsWith('@deepseek-ai/dsh-'))assert.equal(peer,range,name);
  }
  for(const v of ['0.2.1-rc.3','0.3.0-rc.5','0.4.0-rc.1','0.4.0-rc.10','0.4.0','0.4.1'])assert.equal(inDshRange(v,range),true,v);
  for(const v of ['0.2.1-rc.2','0.3.0-rc.0','0.4.0-alpha.3','0.4.0-rc.0','0.5.0-rc.1','0.5.0','1.0.0'])assert.equal(inDshRange(v,range),false,v);
  assert.equal(inDshRange('0.4.0-rc.1',both),false);
});
test('an enabled but incompatible DSH plugin is never reported as running',async t=>{
  const home=await mkdtemp(join(tmpdir(),'dsh-check-'));
  t.after(()=>rm(home,{recursive:true,force:true}));
  const name='@officesdk/officesdk-plugin-dsh',dir=join(home,'profiles/desktop'),root=join(dir,'node_modules',name);
  const check=()=>checkDsh({home,runtime:'0.3.0-rc.1'});
  assert.equal(check().status,'profile-not-found');
  await mkdir(root,{recursive:true});
  const enable=on=>writeFile(join(dir,'package.json'),JSON.stringify({dsh:{profile:{bundles:on?[name]:[]}}}));
  await enable(true);
  assert.equal(check().status,'not-installed');
  const install=dsh=>writeFile(join(root,'package.json'),JSON.stringify({name,version:'1.0.10',engines:{dsh}}));
  await install(old);
  assert.equal(check().status,'incomplete');
  for(const f of check().missing){const path=join(root,f);await mkdir(join(path,'..'),{recursive:true});await writeFile(path,'test');}
  assert.equal(check().status,'incompatible');
  await install(both); await enable(false);
  assert.equal(check().status,'disabled');
  await enable(true);
  assert.equal(check().status,'configured');
  assert.equal(check().editorVerified,false);
  const folder=join(home,'plugins','officesdk','npm');
  await mkdir(folder,{recursive:true});
  await writeFile(join(folder,'desktop-upgrade.json'),JSON.stringify({target:'1.0.10',previous:'1.0.9',requires:old}));
  assert.deepEqual(check().previous,{version:'1.0.9',compatible:false});
  assert.deepEqual(checkDsh({home,runtime:'0.2.2-rc.5'}).previous.restoreArgs,['plugin','--profile','desktop','add',name+'@1.0.9']);
});
