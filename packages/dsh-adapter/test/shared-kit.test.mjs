import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { EventEmitter } from 'node:events';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { SharedKit, hostEditorVersions, isShimoOfficeHost } from '../src/host/shared-kit.mjs';

test('only the identified Shimo Office host takes the managed Kit route', async t => {
  const root = await mkdtemp(join(tmpdir(), 'office-identity-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const agent = join(root, 'Resources', 'agent');
  await mkdir(agent, { recursive: true });
  const entry = join(agent, 'host.mjs'), exe = join(root, 'MacOS', 'Office');
  assert.equal(isShimoOfficeHost(undefined, entry, exe), false);
  await writeFile(join(agent, 'managed-plugins.json'), JSON.stringify({schema:1, plugins:[{groupId:'shimo-managed-officesdk'}]}));
  assert.equal(isShimoOfficeHost(undefined, entry, exe), true);
  assert.equal(isShimoOfficeHost(undefined, entry, join(root, 'elsewhere', 'node')), false);
  assert.equal(isShimoOfficeHost('shimo-office'), true);
  for (const host of ['dsh','codex','cursor','grok','hermes','workbuddy','zcode','antigravity','minimax','kimi','doubao','qwen']) {
    assert.equal(isShimoOfficeHost(host, entry, exe), false, host);
  }
});

test('the host retains the process; each new channel checks its own version and protocol', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'host-owned-kit-'));
  t.after(() => rm(dir,{recursive:true,force:true}));
  const pin = 'sha256-' + createHash('sha256').update('content').digest('base64');
  const manifest = { officeKit:{version:'1.2.3',protocol:'5'}, kit:{test:{files:{'dependency.js':{sha256:pin}}}} };
  const host = Object.assign(new EventEmitter(), { binary:join(dir,'runtime'), generation:1, pid:123, ready:async () => host.client });
  const connect = (kitVersion, protocolVersion='5') => {
    host.client = { ready:async () => ({ready:true,protocolVersion,kitVersion}) };
  };
  let editorReads = 0;
  const plugin = new SharedKit(host,{manifest,platform:'test',ensureEditor:async () => { editorReads++; }});
  connect('1.2.3');
  await assert.rejects(plugin.ready(), /dependency.js/);
  await writeFile(join(dir,'dependency.js'),'bad');
  await assert.rejects(plugin.ready(), /does not match/);
  await writeFile(join(dir,'dependency.js'),'content');
  assert.deepEqual(await Promise.all([plugin.ready(),plugin.ready()]), [host.client,host.client]);
  assert.equal(editorReads,1);
  await rm(join(dir,'dependency.js'));
  connect('1.2.4');
  assert.equal(await plugin.ready(),host.client);
  assert.equal(editorReads,2);
  for (const version of [undefined,{},'unknown']) {
    connect(version);
    await assert.rejects(plugin.ready(), /dependency.js/);
  }
  connect('1.2.4','6');
  await assert.rejects(plugin.ready(), /protocol/);
  let lost;
  plugin.on('down', event => { lost = event; });
  host.emit('down',{generation:1});
  assert.equal(lost.generation,1);
  assert.equal(plugin.suspend,undefined);
  plugin.stop();
  assert.equal(host.listenerCount('down'),0);
  await assert.rejects(plugin.ready(), /detached/);
  const absent = new SharedKit(undefined,{manifest,platform:'test'});
  await assert.rejects(absent.ready(), /宿主尚未提供编辑引擎/);
});

test('Shimo Office uses the editor packages in the supplied root, independent of the Kit process', async t => {
  const root = await mkdtemp(join(tmpdir(), 'shared-editor-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  assert.equal(hostEditorVersions(undefined, '0.3.0-rc.39'), undefined);
  assert.deepEqual(hostEditorVersions(root), {});
  await mkdir(join(root, 'writer'));
  await mkdir(join(root, 'ppt'));
  await writeFile(join(root, 'writer/package.json'), JSON.stringify({ name: '@shimo/sdk-writer', version: '0.1.3-rc.24' }));
  await writeFile(join(root, 'ppt/package.json'), JSON.stringify({ name: 'other', version: '1.0.0' }));
  assert.deepEqual(hostEditorVersions(root), { writer: '0.1.3-rc.24' });
  await writeFile(join(root, 'ppt/package.json'), JSON.stringify({ name: '@shimo/sdk-ppt', version: '0.1.1-rc.17' }));
  assert.deepEqual(hostEditorVersions(root), { writer: '0.1.3-rc.24', presentation: '0.1.1-rc.17' });
  assert.deepEqual(hostEditorVersions(root, '0.3.0-rc.33'), { version: '0.3.0-rc.33' });
});

test('a shared channel without a host-side verifier checks saved files before releasing, only on the opted-in channel',async t=>{
  const dir=await mkdtemp(join(tmpdir(),'shared-kit-save-'));
  t.after(()=>rm(dir,{recursive:true,force:true}));
  const file=join(dir,'sample.docx');
  await writeFile(file,'incomplete');
  const channel=capabilities=>({ready:async()=>({ready:true,protocolVersion:'5',kitVersion:'1.2.4',capabilities})});
  const host={client:channel(['documentClose']),ready:async()=>host.client};
  const kit=new SharedKit(host,{manifest:{officeKit:{version:'1.2.3',protocol:'5'}},platform:'test'});
  await kit.ready();
  await assert.rejects(kit.verifySaved(file,'document'),/Cannot confirm/);
  host.client=channel(undefined);
  await kit.ready();
  assert.equal(kit.verifySaved,undefined);
  host.verifySaved=async()=>true;
  assert.equal(await kit.verifySaved(file,'document'),true);
  kit.stop();
});
