#!/usr/bin/env node
import { readFileSync } from 'node:fs';
import { dshCommand } from './desktop.mjs';
import { parseArgs } from 'node:util';
import { spawnSync } from 'node:child_process';
import { chooseHost, parentExecutables, hosts } from './hosts.mjs';

import { guide, verification, terminal, installerCommand, english, hostPrerequisite } from './guidance.mjs';

const readJson = path => JSON.parse(readFileSync(new URL(path, import.meta.url), 'utf8'));
const { version } = readJson('../package.json');
const routes = readJson('../routes.json');

async function run() {
  const { values } = parseArgs({ options: {
    guide: {type:'boolean'}, check:{type:'boolean'}, host: { type: 'string' }, version: { type: 'boolean' }, help: { type: 'boolean' },
    'dry-run': { type: 'boolean' }, 'asset-dir': {type:'string'}, project:{type:'string'}, 'user-data-dir':{type:'string'}, 'extensions-dir':{type:'string'}
  }});
  if (values.version) return console.log(version);
  if (values.help) return console.log('officesdk-plugin [--host <name>] [--dry-run | --guide | --check (dsh, workbuddy)]\n' + hosts.join(', '));
  const host = chooseHost(values.host, process.env, values.host || process.env.OFFICESDK_HOST ? [] : parentExecutables());
  if ([values.guide,values.check,values['dry-run']].filter(Boolean).length > 1)
    throw Error('Choose one of --guide, --check or --dry-run.');
  const requirement=hostPrerequisite(host);
  if (requirement && !values.check && !values['dry-run']) console.error(requirement);
  if (values.guide) {
    console.log(english?'Guide only. Nothing was installed.':'仅显示安装指南，未执行安装。');
    const [step, verify] = guide(host,english).split('\n');
    const prepareFirst=['dsh','cursor','grok'].includes(host);
    if (prepareFirst) console.log(step);
    if (!values['asset-dir']) console.log(terminal(english)+'\n'+installerCommand(host,version));
    if (!prepareFirst) console.log(step);
    return console.log(verify);
  }
  if (values.check) {
    if(host==='dsh'){
      const {checkDsh,advice}=await import('./dsh-check.mjs');
      const result=checkDsh();
      console.log(JSON.stringify({...result,next:advice(result.status,english)}));
      if(result.status!=='configured')process.exitCode=1;
      return;
    }
    if (host !== 'workbuddy') throw Error('--check supports DSH and WorkBuddy. Use --guide for other clients.');
    const { workBuddyRegistered } = await import('./workbuddy.mjs');
    const registered = await workBuddyRegistered(version);
    console.log(JSON.stringify({host,version,registered,editorVerified:false,
      next:registered?verification(english):guide(host,english)}));
    if(!registered) process.exitCode=1;
    return;
  }
  const route = routes[host];
  if (!route) throw Error('OfficeSDK ' + version + ' has no verified installation package for ' + host + '.');
  const platform = process.platform + '-' + process.arch;
  if (route.platforms && !route.platforms.includes(platform)) throw Error('OfficeSDK '+version+' has no '+host+' release for '+platform);
  if(route.kind==='personal-import') {
    if(values['dry-run'])return console.log(JSON.stringify({host,version,asset:route.asset,platform}));
    const {preparePersonalImports}=await import('./personal.mjs');
    const {installPersonalHost}=await import('./personal-hosts.mjs');
    const result=await installPersonalHost(host,await preparePersonalImports({assets:values['asset-dir'],hosts:[host]}));
    console.log(JSON.stringify(result));
    if (result.status === 'awaiting-native-import') {
      console.log((english?'Awaiting import. Select this ZIP':'待导入，尚未完成安装。请选择此 ZIP')+'\n'+result.importFile);
    }
    if(result.status==='awaiting-market-activation')console.log(english?'Waiting for activation in Kimi.':'已登记到 Kimi 个人插件页，等待启用。');
    console.log(result.status==='installed'?verification(english):guide(host,english));
    return;
  }
  if(['codex-market','zcode-market','workbuddy-market','file-host','vsix'].includes(route.kind)) {
    if(values['dry-run'])return console.log(JSON.stringify({host,version,asset:route.asset,sha256:route.sha256,platform}));
    if(route.kind==='vsix'){
      const {installExtension}=await import('./ide.mjs');
      await installExtension({host,route,version,values});
      return console.log(verification(english));
    }
    const {installFileHost}=await import('./file-host.mjs');
    await installFileHost({host,route,version,assetDir:values['asset-dir'],project:values.project});
    return console.log(verification(english));
  }
  if (route.kind !== 'dsh-npm') throw Error('Unknown native installer: ' + route.kind);
  const spec = route.package + '@' + version;
  let installTarget=spec;
  if(values['asset-dir']&&!values['dry-run']) {
    const {assetBytes}=await import('./file-host.mjs');
    const fs=await import('node:fs/promises');
    const {homedir}=await import('node:os');
    const path=await import('node:path');
    const bytes=await assetBytes(route,version,values['asset-dir']);
    const folder=path.join(homedir(),'.officesdk','installer',route.sha256);
    await fs.mkdir(folder,{recursive:true,mode:0o700});
    installTarget=path.join(folder,route.asset);
    const scratch=await fs.mkdtemp(path.join(folder,'.staging-'));
    try {
      const staged=path.join(scratch,'release.tgz');
      await fs.writeFile(staged,bytes);
      await fs.rename(staged,installTarget);
    } finally { await fs.rm(scratch,{recursive:true,force:true}); }
  }
  const args = ['plugin', '--profile', 'desktop', 'add', installTarget];
  if (values['dry-run']) return console.log(JSON.stringify({host, version, platform, command: 'dsh', args}));
  try {
    const command = dshCommand(args);
    const result = spawnSync(command.file, command.args, {stdio:'inherit',shell:false,windowsHide:true,
      windowsVerbatimArguments:command.windowsVerbatimArguments,env:{...process.env,...command.env}});
    if (result.error) throw Error('Could not run the DeepSeek Harness CLI: ' + result.error.message);
    if (result.status !== 0) throw Error('DeepSeek Harness did not finish installation (exit ' + (result.status ?? result.signal) + ').');
  } catch (error) {
    const retry = values['asset-dir'] ? '' : '\n'+installerCommand(host,version);
    throw Error(error.message+'\n'+terminal(english)+' '+guide(host,english).split('\n')[0]+retry);
  }
  console.log((english?'Reopen DeepSeek Harness and confirm OfficeSDK is enabled in Plugins.':'重开 DeepSeek Harness，在「插件」中确认 OfficeSDK 已启用。')+'\n'+verification(english));
}
try { await run(); } catch (error) { console.error(error.message); process.exitCode = 1; }
