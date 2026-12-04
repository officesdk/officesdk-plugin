#!/usr/bin/env node
import { readFileSync, accessSync, constants } from 'node:fs';
import { parseArgs } from 'node:util';
import { spawnSync } from 'node:child_process';
import { chooseHost, parentExecutables, hosts } from './hosts.mjs';

const readJson = path => JSON.parse(readFileSync(new URL(path, import.meta.url), 'utf8'));
const { version } = readJson('../package.json');
const routes = readJson('../routes.json');

async function run() {
  const { values } = parseArgs({ options: {
    host: { type: 'string' }, version: { type: 'boolean' }, help: { type: 'boolean' },
    'dry-run': { type: 'boolean' }, 'asset-dir': {type:'string'}, project:{type:'string'}, 'user-data-dir':{type:'string'}, 'extensions-dir':{type:'string'}
  }});
  if (values.version) return console.log(version);
  if (values.help) return console.log('officesdk-plugin [--host <name>] [--dry-run]\n' + hosts.join(', '));
  const host = chooseHost(values.host, process.env, parentExecutables());
  const route = routes[host];
  if (!route) throw Error('OfficeSDK ' + version + ' has no verified installation package for ' + host + '.');
  if(route.kind==='personal-import') {
    const platform=process.platform+'-'+process.arch;
    if(!route.platforms.includes(platform))throw Error('Unsupported platform for '+host+': '+platform);
    if(values['dry-run'])return console.log(JSON.stringify({host,version,asset:route.asset,platform}));
    const {preparePersonalImports}=await import('./personal.mjs');
    const {installPersonalHost}=await import('./personal-hosts.mjs');
    const result=await installPersonalHost(host,await preparePersonalImports({assets:values['asset-dir'],hosts:[host]}));
    console.log(JSON.stringify(result));
    if(result.status==='awaiting-native-import')console.log(host==='qwen'?'千问办公 → 技能 · 扩展 → 专家套件 → 本地安装，选择上述 ZIP。':'豆包工作 → 插件 · 技能 → 上传个人插件，选择上述 ZIP。');
    if(result.status==='awaiting-market-activation')console.log('在 Kimi 的个人插件页更新并启用 OfficeSDK。');
    return;
  }
  if(['codex-market','zcode-market','workbuddy-market','file-host','vsix'].includes(route.kind)) {
    const platform=process.platform+'-'+process.arch;
    if(!route.platforms.includes(platform))throw Error('OfficeSDK '+version+' has no '+host+' release for '+platform);
    if(values['dry-run'])return console.log(JSON.stringify({host,version,asset:route.asset,sha256:route.sha256,platform}));
    if(route.kind==='vsix'){
      const {installExtension}=await import('./ide.mjs');
      return installExtension({host,route,version,values});
    }
    const {installFileHost}=await import('./file-host.mjs');
    return installFileHost({host,route,version,assetDir:values['asset-dir'],project:values.project});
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
  if (values['dry-run']) return console.log(JSON.stringify({host, version, command: 'dsh', args}));
  let command = 'dsh';
  if (process.platform === 'darwin') {
    const bundled = '/Applications/DeepSeek Harness.app/Contents/Resources/runtime/cli/bin/dsh';
    try { accessSync(bundled, constants.X_OK); command = bundled; } catch { /* use PATH */ }
  }
  const result = spawnSync(command, args, { stdio:'inherit', shell:false });
  if (result.error) throw Error('Could not run the DeepSeek Harness CLI: ' + result.error.message);
  if (result.status !== 0) throw Error('DeepSeek Harness did not finish installation (exit ' + (result.status ?? result.signal) + ').');
}
try { await run(); } catch (error) { console.error(error.message); process.exitCode = 1; }
