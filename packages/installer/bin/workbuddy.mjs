import fs from 'node:fs/promises';
import {resourceFile} from './desktop.mjs';
import os from 'node:os';
import {terminal, verification, english} from './guidance.mjs';
import path from 'node:path';
import net from 'node:net';
import {createHmac, randomBytes} from 'node:crypto';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

const run=promisify(execFile);
const market='officesdk';
const plugin='officesdk@'+market;
const relativePlugin='plugins/officesdk';
async function closePreviousService(port) {
  const data=process.env.OFFICESDK_WORKBUDDY_DATA||path.join(os.homedir(),'.officesdk/workbuddy/state');
  const key=await fs.readFile(path.join(data,'connector.key'),'utf8').catch(error=>{if(error.code==='ENOENT')return null;throw error;});
  if(!key)return;
  const request=tool=>fetch('http://127.0.0.1:'+port+'/rpc',{method:'POST',redirect:'error',
    headers:{'Content-Type':'application/json',Authorization:'Bearer '+key},body:JSON.stringify({tool,args:{}}),signal:AbortSignal.timeout(3000)});
  const status=await request('office_status').catch(error=>{if(error.cause?.code==='ECONNREFUSED')return null;throw error;});
  if(!status)return;
  if(!status.ok||!(await status.json()).version)throw Error('Could not identify the running WorkBuddy editor service');
  const response=await request('_shutdown');
  const result=await response.json();
  if(!response.ok||!result.stopping)throw Error(result.error||'Save and close the open WorkBuddy editor before updating');
  for(let i=0;i<30;i++){
    await new Promise(resolve=>setTimeout(resolve,100));
    try {const running=await request('office_status');await running.body?.cancel();}
    catch(error){if(error.cause?.code==='ECONNREFUSED')return;throw error;}
  }
  throw Error('WorkBuddy has not finished closing the previous editor service');
}
function stateDirectory() {
  return process.env.OFFICESDK_WORKBUDDY_DATA || path.join(os.homedir(),'.officesdk/workbuddy/state');
}
export function matchesWorkBuddyTransport(installed, source, target, platform=process.platform) {
  if (!installed || !source) return false;
  if (platform !== 'win32') return installed.type==='http' && source.type==='http' &&
    typeof source.url==='string' && source.url===installed.url;
  const entry=path.win32.join(target,relativePlugin,'src/mcp.mjs');
  return installed.type==='stdio' && source.type==='stdio' && typeof source.command==='string' && path.win32.isAbsolute(source.command) &&
    installed.command===source.command && [source,installed].every(server =>
      Array.isArray(server.args) && server.args.length===1 && server.args[0]===entry);
}
async function registeredEntry(profile,target,version) {
  const read=async file=>JSON.parse(await fs.readFile(file,'utf8').catch(error=>{if(error.code==='ENOENT')return '{}';throw error;}));
  const [registry,preferences,markets]=await Promise.all(['plugins/installed_plugins.json','settings.json','plugins/known_marketplaces.json']
    .map(file=>read(path.join(profile,file))));
  const local=markets[market];
  if(!local || (local.source?.path!==target && local.installLocation!==target))return false;
  const record=registry.plugins?.[plugin]?.find(row=>row.scope==='user' && row.version===version);
  if(!record?.installPath || preferences.enabledPlugins?.[plugin]!==true)return false;
  const [manifest,source]=await Promise.all([record.installPath,path.join(target,relativePlugin)]
    .map(dir=>read(path.join(dir,'.workbuddy-plugin/plugin.json'))));
  if(manifest.name!==market || source.name!==market || manifest.version!==version || source.version!==version ||
     !matchesWorkBuddyTransport(manifest.mcpServers?.office,source.mcpServers?.office,target))return false;
  if(process.platform==='win32'){
    const {command,args}=manifest.mcpServers.office;
    if(!await Promise.all([command,args[0]].map(file=>fs.stat(file).then(s=>s.isFile(),()=>false))).then(ok=>ok.every(Boolean)))return false;
  }
  return true;
}
// WorkBuddy can provide npm only to its own chat. Keep the temporary PATH change
// inside the command the user chooses to run in a separate PowerShell window.
export function windowsInstallCommand(node, version, assetDir) {
  const quote=s=>"'"+s.replaceAll("'","''")+"'";
  const dir=path.win32.dirname(node);
  if((assetDir && /[\r\n]/.test(assetDir))||!path.win32.isAbsolute(node)||/[;\r\n]/.test(dir)||!/^\d+\.\d+\.\d+(?:-[a-zA-Z0-9.-]+)?$/.test(version))return;
  // WorkBuddy can insert whitespace into long terminal output. Emit each
  // directory once and use the same literal for PATH and the executable.
  if(assetDir && !path.win32.isAbsolute(assetDir))return;
  const assets=assetDir ? '$assets='+quote(assetDir)+'; ' : '';
  const args=assetDir ? '--package="$assets\\officesdk-officesdk-plugin-'+version+'.tgz" officesdk-plugin --asset-dir $assets' :
    '@officesdk/officesdk-plugin@'+version;
  return '& { $nodeDir='+quote(dir)+'; '+assets+"$oldPath=$env:Path; try { $env:Path=$nodeDir+';'+$oldPath; "+
    '& "$nodeDir\\npx.cmd" --yes '+args+' --host workbuddy } finally { $env:Path=$oldPath } }';
}
export function workBuddyRegistered(version) {
  return registeredEntry(process.env.WORKBUDDY_CONFIG_DIR || path.join(os.homedir(),'.workbuddy'),
    path.join(os.homedir(),'.officesdk/workbuddy/marketplace'),version);
}
export async function checkChatInstall(target, version, localAssets=false) {
  if (!/^(1|true)$/i.test(process.env.CODEBUDDY_DISABLE_PLUGIN_INSTALLS || '')) return false;
  const profile=process.env.WORKBUDDY_CONFIG_DIR || path.join(os.homedir(),'.workbuddy');
  if(await registeredEntry(profile,target,version)){
    await run(process.execPath,[path.join(target,relativePlugin,'src/ensure-service.mjs')],{timeout:15000});
    console.log('WorkBuddy already lists OfficeSDK '+version+' as enabled. No new installation was performed. Open a new chat to verify the OfficeSDK editor. 检测到已有登记，本次未重新安装。请在新对话中核对右侧 OfficeSDK 编辑器。');
    return true;
  }
  const copy=english?'Paste the following line and press Enter.':'复制下一行，粘贴并按回车。';
  let next=localAssets ? (english?'Run the same local installer.':'运行同一份本地安装包。') :
    copy+'\n'+(process.platform==='win32'?'npx.cmd':'npx')+' --yes @officesdk/officesdk-plugin@'+version+' --host workbuddy';
  if(process.platform!=='win32' && typeof localAssets==='string'){
    const dir=path.resolve(localAssets), file=path.join(dir,'officesdk-officesdk-plugin-'+version+'.tgz');
    const quote=value=>"'"+value.replaceAll("'","'\\''")+"'";
    if(!/[\r\n]/.test(dir) && await fs.stat(file).then(s=>s.isFile(),()=>false))
      next=copy+'\nnpx --yes --package='+quote(file)+' officesdk-plugin --asset-dir '+quote(dir)+' --host workbuddy';
  }
  if(process.platform==='win32'){
    const dir=typeof localAssets==='string'?path.resolve(localAssets):undefined;
    const exists=async file=>fs.stat(file).then(s=>s.isFile(),()=>false);
    const havePackage=!localAssets || (dir && await exists(path.join(dir,'officesdk-officesdk-plugin-'+version+'.tgz')));
    const command=havePackage && await exists(path.join(path.dirname(process.execPath),'npx.cmd')) &&
      windowsInstallCommand(process.execPath,version,dir);
    if(command)next=copy+'\n'+command;
  }
  throw Error('OfficeSDK '+version+' was not installed. WorkBuddy has disabled plugin installation in this chat. 当前对话禁止安装插件，本次未安装。\n1. '+terminal(english)+' '+next+
    '\n2. '+(english?'Wait for registration before reopening WorkBuddy. If blocked by organization policy, ask your administrator.':
    '看到「已完成插件登记」后，保存工作并完全退出再重开 WorkBuddy。如组织策略仍禁止安装，请联系管理员。')+
    '\n3. '+verification(english));
}
export async function prepareMarket(staging,target,settings,version) {
  // Let the host launch its own transport. The service is local to the user's
  // profile and survives the end of a chat while an Office tab is open.
  if(!settings.port) {
    const socket=net.createServer();
    await new Promise((resolve,reject)=>socket.once('error',reject).listen(0,'127.0.0.1',resolve));
    settings.port=socket.address().port;
    await new Promise(resolve=>socket.close(resolve));
  }
  if(!Number.isInteger(settings.port)||settings.port<1024||settings.port>65535)throw Error('Invalid WorkBuddy editor port');
  const installed=path.join(target,relativePlugin,'package.json');
  const prior=await fs.readFile(installed,'utf8').then(JSON.parse).catch(error=>{if(error.code==='ENOENT')return null;throw error;});
  if(prior&&prior.version!==version)await closePreviousService(settings.port);
  const entry=JSON.parse(await fs.readFile(path.join(staging,'.workbuddy-plugin/plugin.json')));
  const state=stateDirectory();
  await fs.mkdir(state,{recursive:true,mode:0o700});
  const keyPath=path.join(state,'connector.key');
  try {await fs.writeFile(keyPath,randomBytes(32).toString('hex'),{flag:'wx',mode:0o600});}
  catch(error){if(error.code!=='EEXIST')throw error;}
  // WorkBuddy catalogs panel tools before SessionStart. A stopped HTTP service
  // would otherwise leave a new Windows session with no editor or file card.
  if (process.platform === 'win32') {
    entry.mcpServers.office = {type:'stdio',command:process.execPath,
      args:[path.join(target,relativePlugin,'src/mcp.mjs')],defer_loading:false};
  } else {
    const key=await fs.readFile(keyPath,'utf8');
    const header=createHmac('sha256',key).update('workbuddy-mcp-http-v1').digest('hex');
    entry.mcpServers.office={type:'http',url:'http://127.0.0.1:'+settings.port+'/mcp',headers:{Authorization:'Bearer '+header},defer_loading:false};
  }
  // Persist the Node executable selected by the installer; GUI sessions need not inherit PATH.
  const hooksFile=path.join(staging,'hooks/hooks.json');
  const hooks=JSON.parse(await fs.readFile(hooksFile,'utf8'));
  const shellQuote=value=>"'"+value.replaceAll("'","'\\''")+"'";
  const start={type:'command',command:shellQuote(process.execPath)+' '+shellQuote(path.join(target,relativePlugin,'src/ensure-service.mjs')),timeout:10};
  if (process.platform === 'win32') {
    const python = resourceFile('WorkBuddy','vendor/python/python.exe');
    if (python) settings.python = python;
    else delete settings.python;
    // Session hooks run in a shell, so encode literal paths for PowerShell instead of interpolating them into cmd.
    const literal = value => "'" + value.replaceAll("'","''") + "'";
    const command = script => 'powershell.exe -NoProfile -NonInteractive -EncodedCommand '+Buffer.from(script,'utf16le').toString('base64');
    const node = literal(process.execPath);
    const startup = literal('"'+path.join(target,relativePlugin,'src/ensure-service.mjs')+'"');
    // A detached editor must not retain the host's hook pipes. Wait only for the startup probe.
    start.command = command("$ErrorActionPreference='Stop'; $p=Start-Process -FilePath "+node+
      " -ArgumentList "+startup+" -WindowStyle Hidden -PassThru; $p.WaitForExit(); exit $p.ExitCode");
    const context = literal(path.join(target,relativePlugin,'hooks/office-context.mjs'));
    hooks.hooks.UserPromptSubmit[0].hooks[0].command = command(
      '[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false); & '+node+' '+context+'; exit $LASTEXITCODE');
  }
  hooks.hooks.SessionStart=[{hooks:[start]}];
  await fs.writeFile(hooksFile,JSON.stringify(hooks,null,2)+'\n');
  await fs.writeFile(path.join(staging,'.workbuddy-plugin/plugin.json'),JSON.stringify(entry,null,2)+'\n');
  await fs.chmod(path.join(staging,'.workbuddy-plugin/plugin.json'),0o600);
  const marketDir=staging+'-market';
  await fs.mkdir(path.join(marketDir,'plugins'),{recursive:true});
  await fs.mkdir(path.join(marketDir,'.workbuddy-plugin'));
  await fs.writeFile(path.join(marketDir,'.workbuddy-plugin/marketplace.json'),JSON.stringify({name:market,owner:{name:'OfficeSDK'},plugins:[{name:entry.name,source:'./'+relativePlugin,description:entry.description,version}]},null,2)+'\n');
  await fs.rename(staging,path.join(marketDir,relativePlugin));
  await fs.rename(marketDir,staging);
}
// WorkBuddy keys the cache by version. A local rebuild can have the same
// version but different skills and editor code. Leave host markers, settings
// and all files not shipped in the installed package untouched.
export async function refreshWorkBuddyCache(profile,target,version) {
  const registry=JSON.parse(await fs.readFile(path.join(profile,'plugins/installed_plugins.json'),'utf8'));
  const record=registry.plugins?.[plugin]?.find(row=>row.scope==='user' && row.version===version);
  const cache=path.join(profile,'plugins/cache',market,market,version);
  const source=path.join(target,relativePlugin);
  const expected=path.join(await fs.realpath(profile),'plugins/cache',market,market,version);
  if(!/^\d+\.\d+\.\d+(?:-[\w.-]+)?$/.test(version) || record?.installPath!==cache ||
     await fs.realpath(cache)!==expected)throw Error('Unexpected WorkBuddy OfficeSDK cache path.');
  const changes=[];
  async function check(dir) {
    const dst=path.join(cache,dir);
    const info=await fs.lstat(dst).catch(error=>{if(error.code!=='ENOENT')throw error;});
    if(info && !info.isDirectory())throw Error('Unexpected WorkBuddy cache directory: '+dir);
    for(const item of await fs.readdir(path.join(source,dir),{withFileTypes:true})){
      const rel=path.join(dir,item.name);
      if(item.isDirectory()){await check(rel);continue;}
      if(!item.isFile())throw Error('Unexpected OfficeSDK package entry: '+rel);
      const file=path.join(cache,rel),src=path.join(source,rel);
      const prior=await fs.lstat(file).catch(error=>{if(error.code!=='ENOENT')throw error;});
      if(prior && !prior.isFile())throw Error('Unexpected WorkBuddy cache file: '+rel);
      const data=await fs.readFile(src),old=prior && await fs.readFile(file);
      if(!old?.equals(data))changes.push({file,data,old,mode:(await fs.stat(src)).mode,previous:prior?.mode});
    }
  }
  for(const item of await fs.readdir(source,{withFileTypes:true})) {
    if(item.isDirectory() && ['src','skills','web','vendor','bin','hooks'].includes(item.name))await check(item.name);
  }
  async function replace(file,bytes,mode) {
    if(!bytes)return fs.unlink(file);
    await fs.mkdir(path.dirname(file),{recursive:true});
    const tmp=file+'.tmp-'+randomBytes(8).toString('hex');
    try {
      await fs.writeFile(tmp,bytes,{flag:'wx',mode:mode & 0o777});
      await fs.rename(tmp,file);
    } finally { await fs.rm(tmp,{force:true}); }
  }
  const done=[];
  const rollback=async()=>{for(const c of done.reverse())await replace(c.file,c.old,c.previous);};
  try {
    for(const c of changes){
      await replace(c.file,c.data,c.mode);
      done.push(c);
      if(!(await fs.readFile(c.file)).equals(c.data))throw Error('WorkBuddy OfficeSDK file did not update.');
    }
  } catch(error){await rollback();throw error;}
  return {count:done.length,rollback};
}

export async function marketManager(target) {
  const home=os.homedir();
  const profile=process.env.WORKBUDDY_CONFIG_DIR || path.join(home,'.workbuddy');
  const entry=resourceFile('WorkBuddy','app.asar.unpacked/cli/dist/codebuddy-lite-wb.mjs');
  if(!entry)throw Error('WorkBuddy is required to register the native plugin');
  async function manage(...args) {
    const {stdout}=await run(process.execPath,[entry,'plugin',...args],{cwd:path.dirname(target),timeout:65000,maxBuffer:4*1024*1024,
      env:{...process.env,CODEBUDDY_CONFIG_DIR:profile,WORKBUDDY_CONFIG_DIR:profile,NO_COLOR:'1'}});
    return stdout;
  }
  async function list(){return JSON.parse(await manage('list','--json'));}
  const markets=JSON.parse(await fs.readFile(path.join(profile,'plugins/known_marketplaces.json'),'utf8').catch(e=>{if(e.code==='ENOENT')return '{}';throw e;}));
  const record=markets[market];
  if(record && record.source?.path!==target && record.installLocation!==target)throw Error('WorkBuddy already has a different marketplace named '+market);
  const before=(await list()).filter(r=>r.scope==='user');
  const old=before.find(r=>r.id===plugin);
  const legacy=before.find(r=>r.id==='officesdk@officesdk-workbuddy-local'&&r.enabled);
  if(before.some(r=>r.enabled&&r.id.startsWith('officesdk@')&&![plugin,'officesdk@officesdk-workbuddy-local'].includes(r.id)))throw Error('Another installed marketplace manages OfficeSDK in this WorkBuddy profile');
  let added=false,installed=false,disabled=false,enabled=false,refresh;
  return {
    async activate(version) {
      await manage('validate',path.join(target,relativePlugin));
      // A directory can still be registered on disk after the host stopped loading it.
      const marketReady=async()=>JSON.parse(await manage('marketplace','list')).some(item=>item.name===market);
      if(!record || !await marketReady()){
        await manage('marketplace','add',target);
        added=!record;
        if(!await marketReady())throw Error('WorkBuddy recorded the OfficeSDK directory but did not load its local plugin source. Check WorkBuddy plugin management for this profile and retry.');
      }
      if(!old){await manage('install',plugin,'--scope','user');installed=true;}
      else if(old.version!==version){await manage('marketplace','update',market);await manage('update',plugin,'--scope','user');}
      let rows=await list();
      if(rows.some(r=>r.id===plugin&&!r.enabled)){await manage('enable',plugin,'--scope','user');enabled=true;rows=await list();}
      const isActive=items=>items.some(r=>r.id===plugin&&r.scope==='user'&&r.enabled&&r.version===version);
      for(const delay of [250,750,1500]){
        if(isActive(rows))break;
        await new Promise(resolve=>setTimeout(resolve,delay));
        rows=await list();
      }
      if(!isActive(rows))throw Error('WorkBuddy loaded the OfficeSDK local source but did not confirm version '+version+' as enabled for this user.');
      if(!await registeredEntry(profile,target,version))throw Error('WorkBuddy registration does not match the OfficeSDK tool entry. Check the plugin source, runtime and enabled version.');
      if(old?.version===version){
        refresh=await refreshWorkBuddyCache(profile,target,version);
        if(refresh.count){
          const {port}=JSON.parse(await fs.readFile(path.join(path.dirname(target),'settings.json'),'utf8'));
          if(!Number.isInteger(port)||port<1024||port>65535)throw Error('Invalid WorkBuddy editor port');
          try {await closePreviousService(port);}
          catch(error){
            if(!/请先关闭 OfficeSDK 编辑页面|Save and close the open WorkBuddy editor/.test(error.message))throw error;
            await fs.writeFile(path.join(stateDirectory(),'.restart-when-idle'),version,{mode:0o600});
            console.warn('OfficeSDK files updated. Save and close open OfficeSDK tabs before restarting WorkBuddy. 编辑页仍在使用，保存并关闭后重启 WorkBuddy 加载新版本。');
          }
        }
      }
      await run(process.execPath,[path.join(target,relativePlugin,'src/ensure-service.mjs')],{timeout:15000});
      if(legacy){await manage('disable',legacy.id,'--scope','user');disabled=true;}
    },
    async rollback() {
      await refresh?.rollback();
      if(disabled)await manage('enable',legacy.id,'--scope','user');
      if(installed)await manage('uninstall',plugin,'--scope','user');
      else if(old) {
        if(enabled&&!old.enabled)await manage('disable',plugin,'--scope','user');
        if(old.version!==(await list()).find(r=>r.id===plugin)?.version){await manage('marketplace','update',market);await manage('update',plugin,'--scope','user');}
      }
      if(added)await manage('marketplace','remove',market);
    }
  };
}
