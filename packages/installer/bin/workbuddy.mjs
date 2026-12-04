import fs from 'node:fs/promises';
import os from 'node:os';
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
export async function checkChatInstall(target, version) {
  if (!/^(1|true)$/i.test(process.env.CODEBUDDY_DISABLE_PLUGIN_INSTALLS || '')) return false;
  const profile=process.env.WORKBUDDY_CONFIG_DIR || path.join(os.homedir(),'.workbuddy');
  const read=async file=>JSON.parse(await fs.readFile(file,'utf8').catch(error=>{if(error.code==='ENOENT')return '{}';throw error;}));
  const registry=await read(path.join(profile,'plugins/installed_plugins.json'));
  const preferences=await read(path.join(profile,'settings.json'));
  const record=registry.plugins?.[plugin]?.find(row=>row.scope==='user' && row.version===version);
  if(record?.installPath && preferences.enabledPlugins?.[plugin]===true){
    const manifest=await read(path.join(record.installPath,'.workbuddy-plugin/plugin.json'));
    const source=await read(path.join(target,relativePlugin,'.workbuddy-plugin/plugin.json'));
    if(manifest.name===market && manifest.version===version && source.version===version &&
       manifest.mcpServers?.office?.type==='http' && source.mcpServers?.office?.url===manifest.mcpServers.office.url){
      await run(process.execPath,[path.join(target,relativePlugin,'src/ensure-service.mjs')],{timeout:10000});
      console.log('OfficeSDK '+version+' is already enabled in WorkBuddy and the editor is ready. Open a new chat to load its tools.');
      return true;
    }
  }
  throw Error('WorkBuddy has disabled plugin installation in this chat. Run npx --yes @officesdk/officesdk-plugin@'+version+' --host workbuddy in your desktop terminal, then reopen WorkBuddy. 当前对话限制安装插件，请在系统终端执行上述命令，然后重新打开 WorkBuddy。');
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
  const key=await fs.readFile(keyPath,'utf8');
  const header=createHmac('sha256',key).update('workbuddy-mcp-http-v1').digest('hex');
  entry.mcpServers.office={type:'http',url:'http://127.0.0.1:'+settings.port+'/mcp',headers:{Authorization:'Bearer '+header},defer_loading:false};
  // Persist the Node executable selected by the installer; GUI sessions need not inherit PATH.
  const hooksFile=path.join(staging,'hooks/hooks.json');
  const hooks=JSON.parse(await fs.readFile(hooksFile,'utf8'));
  const shellQuote=value=>"'"+value.replaceAll("'","'\\''")+"'";
  const start={type:'command',command:shellQuote(process.execPath)+' '+shellQuote(path.join(target,relativePlugin,'src/ensure-service.mjs')),timeout:10};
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
export async function marketManager(target) {
  const home=os.homedir();
  const profile=process.env.WORKBUDDY_CONFIG_DIR || path.join(home,'.workbuddy');
  const cli='Contents/Resources/app.asar.unpacked/cli/dist/codebuddy-lite-wb.mjs';
  const candidates=[path.join(home,'Applications/WorkBuddy.app',cli),path.join('/Applications/WorkBuddy.app',cli)];
  let entry;
  for(const option of candidates)if(await fs.access(option).then(()=>true,()=>false)){entry=option;break;}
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
  let added=false,installed=false,disabled=false,enabled=false;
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
      await run(process.execPath,[path.join(target,relativePlugin,'src/ensure-service.mjs')],{timeout:10000});
      if(legacy){await manage('disable',legacy.id,'--scope','user');disabled=true;}
    },
    async rollback() {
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
