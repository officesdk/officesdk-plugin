import fs from 'node:fs/promises';
import { desktopCli, nodePackageManager } from './desktop.mjs';
import path from 'node:path';
import os from 'node:os';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
const run=promisify(execFile);
export async function prepareMarket(staging,target,settings,version,project) {
  if(project) {
    const chosen=await fs.realpath(project);
    if(chosen===os.homedir()||chosen===path.parse(chosen).root||!(await fs.stat(chosen)).isDirectory())throw Error('Choose a document workspace for Codex');
    settings.workspace=chosen;
  }
  const finalRoot=path.join(target,'plugins/officesdk');
  const mcpFile=path.join(staging,'.mcp.json');
  const mcp=JSON.parse(await fs.readFile(mcpFile,'utf8'));
  Object.assign(mcp.mcpServers.officesdk,{command:process.execPath,args:[path.join(finalRoot,'server.mjs')],cwd:finalRoot});
  await fs.writeFile(mcpFile,JSON.stringify(mcp,null,2)+'\n');
  const recipe=path.join(staging,'assembly');
  const [npm, ...prefix] = nodePackageManager();
  await run(npm,[...prefix,'ci','--ignore-scripts','--no-audit','--no-fund','--registry=https://registry.npmjs.org'],{cwd:recipe,timeout:150000});
  await run(process.execPath,[path.join(recipe,'assemble.mjs'),settings.editor],{cwd:recipe,timeout:120000,maxBuffer:2097152});
  await fs.rm(recipe,{recursive:true});
  const wrapper=staging+'-market';
  await fs.mkdir(path.join(wrapper,'.agents/plugins'),{recursive:true});
  await fs.mkdir(path.join(wrapper,'plugins'));
  const entry={name:'officesdk',source:{source:'local',path:'./plugins/officesdk'},category:'Productivity',policy:{installation:'AVAILABLE',authentication:'ON_INSTALL'}};
  await fs.writeFile(path.join(wrapper,'.agents/plugins/marketplace.json'),JSON.stringify({name:'officesdk',interface:{displayName:'OfficeSDK'},plugins:[entry]},null,2)+'\n');
  await fs.rename(staging,path.join(wrapper,'plugins/officesdk'));
  await fs.rename(wrapper,staging);
}
export async function marketManager(target) {
  const cli = desktopCli('Codex','codex','codex');
  const command = cli.endsWith('.js') ? process.execPath : cli;
  const prefix = cli.endsWith('.js') ? [cli] : [];
  async function manage(...args) {
    const {stdout}=await run(command,[...prefix,'plugin',...args,'--json'],{timeout:60000});
    return JSON.parse(stdout);
  }
  const known=(await manage('marketplace','list')).marketplaces;
  const existing=known.find(x=>x.name==='officesdk');
  if(existing && await fs.realpath(existing.root)!==await fs.realpath(target))throw Error('A different marketplace is registered as OfficeSDK');
  const own=async()=>(await manage('list','--marketplace','officesdk')).installed.find(x=>x.name==='officesdk');
  const previous=existing?await own():null;
  const oldMarket=known.find(x=>x.name==='officesdk-development');
  const local=oldMarket?(await manage('list','--marketplace',oldMarket.name)).installed.find(x=>x.name==='officesdk'&&x.enabled):null;
  let added=false,changed=false,removedLegacy=false;
  return {
    async activate(version) {
      if(!existing){await manage('marketplace','add',target);added=true;}
      // Refresh the host's cached manifest as well as the marketplace files on reinstall.
      await manage('add','officesdk@officesdk');changed=true;
      const current=await own();
      if(!current?.enabled||current.version!==version)throw Error('Codex did not enable OfficeSDK '+version);
      if(local){await manage('remove',local.pluginId);removedLegacy=true;}
    },
    async rollback() {
      if(removedLegacy)await manage('add',local.pluginId);
      if(changed){if(previous)await manage('add',previous.pluginId);else await manage('remove','officesdk@officesdk');}
      if(added)await manage('marketplace','remove','officesdk');
    }
  };
}
