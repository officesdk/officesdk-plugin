import fs from 'node:fs/promises';
import {resourceFile} from './desktop.mjs';
import path from 'node:path';
import os from 'node:os';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {assetBytes,prepareEngine} from './file-host.mjs';
const run=promisify(execFile);
async function optional(file) {try{return await fs.readFile(file,'utf8');}catch(e){if(e.code==='ENOENT')return;throw e;}}
async function put(file, bytes) {
  await fs.mkdir(path.dirname(file),{recursive:true});
  const tmp=await fs.mkdtemp(path.join(path.dirname(file),'.officesdk-write-'));
  try {const staged=path.join(tmp,'new');await fs.writeFile(staged,bytes,{mode:0o600});await fs.rename(staged,file);}
  finally{await fs.rm(tmp,{recursive:true,force:true});}
}
async function registerProject(project, folder, host) {
  const configFile=path.join(project,'.cursor','mcp.json'), rulesFile=path.join(project,'.cursor/rules/officesdk.mdc');
  const skillFile=path.join(os.homedir(),'.cursor/skills/officesdk/SKILL.md');
  const shim=path.join(os.homedir(),'.officesdk',host,'project-mcp.cjs');
  const config=JSON.parse(await optional(configFile)??'{}');
  const servers=config.mcpServers??={};
  if(!servers||typeof servers!=='object'||Array.isArray(servers))throw Error('Invalid Cursor mcpServers configuration');
  const previous=servers['OfficeSDK Project'];
  if(previous && !previous.args?.includes('--cursor-project'))throw Error('The OfficeSDK Project name is already in use in this project');
  const rule=await fs.readFile(path.join(folder,'cursor/office-tasks.mdc'),'utf8');
  const skill=(await fs.readFile(path.join(folder,'cursor/skills/officesdk/SKILL.md'),'utf8')).trimEnd()+
    '\n\nFor slide planning, review PPT Skill v1.0 at '+path.join(folder,'styles/shimo-pptx/SKILL.md')+
    '. Preserve this client’s native confirmation and delivery steps. Use basic live slides if advanced dependencies are unavailable.\n';
  const files=host==='cursor'?[[rulesFile,rule],[skillFile,skill]]:[[rulesFile,rule]];
  for(const [file,bytes] of files){
    const current=await optional(file);
    if(current && current!==bytes && !current.includes('OfficeSDK'))throw Error('An unrelated file already exists at '+file);
  }
  await put(shim,'require('+JSON.stringify(path.join(folder,'mcp.cjs'))+');\n');
  for(const [file,bytes] of files)await put(file,bytes);
  servers['OfficeSDK Project']={command:process.execPath,args:[shim,'--cursor-project',project],env:{OFFICESDK_IDE_HOST:host}};
  await put(configFile,JSON.stringify(config,null,2)+'\n');
}
export async function installExtension({host,route,version,values}) {
  const project=await fs.realpath(values.project||process.cwd());
  const projectEligible=project!==os.homedir() && project!==path.parse(project).root && (await fs.stat(project)).isDirectory();
  if(!projectEligible && (host==='cursor' || values.project))throw Error('Choose the target workspace using --project <directory>. 请在目标项目目录执行，或用 --project 指定项目路径。');
  const name=host==='cursor'?'cursor':'grok-build';
  const app=host==='cursor'?'Cursor':'Grok Build';
  // Launch the JS installer with the selected Node executable on Windows. The .cmd shim needs cmd.exe.
  const entry = process.platform === 'win32' && resourceFile(app,'app/out/cli.js');
  const command = entry ? process.execPath : resourceFile(app,'app/bin/'+name) || name;
  const root=path.resolve(values['extensions-dir']||path.join(os.homedir(),'.cursor/extensions'));
  const args=[...(entry?[entry]:[]),'--extensions-dir',root];
  if(values['user-data-dir'])args.push('--user-data-dir',path.resolve(values['user-data-dir']));
  const bytes=await assetBytes(route,version,values['asset-dir']);
  let tmp;
  const {acquireLease}=await import('../runtime/lease.mjs');
  const lock=await acquireLease(path.join(os.homedir(),'.officesdk','ide-install.lock'));
  try {
    tmp=await fs.mkdtemp(path.join(os.tmpdir(),'officesdk-vsix-'));
    await prepareEngine();
    const file=path.join(tmp,route.asset);
    await fs.writeFile(file,bytes);
    await run(command,[...args,'--install-extension',file,'--force'],{timeout:120000});
    const entries=JSON.parse(await fs.readFile(path.join(root,'extensions.json'),'utf8'));
    const entry=entries.find(row=>row.identifier?.id===route.name && row.version===version);
    if(!entry?.relativeLocation || path.basename(entry.relativeLocation)!==entry.relativeLocation)throw Error('The client did not register OfficeSDK '+version);
    const folder=path.join(root,entry.relativeLocation);
    const manifest=JSON.parse(await fs.readFile(path.join(folder,'package.json'),'utf8'));
    if(manifest.publisher+'.'+manifest.name!==route.name || manifest.version!==version)throw Error('Installed extension identity mismatch');
    if(projectEligible)await registerProject(project,folder,host);
    console.log('Installed OfficeSDK '+version+' for '+host+'. Reopen the workspace to activate the extension. 请重开同一项目以激活扩展。');
  } finally { try{if(tmp)await fs.rm(tmp,{recursive:true,force:true});}finally{await lock.release();} }
}
