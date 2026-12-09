// Prepare personal-host import files against the exact same renderer as the native release.
// Run locally after extracting the packed npm installer. The host owns import and activation.
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {Readable} from 'node:stream';
import {execFileSync} from 'node:child_process';

const source=fileURLToPath(new URL('../personal/',import.meta.url));
const installer=fileURLToPath(new URL('../',import.meta.url));
const readJson=async f=>JSON.parse(await fs.readFile(f,'utf8'));
const load=async relative=>import(pathToFileURL(path.join(installer,relative)));
export async function preparePersonalImports({assets,destination,hosts}) {
  if(hosts?.length !== 1 || !['kimi','qwen','doubao'].includes(hosts[0]))throw Error('Select a supported personal host');
  // Verify the interpreter before downloading the renderer. Desktop sessions can have a different PATH.
  const windows = process.platform === 'win32';
  const candidates = windows ? [['python.exe'],['python3.exe'],['py.exe','-3']] : [['python3']];
  let python, launcher;
  for(const [program,...prefix] of candidates){
    try{
      const result = execFileSync(program,[...prefix,'-X','utf8','-IBc',
        'import os, sys, zipfile; __import__("msvcrt" if os.name=="nt" else "fcntl"); print(os.path.abspath(sys.executable)); sys.exit(sys.version_info < (3, 8))',
      ],{encoding:'utf8',windowsHide:true,timeout:10000,stdio:['ignore','pipe','pipe']}).trim();
      if(path.isAbsolute(result)){python=result;launcher=program;break;}
    }catch{/* Try the next installed Python launcher. */}
  }
  if(!python)throw Error('OfficeSDK for '+hosts[0]+' requires Python 3.8 or later. 安装后请在同一终端运行 '+(windows?'py -3':'python3')+' --version，再重新执行安装命令。');
  const {version}=await readJson(path.join(installer,'package.json'));
  const route=(await readJson(path.join(installer,'routes.json'))).hermes;
  const {assetBytes,prepareEngine}=await load('bin/file-host.mjs');
  const {extractTar}=await load('runtime/tar.mjs');
  const {acquireLease}=await load('runtime/lease.mjs');
  const archive=await assetBytes(route,version,assets);
  if(!route?.sha256)throw Error('Missing verified renderer for native imports');
  const scripts=['office.py','office-mcp.py','kimi-office-intent.py'];
  const hash=createHash('sha256').update(archive);
  for(const f of scripts)hash.update(await fs.readFile(path.join(source,f)));
  const runtimeId=hash.digest('hex');
  const relative='.officesdk/personal/versions/'+version+'-'+runtimeId.slice(0,16);
  const base=path.join(os.homedir(),'.officesdk/personal'),runtime=path.join(os.homedir(),relative);
  await fs.mkdir(path.dirname(runtime),{recursive:true,mode:0o700});
  const lock=await acquireLease(path.join(base,'.stage.lock'));
  const temp=await fs.mkdtemp(path.join(path.dirname(runtime),'.prepare-'));
  try{
    const engine=await prepareEngine();
    const current=await fs.readFile(path.join(runtime,'content.sha256'),'utf8').catch(e=>{if(e.code!=='ENOENT')throw e;return null;});
    if(current!==runtimeId){
      if(current!==null)throw Error('Existing runtime identity does not match its directory');
      const staging=path.join(temp,'runtime');
      await extractTar(Readable.from([archive]),path.join(staging,'editor'),{gzip:true,strip:'package'});
      if((await readJson(path.join(staging,'editor/package.json'))).version!==version)throw Error('Renderer and import versions differ');
      for(const file of scripts)await fs.copyFile(path.join(source,file),path.join(staging,file));
      await fs.writeFile(path.join(staging,'content.sha256'),runtimeId);
      await fs.rename(staging,runtime);
    }
    const host = hosts[0], title = {kimi:'Kimi Work',qwen:'千问办公',doubao:'豆包工作'}[host];
    const profile=path.join(base,'profiles',host),settings=path.join(profile,'settings.json');
    await fs.mkdir(profile,{recursive:true,mode:0o700});
    const previous=await readJson(settings).catch(e=>{if(e.code!=='ENOENT')throw e;return {};});
    const workspace=previous.workspace??path.join(os.homedir(),'Documents','OfficeSDK '+title);
    await fs.mkdir(workspace,{recursive:true});
    const data={...previous,...engine,workspace,node:process.execPath};
    const staging=path.join(temp,host+'.json');
    await fs.writeFile(staging,JSON.stringify(data,null,2)+'\n',{mode:0o600});
    await fs.rename(staging,settings);
    // Previous clients may still have a live editor. Give each renderer build its own
    // service while preserving the user's workspace, file zoom and existing sessions.
    const service=path.join(profile,'services',path.basename(runtime));
    await fs.mkdir(service,{recursive:true,mode:0o700});
    await fs.mkdir(path.join(profile,'file-zoom'),{recursive:true,mode:0o700});
    for(const shared of ['settings.json','file-zoom']){
      const target=path.join('..','..',shared),link=path.join(service,shared);
      if(windows && shared==='settings.json'){
        // A regular file does not require Developer Mode or a privileged file symlink.
        const copy=path.join(temp,'service.json');
        await fs.copyFile(settings,copy);
        await fs.rename(copy,link);
        continue;
      }
      if(windows){
        const folder=path.join(profile,shared);
        try{await fs.symlink(folder,link,'junction');}
        catch(error){
          if(error.code!=='EEXIST'||!(await fs.lstat(link)).isSymbolicLink()||
            await fs.realpath(link)!==await fs.realpath(folder))throw error;
        }
        continue;
      }
      try{await fs.symlink(target,link);}
      catch(error){if(error.code!=='EEXIST'||await fs.readlink(link)!==target)throw error;}
    }
    destination??=path.join(base,'imports',version+'-'+runtimeId.slice(0,16),hosts.join('-'));
    await fs.mkdir(destination,{recursive:true,mode:0o700});
    execFileSync(python,['-X','utf8','-IB',path.join(source,'build-imports.py'),destination,relative,version,path.join(runtime,'editor/LICENSE'),'--hosts',...hosts],{stdio:'inherit',env:{...process.env,OFFICESDK_PY_LAUNCHER:launcher}});
    return {version,runtime:relative,rendererSHA256:route.sha256,prepared:hosts,destination,status:'awaiting-native-import'};
  }finally{try{await fs.rm(temp,{recursive:true,force:true});}finally{await lock.release();}}
}
