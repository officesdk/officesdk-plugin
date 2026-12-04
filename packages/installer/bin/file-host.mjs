import fs from 'node:fs/promises';
import {createHash} from 'node:crypto';
import {Readable} from 'node:stream';
import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

async function readSettings(file) {
  try { return JSON.parse(await fs.readFile(file,'utf8')); }
  catch(error) { if(error.code==='ENOENT')return {}; throw error; }
}
async function exists(file) {
  try { return await fs.lstat(file); } catch(error) { if(error.code==='ENOENT')return null; throw error; }
}
export async function assetBytes(route, version, assetDir) {
  let bytes;
  if(assetDir) bytes=await fs.readFile(path.join(assetDir,route.asset));
  else {
    const url = new URL('https://github.com/officesdk/officesdk-plugin/releases/download/v'+version+'/'+route.asset);
    const response=await fetch(url,{signal:AbortSignal.timeout(120000)});
    if(!response.ok)throw Error('Release download returned '+response.status+' for '+route.asset);
    const chunks=[];let length=0;
    for await(const chunk of response.body){
      length+=chunk.length;
      if(length>route.size)throw Error('Release attachment exceeds its expected size');
      chunks.push(chunk);
    }
    bytes=Buffer.concat(chunks);
  }
  if(bytes.length!==route.size||createHash('sha256').update(bytes).digest('hex')!==route.sha256)throw Error('Release checksum mismatch for '+route.asset);
  return bytes;
}
export function hostLocations(host, home=os.homedir(), env=process.env) {
  if(host==='workbuddy'||host==='codex'||host==='zcode')return {target:path.join(home,'.officesdk',host,'marketplace'),data:path.join(home,'.officesdk',host)};
  if(host==='hermes') {
    const profile=env.HERMES_HOME||path.join(home,'.hermes');
    if(!path.isAbsolute(profile)) throw Error('HERMES_HOME must be an absolute path');
    return {target:path.join(profile,'plugins/officesdk'),data:path.join(profile,'officesdk-data')};
  }
  if(host==='antigravity')return {target:path.join(home,'.gemini/config/plugins/officesdk'),data:path.join(home,'.officesdk/antigravity')};
  if(host==='minimax')return {target:path.join(home,'.minimax/plugins/officesdk-minimax'),data:path.join(home,'Library/Application Support/OfficeSDK MiniMax')};
  throw Error('Unsupported file installation target '+host);
}
export async function prepareEngine() {
  const {OfficeKitRuntime}=await import('../runtime/runtime.mjs');
  const manifest=JSON.parse(await fs.readFile(new URL('../kit-manifest.json',import.meta.url),'utf8'));
  const runtime=new OfficeKitRuntime({manifest,dataRoot:path.join(os.homedir(),'.officesdk'),packageRoot:fileURLToPath(new URL('../',import.meta.url))});
  try { await runtime.binary(); return {kit:runtime.kitDir,editor:runtime.editorDir}; }
  finally { runtime.dispose(); }
}
export async function installFileHost({host, route, version, assetDir, project}) {
  const {target,data}=hostLocations(host);
  const bytes=await assetBytes(route,version,assetDir);
  const {extractTar}=await import('../runtime/tar.mjs');
  const {acquireLease}=await import('../runtime/lease.mjs');
  const parent=path.dirname(target);
  await fs.mkdir(parent,{recursive:true});await fs.mkdir(data,{recursive:true,mode:0o700});
  const lock=await acquireLease(path.join(data,'.install.lock'));
  let scratch, staging, oldMoved=false, activated=false, keepBackup=false;
  try {
    const integration=host==='workbuddy'?await import('./workbuddy.mjs'):host==='codex'?await import('./codex.mjs'):host==='zcode'?await import('./zcode.mjs'):null;
    const previous=await exists(target);
    if(previous) {
      if(!previous.isDirectory())throw Error('The target is not an OfficeSDK directory: '+target);
      if((await readSettings(path.join(target,integration?'plugins/officesdk':'',route.manifest))).name!==route.name)throw Error('The target belongs to another plugin: '+target);
    }
    scratch=await fs.mkdtemp(path.join(parent,'.officesdk-install-'));
    staging=path.join(scratch,'new');
    await extractTar(Readable.from([bytes]),staging,{gzip:true,strip:'package'});
    const identity=await readSettings(path.join(staging,route.manifest));
    if(identity.name!==route.name||identity.version!==version)throw Error('Native plugin identity or version mismatch');
    const engine=await prepareEngine();
    const settingsFile=path.join(data,'settings.json');
    const settings=await readSettings(settingsFile);
    if(!settings||typeof settings!=='object'||Array.isArray(settings))throw Error('Invalid OfficeSDK settings in '+settingsFile);
    const merged={...settings,...engine};
    if(integration)await integration.prepareMarket(staging,target,merged,version,project);
    const manager=integration?await integration.marketManager(target):null;
    if(host==='hermes'){
      merged.node=process.execPath;
      merged.workspace??=path.join(data,'workspace');
      merged.pdfConverter??='/Applications/LibreOffice.app/Contents/MacOS/soffice';
      await fs.mkdir(merged.workspace,{recursive:true});
    }
    const hadSettings=Boolean(await exists(settingsFile));
    let settingsCommitted=false;
    const configTmp=await fs.mkdtemp(path.join(data,'.settings-'));
    try {
      const config=path.join(configTmp,'settings.json');
      await fs.writeFile(config,JSON.stringify(merged,null,2)+'\n',{mode:0o600});
      if(hadSettings)await fs.copyFile(settingsFile,path.join(configTmp,'previous'));
      if(previous){ await fs.rename(target,path.join(scratch,'previous'));oldMoved=true; }
      await fs.rename(staging,target);activated=true;
      await fs.rename(config,settingsFile);settingsCommitted=true;
      if(manager)await manager.activate(version);
    } catch(error) {
      if(activated){
        try { await fs.rename(target,staging); }
        catch(recovery){keepBackup=true;throw Error('Could not roll back OfficeSDK. Recovery files: '+scratch,{cause:recovery});}
      }
      if(oldMoved) {
        try { await fs.rename(path.join(scratch,'previous'),target); }
        catch(recovery){keepBackup=true;throw Error('Restore the previous OfficeSDK from '+path.join(scratch,'previous'),{cause:recovery});}
      }
      if(settingsCommitted){
        if(hadSettings)await fs.rename(path.join(configTmp,'previous'),settingsFile);
        else await fs.rm(settingsFile,{force:true});
      }
      if(manager){
        try {await manager.rollback();}
        catch(recovery){throw new AggregateError([error,recovery],'Installation failed and registry recovery failed: '+error.message);}
      }
      throw error;
    } finally {await fs.rm(configTmp,{recursive:true,force:true});}
    if(manager){console.log('Installed and enabled OfficeSDK '+version+' in '+host+'.');return;}
    console.log('Installed OfficeSDK '+version+' for '+host+'. Restart the client and enable OfficeSDK in its plugin manager.');
  } finally {
    try { if(scratch&&!keepBackup)await fs.rm(scratch,{recursive:true,force:true}); } finally { await lock.release(); }
  }
}
