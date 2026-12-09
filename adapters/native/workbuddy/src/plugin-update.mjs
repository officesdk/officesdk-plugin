import {constants} from 'node:fs';
import {open,readdir} from 'node:fs/promises';
import path from 'node:path';
import {createHash} from 'node:crypto';

const packageName=/^OfficeSDK-WorkBuddy-Plugin-macOS-arm64-((?:0|[1-9]\d{0,5})\.(?:0|[1-9]\d{0,5})\.(?:0|[1-9]\d{0,5}))\.sha256$/;
function compare(a,b){
  const split=v=>v.split('-')[0].split('.').map(Number);
  const right=split(b);
  return split(a).map((value,i)=>value-right[i]).find(Boolean) || (b.includes('-')&&!a.includes('-')?1:0);
}

// Only consider release packages and checksums alongside the local installer.
export async function availableUpdate(directory,current){
  if(!directory || process.platform==='win32')return null;
  const entries=await readdir(directory,{withFileTypes:true}).catch(()=>[]);
  const releases=entries.filter(entry=>entry.isFile()).map(entry=>packageName.exec(entry.name))
    .filter(match=>match && compare(match[1],current)>0).sort((a,b)=>compare(b[1],a[1]));
  for(const [checksumName,version] of releases){
    const name=checksumName.replace(/\.sha256$/,'.zip');
    let checksum,archive;
    try{
      checksum=await open(path.join(directory,checksumName),constants.O_RDONLY|constants.O_NOFOLLOW);
      if((await checksum.stat()).size>256)continue;
      const line=(await checksum.readFile('utf8')).trim().split(/\s+/);
      if(line.length!==2 || !/^[a-f0-9]{64}$/.test(line[0]) || line[1]!==name)continue;
      archive=await open(path.join(directory,name),constants.O_RDONLY|constants.O_NOFOLLOW);
      const stat=await archive.stat();
      if(!stat.isFile()||!stat.size)continue;
      const digest=createHash('sha256');
      for await(const chunk of archive.createReadStream({autoClose:false}))digest.update(chunk);
      if(digest.digest('hex')!==line[0])continue;
      const file=archive;archive=null;
      return {version,name,file};
    }catch{/* A partially copied or removed release is unavailable. */}
    finally{await checksum?.close();await archive?.close()}
  }
  return null;
}
