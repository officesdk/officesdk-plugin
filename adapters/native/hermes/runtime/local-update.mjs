import { open, readdir, readFile } from 'node:fs/promises';
import { constants } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import {spawn} from 'node:child_process';
import {fileURLToPath} from 'node:url';

function matchesPackage(fd, version) {
  const program=fileURLToPath(new URL('./check-update.py',import.meta.url));
  return new Promise(resolve=>{
    const child=spawn('python3',[program,version],{stdio:['ignore','ignore','ignore',fd.fd],timeout:5000});
    child.once('error',()=>resolve(false));
    child.once('exit',code=>resolve(code===0));
  });
}

const pattern = /^OfficeSDK-Hermes-(\d{1,4}\.\d{1,4}\.\d{1,4})-mac-arm64\.zip$/;
const compare = (a,b) => {
  const av=a.split('.').map(Number), bv=b.split('.').map(Number);
  return av[0]-bv[0] || av[1]-bv[1] || av[2]-bv[2];
};
export async function localUpdate(root, current) {
  const folder=path.join(root,'updates');
  const names=await readdir(folder,{withFileTypes:true}).catch(()=>[]);
  const options=names.filter(e=>e.isFile()).map(e=>pattern.exec(e.name)).filter(m=>m && compare(m[1],current)>0)
    .sort((a,b)=>compare(b[1],a[1]));
  for(const [name,version] of options) {
    const archive=path.join(folder,name);
    const expected=(await readFile(archive+'.sha256','utf8').catch(()=> '')).trim().split(/\s+/)[0];
    if(!/^[a-f0-9]{64}$/.test(expected))continue;
    const fd=await open(archive,constants.O_RDONLY | constants.O_NOFOLLOW).catch(()=>null);
    if(!fd)continue;
    let valid=false;
    try {
      if(!(await fd.stat()).isFile())continue;
      const hash=createHash('sha256');
      for await(const chunk of fd.createReadStream({autoClose:false}))hash.update(chunk);
      valid=hash.digest('hex')===expected && await matchesPackage(fd,version);
      if(valid)return {name,version,fd};
    } finally {if(!valid)await fd.close();}
  }
  return null;
}
