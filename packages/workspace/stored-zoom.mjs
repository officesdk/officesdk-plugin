import {createHash,randomUUID} from 'node:crypto';
import {mkdirSync,readFileSync,renameSync,writeFileSync,rmSync} from 'node:fs';
import {join} from 'node:path';

// Each original owns a small view preference. Saving it never writes to the Office file.
export function fileZoomPreference(directory,identity,value) {
  if(!identity)return;
  const folder=join(directory,'file-zoom');
  const file=join(folder,createHash('sha256').update(identity).digest('hex'));
  if(value===undefined){
    try{return Number(readFileSync(file,'utf8'))||undefined}catch{return undefined}
  }
  if(!Number.isFinite(value)||value<1||value>1000)throw Error('无效的缩放比例');
  mkdirSync(folder,{recursive:true,mode:0o700});
  const temporary=file+'.'+randomUUID();
  try{writeFileSync(temporary,String(value),{flag:'wx',mode:0o600});renameSync(temporary,file)}
  finally{rmSync(temporary,{force:true})}
}
