import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {randomUUID} from 'node:crypto';
import {setTimeout as delay} from 'node:timers/promises';

export const supportRoot=path.join(os.homedir(),process.platform==='win32'?'.officesdk/minimax':'Library/Application Support/OfficeSDK MiniMax');
export const requestFolder=path.join(supportRoot,'requests');
const idPattern=/^[0-9a-f-]{36}\.pending$/;
const allowed=new Set(['office_read','selection_rewrite','office_edit','office_save']);
async function privateFolder(folder){
  await fs.mkdir(folder,{recursive:true,mode:0o700});
  const stat=await fs.lstat(folder);
  if(!stat.isDirectory()||stat.uid!==process.getuid()||(stat.mode&0o077))throw Error('需要本用户专用的 OfficeSDK 请求目录');
}
// This mailbox belongs only to the plugin's two local components. It never reads a host
// port or opens another listener. An editor must already be open to consume an operation.
export async function submitToEditor(tool,args,folder=requestFolder){
  if(!allowed.has(tool))throw Error('未知的文稿操作');
  await privateFolder(folder);
  const base=path.join(folder,randomUUID()),start=Date.now(),deadline=start+85000;
  await fs.writeFile(base+'.tmp',JSON.stringify({tool,args,deadline}),{flag:'wx',mode:0o600});
  await fs.rename(base+'.tmp',base+'.pending');
  let claimed=false;
  while(Date.now()<deadline){
    try{
      const value=JSON.parse(await fs.readFile(base+'.reply','utf8'));
      await fs.unlink(base+'.reply');
      if(value.error)throw Error(value.error);
      return value.result;
    }catch(e){if(e.code!=='ENOENT')throw e}
    if(!claimed&&Date.now()-start>2500){
      try{
        await fs.unlink(base+'.pending');
        throw Error('编辑器尚未打开。请直接调用 miniapp(action=open, pluginId=officesdk-minimax, path=文件路径)，在右侧编辑器就绪后重试。');
      }catch(e){if(e.code!=='ENOENT')throw e;claimed=true}
    }
    await delay(150);
  }
  try{await fs.unlink(base+'.pending')}catch(e){if(e.code!=='ENOENT')throw e}
  throw Error('未取得编辑器回执，请核对当前原件内容后再继续');
}
export async function listenForRequests(call,folder=requestFolder){
  await privateFolder(folder);
  let closed=false,current;
  async function consume(){
    const items=await fs.readdir(folder);
    for(const item of items){
      if(closed||!idPattern.test(item))continue;
      const prefix=path.join(folder,item.slice(0,-8));
      try{await fs.rename(prefix+'.pending',prefix+'.working')}catch(e){if(e.code==='ENOENT')continue;throw e}
      try{
        const stat=await fs.lstat(prefix+'.working');
        if(!stat.isFile()||stat.size>4*1024*1024||stat.uid!==process.getuid())continue;
        const job=JSON.parse(await fs.readFile(prefix+'.working','utf8'));
        if(!allowed.has(job.tool)||!Number.isFinite(job.deadline)||job.deadline<Date.now())continue;
        let reply;
        try{reply={result:await call(job.tool,job.args)}}catch(e){reply={error:e.message}}
        if(Date.now()<job.deadline){
          await fs.writeFile(prefix+'.result',JSON.stringify(reply),{flag:'wx',mode:0o600});
          await fs.rename(prefix+'.result',prefix+'.reply');
        }
      }finally{await fs.unlink(prefix+'.working').catch(()=>{})}
    }
  }
  const timer=setInterval(()=>{
    if(!current&&!closed)current=consume().catch(()=>{}).finally(()=>{current=null});
  },180);
  timer.unref();
  return async()=>{closed=true;clearInterval(timer);await current};
}
