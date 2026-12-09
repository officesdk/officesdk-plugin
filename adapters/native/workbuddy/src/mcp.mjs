import fs from 'node:fs';
import path from 'node:path';
import readline from 'node:readline';
import {spawn,execFile} from 'node:child_process';
import {setTimeout as delay} from 'node:timers/promises';
import {data,origin,project,secret,version,native} from './common.mjs';
import {handleMcp} from './mcp-api.mjs';
const token=secret();
function log(event){fs.appendFileSync(path.join(data,'transport.log'),new Date().toISOString()+' '+event+'\n',{mode:0o600})}
async function rpc(tool,args){
  const request=()=>fetch(origin+'/rpc',{method:'POST',headers:{'Content-Type':'application/json',Authorization:'Bearer '+token},body:JSON.stringify({tool,args}),signal:AbortSignal.timeout(process.platform==='win32'?145000:125000)});
  let res;
  try{res=await request()}catch(error){
    if(error.cause?.code!=='ECONNREFUSED')throw error;
    {
    const logfd=fs.openSync(path.join(data,'service.log'),'a',0o600);
    try{spawn(process.execPath,[path.join(project,'src/service.mjs')],{windowsHide:true,detached:true,stdio:['ignore',logfd,logfd]}).unref()}finally{fs.closeSync(logfd)}
    }
    for(let n=0;n<50;n++){await delay(100);try{res=await request();break}catch(e){if(e.cause?.code!=='ECONNREFUSED')throw e}}
  }
  if(!res)throw Error('本地编辑服务未启动，请查看 service.log。');
  const body=await res.json(); if(!res.ok)throw Error(body.error??'请求失败');return body;
}
const send=m=>process.stdout.write(JSON.stringify({jsonrpc:'2.0',...m})+'\n');
for await(const line of readline.createInterface({input:process.stdin})){
  let m;try{m=JSON.parse(line)}catch{send({id:null,error:{code:-32700,message:'Invalid JSON'}});continue}
  if(m.id===undefined)continue;
  void handleMcp(m,rpc).then(result=>send({id:m.id,result}),e=>send({id:m.id,error:{code:e.code??-32602,message:e.message}}));
}
