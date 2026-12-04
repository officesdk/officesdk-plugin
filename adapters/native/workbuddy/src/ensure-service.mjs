import fs from 'node:fs';
import path from 'node:path';
import {spawn} from 'node:child_process';
import {setTimeout as sleep} from 'node:timers/promises';
import {createHmac} from 'node:crypto';
import {data, origin, project, secret, version} from './common.mjs';

const token = createHmac('sha256', secret()).update('workbuddy-mcp-http-v1').digest('hex');
async function ready() {
  const request = {jsonrpc:'2.0', id:1, method:'initialize', params:{protocolVersion:'2025-06-18', clientInfo:{name:'OfficeSDK startup',version}, capabilities:{}}};
  let response;
  try {
    response = await fetch(origin+'/mcp', {method:'POST', redirect:'error', signal:AbortSignal.timeout(3000),
      headers:{'Content-Type':'application/json', Authorization:'Bearer '+token}, body:JSON.stringify(request)});
  } catch (error) {
    if (error.cause?.code==='ECONNREFUSED') return false;
    throw error;
  }
  const result = await response.json();
  if (!response.ok || result.result?.serverInfo?.name!=='officesdk-workbuddy' || result.result.serverInfo.version!==version)
    throw Error('WorkBuddy editor endpoint does not match the installed OfficeSDK version.');
  return true;
}
if (!await ready()) {
  const fd = fs.openSync(path.join(data,'service.log'),'a',0o600);
  try {
    const child=spawn(process.execPath,[path.join(project,'src/service.mjs')],{detached:true,stdio:['ignore',fd,fd]});
    child.unref();
  } finally { fs.closeSync(fd); }
  let running=false;
  for (let n=0;n<40&&!running;n++) { await sleep(100); running=await ready(); }
  if (!running) throw Error('WorkBuddy could not start the OfficeSDK editor.');
}
