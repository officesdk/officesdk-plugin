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
  const listed=await fetch(origin+'/mcp',{method:'POST',redirect:'error',signal:AbortSignal.timeout(3000),
    headers:{'Content-Type':'application/json',Authorization:'Bearer '+token},
    body:JSON.stringify({jsonrpc:'2.0',id:2,method:'tools/list',params:{}})});
  const tools=(await listed.json()).result?.tools;
  const surfaces={document_create:'panel',spreadsheet_create:'panel',presentation_create:'panel',office_file_card:'inline'};
  if(!listed.ok || !Array.isArray(tools) || !Object.entries(surfaces).every(([name,surface])=>
    tools.some(t=>t.name===name && t._meta?.ui?.resourceUri && t._meta?.workbuddy?.ui?.launchSurface===surface)))
    throw Error('WorkBuddy is missing OfficeSDK editor or file card tools.');
  return true;
}
// A same-version update can arrive while a document is still open. The
// service refuses shutdown while a live panel or unsaved change exists. Retry
// only at session start, never force-stop it or poll in the background.
const pending = path.join(data,'.restart-when-idle');
async function currentService() {
  const running = await ready();
  if (!fs.existsSync(pending)) return running;
  if (running) {
    const response = await fetch(origin+'/rpc', {method:'POST',redirect:'error',signal:AbortSignal.timeout(3000),
      headers:{'Content-Type':'application/json',Authorization:'Bearer '+secret()},
      body:JSON.stringify({tool:'_shutdown',args:{}})});
    if (!response.ok || !(await response.json()).stopping) return true;
    for (let i=0;i<30;i++) {
      await sleep(100);
      try { const probe=await fetch(origin+'/mcp',{method:'GET',redirect:'error',signal:AbortSignal.timeout(1500)});await probe.body?.cancel(); }
      catch (error) { if(error.cause?.code==='ECONNREFUSED') break; throw error; }
      if(i===29) throw Error('Previous OfficeSDK service is still closing.');
    }
  }
  fs.rmSync(pending,{force:true});
  return false;
}
if (!await currentService()) {
  const fd = fs.openSync(path.join(data,'service.log'),'a',0o600);
  try {
    const child=spawn(process.execPath,[path.join(project,'src/service.mjs')],{windowsHide:true,detached:true,stdio:['ignore',fd,fd]});
    child.unref();
  } finally { fs.closeSync(fd); }
  let running=false;
  for (let n=0;n<40&&!running;n++) { await sleep(100); running=await ready(); }
  if (!running) throw Error('WorkBuddy could not start the OfficeSDK editor.');
}
