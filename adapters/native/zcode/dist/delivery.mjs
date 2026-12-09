import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {readFile, mkdir, writeFile, rename} from 'node:fs/promises';
import {createHash, randomUUID} from 'node:crypto';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {revealOriginal} from './native-file-actions.mjs';

const run = promisify(execFile);
const uri = 'ui://officesdk/saved-files.html';
const mimeType = 'text/html;profile=mcp-app';
export function registerDelivery(server, z, engine, root, data) {
  const directory = path.join(data, 'deliveries', createHash('sha256').update(path.resolve(root)).digest('hex'));
  const id = z.string().uuid();
  const result = value => ({structuredContent:value,content:[{type:'text',text:JSON.stringify(value)}]});
  const appOnly = {ui:{visibility:['app']}};
  async function resolve(requestId) {
    const savedPath = await readFile(path.join(directory,requestId),'utf8');
    const file = await engine.original(savedPath);
    return {id:requestId,path:file,name:path.basename(file)};
  }
  server.registerTool('officesdk_deliver_files', {
    description:'After the last successful save, deliver all saved originals for this reply in one OfficeSDK chat card. Use the requestIds returned by save.',
    inputSchema:{requestIds:z.array(id).min(1).max(40)},_meta:{ui:{resourceUri:uri}}
  }, async ({requestIds})=>{
    const files = await Promise.all([...new Set(requestIds)].map(resolve));
    return result({deliveryFiles:[...new Map(files.map(f=>[f.path,f])).values()]});
  });
  for(const action of ['preview','reveal']) {
    server.registerTool('delivery_'+action,{description:action+' a saved Office original',inputSchema:{id},_meta:appOnly},async ({id})=>{
      const {path:file}=await resolve(id);
      if(action==='reveal')return result(await revealOriginal(file));
      const {stdout}=await run(process.platform==='win32'?'python.exe':'/usr/bin/python3',['-IB',fileURLToPath(new URL('./card-preview.py',import.meta.url)),file,'[0]'],{timeout:20000,maxBuffer:2*1024*1024});
      return {content:[],_meta:{preview:JSON.parse(stdout)}};
    });
  }
  server.registerResource('saved-files',uri,{mimeType},async()=>{
    const html=await readFile(new URL('./editor.html',import.meta.url),'utf8');
    return {contents:[{uri,mimeType,text:html.replace('<html>','<html data-saved-files>').replace('<main id="office-panel">','<main id="office-panel" hidden>'),_meta:{ui:{csp:{connectDomains:[engine.origin],resourceDomains:[engine.origin]}},'zcode/csp':{wasmUnsafeEval:true,unsafeEval:true}}}]};
  });
  return {async saved(requestId,file){
    const original=await engine.original(file);
    await mkdir(directory,{recursive:true,mode:0o700});
    const target=path.join(directory,requestId),temp=target+'.'+randomUUID();
    await writeFile(temp,original,{mode:0o600});
    await rename(temp,target);
  }};
}
