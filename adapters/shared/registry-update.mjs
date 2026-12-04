import fs from 'node:fs/promises';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

const run=promisify(execFile);
const name='@officesdk/officesdk-plugin';
const stable=/^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/;
let cache;
async function latest(refresh) {
  if(!refresh && cache && Date.now()-cache.time<300000)return cache.version;
  const response=await fetch('https://registry.npmjs.org/@officesdk%2fofficesdk-plugin/latest',{signal:AbortSignal.timeout(5000)});
  if(response.status===404)return null;
  if(!response.ok)throw Error('OfficeSDK update information is temporarily unavailable');
  const metadata=await response.json();
  if(metadata.name!==name||!stable.test(metadata.version))throw Error('Unexpected OfficeSDK release metadata');
  cache={time:Date.now(),version:metadata.version};
  return metadata.version;
}
export async function portableUpdate(host,root,requested) {
  const {version}=JSON.parse(await fs.readFile(path.join(root,'plugin.json'),'utf8'));
  if(!stable.test(version))return null;
  const next=await latest(requested!==undefined);
  const a=version.split('.').map(Number);
  const comparison=next?.split('.').map((n,i)=>Number(n)-a[i]).find(n=>n!==0)??0;
  if(requested===undefined)return comparison>0?{version:next}:null;
  if(comparison<=0||requested!==next)throw Error('The available OfficeSDK update has changed');
  await run('npx',['--yes','--registry=https://registry.npmjs.org',name+'@'+next,'--host',host],{timeout:180000});
  return {updated:true};
}
