import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

const run=promisify(execFile);
const support=path.join(os.homedir(),'Library/Application Support/OfficeSDK-Development');
const manifest=async folder=>JSON.parse(await fs.readFile(path.join(folder,'plugin.json'),'utf8'));
function parts(version){
  const m=/^(\d+)\.(\d+)\.(\d+)(?:-(local|alpha|beta|rc)\.(\d+))?$/.exec(version);
  return m && [Number(m[1]),Number(m[2]),Number(m[3]),['local','alpha','beta','rc',undefined].indexOf(m[4]),Number(m[5]||0)];
}
export function newerPortableVersion(a,b){
  const left=parts(a),right=parts(b);
  if(!left||!right)return false;
  return (left.map((x,i)=>x-right[i]).find(Boolean)||0)>0;
}
export async function portableUpdate(host,root,requested){
  const current=await manifest(root);
  const channel=await fs.readFile(path.join(support,'portable-channel.json'),'utf8').then(JSON.parse,()=>null);
  if(!channel?.source){if(requested)throw Error('当前安装没有更新源');return null}
  const source=await fs.realpath(channel.source);
  const next=await manifest(source);
  const candidate=next.name==='officesdk' && newerPortableVersion(next.version,current.version);
  if(requested===undefined)return candidate?{version:next.version,notes:next.releaseNotes?.zh||'确认更新后，重新打开工作区即可使用新版。'}:null;
  if(!candidate||next.version!==requested)throw Error('可用版本已变化，请重新查看。');
  if(host==='codex'){
    const catalog=JSON.parse((await run('codex',['plugin','list','--marketplace','officesdk-development','--json'])).stdout);
    const entry=[...(catalog.installed||[]),...(catalog.available||[])].find(p=>p.name==='officesdk');
    if(!entry?.source?.path || await fs.realpath(entry.source.path)!==source)throw Error('安装来源已变化，请在 Codex 插件管理器中更新。');
    await run('codex',['plugin','add','officesdk@officesdk-development'],{timeout:120000});return {updated:true};
  }
  const target=path.join(os.homedir(),'.gemini/config/plugins/officesdk');
  if(await fs.realpath(root)!==target)throw Error('请在日常 Antigravity 插件目录中更新。');
  const temp=await fs.mkdtemp(path.join(path.dirname(target),'.officesdk-update-')), staged=path.join(temp,'officesdk');
  try{
    await fs.cp(source,staged,{recursive:true});
    if((await manifest(staged)).version!==requested)throw Error('更新包版本不匹配');
    // macOS swaps both directories atomically. An existing view can finish using its resident editor.
    const swap="import ctypes,os,sys\nf=ctypes.CDLL(None,use_errno=True).renamex_np\nif f(os.fsencode(sys.argv[1]),os.fsencode(sys.argv[2]),2): raise OSError(ctypes.get_errno(),'swap failed')";
    await run('python3',['-c',swap,staged,target]);
    return {updated:true};
  }finally{await fs.rm(temp,{recursive:true,force:true})}
}
