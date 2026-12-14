import {readFileSync, statSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {homedir} from 'node:os';
import {join} from 'node:path';
import {dshCommand} from './desktop.mjs';

const name='@officesdk/officesdk-plugin-dsh';
const manifest=file=>JSON.parse(readFileSync(file,'utf8'));
// DSH compares prereleases even when the lower bound has a different patch.
// Only evaluate the comparator grammar used by OfficeSDK. Unknown declarations
// require the host loader, never silently mark them as compatible.
function parts(s){
  if(typeof s!=='string' || s.length>128)return null;
  const m=/^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/.exec(s);
  return m && [m[1],m[2],m[3],...(m[4]?.split('.')??[null])];
}
function compare(a,b){
  for(let i=0;i<Math.max(a.length,b.length);i++){
    const x=a[i],y=b[i];
    if(x===y)continue;
    if(x===null||y===undefined)return 1;
    if(y===null||x===undefined)return -1;
    const nx=/^\d+$/.test(x),ny=/^\d+$/.test(y);
    if(nx!==ny)return nx?-1:1;
    return nx&&ny?(BigInt(x)>BigInt(y)?1:-1):x>y?1:-1;
  }
  return 0;
}
export function inDshRange(runtime,range){
  const ver=parts(runtime);
  if(!ver || typeof range!=='string')return null;
  let unknown=false;
  const result=range.split('||').map(group=>group.trim().split(/\s+/).map(token=>{
    const [,op,v]=/^(>=|<=|>|<|=)?(.+)$/.exec(token)??[];
    const bound=parts(v);
    if(!bound){unknown=true;return false;}
    const d=compare(ver,bound);
    return op==='>='?d>=0:op==='<='?d<=0:op==='>'?d>0:op==='<'?d<0:d===0;
  }).every(Boolean)).some(Boolean);
  return unknown?null:result;
}
function runtimeVersion(){
  try {
    const cmd=dshCommand(['--version']);
    const r=spawnSync(cmd.file,cmd.args,{encoding:'utf8',timeout:12000,windowsHide:true,
      windowsVerbatimArguments:cmd.windowsVerbatimArguments,env:{...process.env,...cmd.env}});
    return r.status===0 ? r.stdout.trim().match(/^(?:dsh\s+)?v?(\d+\.\d+\.\d+(?:-[\w.-]+)?)$/i)?.[1]??null:null;
  }catch{return null;}
}
export function checkDsh({home=process.env.DSH_HOME||join(homedir(),'.dsh'),runtime=runtimeVersion()}={}){
  const dir=join(home,'profiles','desktop'), root=join(dir,'node_modules',name);
  const result={host:'dsh',profile:'desktop',runtime,installed:null,enabled:false,compatible:null,
    missing:[],runtimeVerified:false,editorVerified:false};
  let profile,pkg;
  try{profile=manifest(join(dir,'package.json'));}
  catch(e){return {...result,status:e.code==='ENOENT'?'profile-not-found':'profile-unreadable'};}
  result.enabled=Array.isArray(profile?.dsh?.profile?.bundles)&&profile.dsh.profile.bundles.includes(name);
  try{pkg=manifest(join(root,'package.json'));}
  catch(e){return {...result,status:e.code==='ENOENT'?'not-installed':'invalid-install'};}
  if(pkg?.name!==name||typeof pkg.version!=='string')return {...result,status:'invalid-install'};
  result.installed=pkg.version;
  try{
    const hint=manifest(join(home,'plugins','officesdk','npm','desktop-upgrade.json'));
    if(hint?.target===pkg.version && parts(hint.previous) && hint.previous!==pkg.version){
      const compatible=inDshRange(runtime,hint.requires);
      result.previous={version:hint.previous,compatible};
      // Display arguments only for a compatible, pinned package. No shell or automatic downgrade.
      if(compatible===true)result.previous.restoreArgs=['plugin','--profile','desktop','add',name+'@'+hint.previous];
    }
  }catch{}
  result.requires=pkg.engines?.dsh??null;
  result.compatible=inDshRange(runtime,result.requires);
  for(const f of ['plugin.yml','lib/host/index.mjs','lib/tools/index.mjs','lib/client.js','lib/skills/index.mjs','kit-manifest.json']){
    try{if(statSync(join(root,f)).isFile())continue;}catch{}
    result.missing.push(f);
  }
  result.status=result.missing.length?'incomplete':!runtime?'unknown-host':result.compatible===null?'unknown-range':
    !result.compatible?'incompatible':!result.enabled?'disabled':'configured';
  return result;
}
export function advice(status,en){
  const pair={
    configured:['配置检查通过。请在 DSH 中打开文档，编辑、保存并重新打开以确认运行状态。','Configuration checked. Verify editing, saving and reopening in DSH.'],
    disabled:['请在 DSH 的插件页启用 OfficeSDK。','Enable OfficeSDK in the DSH plugin manager.'],
    incompatible:['当前插件不支持此 DSH。请选择支持当前宿主的正式插件包，或恢复上次兼容的宿主与插件组合。','Use a compatible official OfficeSDK release or restore the previous matching app and plugin.'],
    'unknown-host':['无法识别桌面版本。请将 DSH_CLI 指向桌面客户端的 dsh 命令。','Set DSH_CLI to the desktop client CLI and repeat the check.'],
    'unknown-range':['请使用 DSH 插件管理器确认版本要求。','Check the requirements in the DSH plugin manager.'],
    'profile-not-found':['请先启动 DSH，或核对 DSH_HOME。','Start DSH or check DSH_HOME.'],
    'profile-unreadable':['请检查桌面配置及其读取权限。','Check desktop profile access and format.']
  }[status]??['请从官方渠道安装匹配的完整插件包。','Install a complete compatible package from the official registry.'];
  return pair[en?1:0];
}
