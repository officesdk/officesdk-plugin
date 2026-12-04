import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
const run=promisify(execFile);
async function appTool(name,file) {
  for(const base of ['/Applications',path.join(os.homedir(),'Applications')]){
    const p=path.join(base,name+'.app/Contents/Resources',file);
    if(await fs.access(p,fs.constants.X_OK).then(()=>true,()=>false))return p;
  }
  throw Error('The installed '+name+' client does not provide its native installer');
}
export async function installPersonalHost(host,prepared) {
  if (host === 'qwen' || host === 'doubao') {
    const qwen = host === 'qwen';
    const basename = qwen ? 'QwenWork' : 'DoubaoWork';
    const importFile = path.join(prepared.destination, 'OfficeSDK-' + basename + '-' + prepared.version + '.zip');
    await fs.access(importFile);
    return {...prepared, status:'awaiting-native-import', importFile,
      ...(qwen && {nativeAction:{key:'qwenwork.settings.plugins.install_from_path', action:'execute',
        params:{sourcePath:path.join(prepared.destination,'Qwen Work'),usageOrigin:'created'}}})};
  }
  if (host !== 'kimi') throw Error('Unsupported personal host: ' + host);
  const result={...prepared,importFile:path.join(prepared.destination,'Kimi Work')};
  const cli=process.env.DAIMON_RUNTIME_BINARY_PATH || await appTool('Kimi','resources/daimon-bundle/bin/kimi-daimon');
  const share=process.env.KIMI_SHARE_DIR || path.join(os.homedir(),'Library/Application Support/kimi-desktop/daimon-share');
  const entry=path.join(share,'daimon/plugin-market/personal/officesdk.json');
  const market=await fs.stat(entry).then(()=>true,e=>{if(e.code==='ENOENT')return false;throw e;});
  // Use the same registry the desktop app owns, including for users who first installed from Personal.
  let node=process.env.DAIMON_BUNDLE_NODE_BIN||process.env.DAIMON_NODE_BIN;
  if(!node){
    const candidates=[path.join(path.dirname(cli),'node'),path.join(share,'daimon/runtime/tool-node/bin/node')];
    for(const candidate of candidates){
      if(await fs.access(candidate,fs.constants.X_OK).then(()=>true,()=>false)){node=candidate;break;}
    }
  }
  // The bundle can resolve its own pinned Node. Only use the npm Node if the launcher lacks a runtime.
  const args=['kimi-plugin',market?'register-personal':'install',result.importFile,'--share-dir',share,'--json'];
  let output;
  try {output=await run(cli,[...(node?['--node',node]:[]),...args],{timeout:90000,maxBuffer:2*1024*1024});}
  catch(error){
    if(node||Number(error.code)!==127||!/requires Node/.test(error.stderr||''))throw error;
    output=await run(cli,['--node',process.execPath,...args],{timeout:90000,maxBuffer:2*1024*1024});
  }
  const {stdout}=output;
  const receipt=JSON.parse(stdout);
  if(market){
    if(!receipt.ok||receipt.id!=='officesdk'||receipt.sourceVersion!==prepared.version)throw Error('Kimi could not register this version in the personal marketplace');
    return {...result,status:'awaiting-market-activation',marketLink:receipt.link};
  }
  const plugin=receipt.plugin;
  if(!receipt.ok||!receipt.installed||!plugin?.enabled||plugin.id!=='officesdk'||plugin.version!==prepared.version||plugin.hasErrors||plugin.enabledMcpServerCount!==1)throw Error('Kimi did not enable this version of OfficeSDK');
  return {...result,status:'installed',nativeSkillCount:plugin.skillCount,nativeServerCount:plugin.enabledMcpServerCount};
}
