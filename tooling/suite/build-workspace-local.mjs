// Local, assembled Codex development plugin. No installer, registry or user settings writes.
import fs from 'node:fs/promises';
import path from 'node:path';
import {homedir} from 'node:os';
import {fileURLToPath} from 'node:url';
import {build as esbuild} from 'esbuild';
import {buildCodex} from './pack-codex.mjs';
import {buildBuiltin} from '../../adapters/native/codex/scripts/builtin.mjs';
import * as layout from '../../packages/workspace/file-header.mjs';

const repo=fileURLToPath(new URL('../../',import.meta.url));
const root=path.join(repo,'adapters/native/codex');
const version='1.0.14-workspace.1';
const scratch=path.join(repo,'artifacts/workspace-local');
const layer=path.join(scratch,'layer');
const out=path.join(scratch,'codex');
const suiteRoot=process.argv[2] || path.join(homedir(),'.officesdk/office-kit/editor/0.3.0-rc.33');
const modules=path.join(repo,'tooling/node_modules');
const build=options=>esbuild({...options,nodePaths:[...(options.nodePaths || []),modules]});
async function shipNotices(dest,host,names) {
  const dir=path.join(dest,'licenses');
  await fs.mkdir(dir,{recursive:true});
  for (const name of new Set([...names,'react','react-dom','scheduler'])) {
    const src=path.join(modules,name);
    const lic=(await fs.readdir(src)).find(f=>/^licen[cs]e(\.(md|txt))?$/i.test(f));
    if(!lic)throw Error('Missing license: '+name);
    await fs.copyFile(path.join(src,lic),path.join(dir,name.replace('/','-')+'-LICENSE.txt'));
  }
}
await fs.mkdir(layer,{recursive:true});
await fs.cp(path.join(repo,'packages/dsh-adapter/skills'),path.join(layer,'skills'),{recursive:true,
  filter:f=>!['__pycache__','.DS_Store'].includes(path.basename(f))});
await fs.cp(path.join(repo,'components/vendor'),path.join(layer,'resources'),{recursive:true});
await buildCodex({repo,scratch,layer,output:scratch,version,build,shipNotices});
await buildBuiltin({root,repo,out,build,version,layout,suiteRoot});
console.log(out);
// Keep the development catalog separate from any configured production marketplace.
const meta=path.join(scratch,'.agents/plugins');
await fs.mkdir(meta,{recursive:true});
await fs.writeFile(path.join(meta,'marketplace.json'),JSON.stringify({
  name:'office-workspace-local',interface:{displayName:'Office Workspace local'},
  plugins:[{name:'officesdk',source:{source:'local',path:'./codex'},category:'Productivity',
    policy:{installation:'AVAILABLE',authentication:'ON_INSTALL'}}]
},null,2));
await fs.writeFile(path.join(out,'.mcp.json'),JSON.stringify({mcpServers:{officesdk:{
  command:process.execPath,args:[path.join(out,'server.mjs')],cwd:out
}}},null,2));
