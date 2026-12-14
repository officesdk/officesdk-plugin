import fs from 'node:fs/promises';
import {resourceFile} from './desktop.mjs';
import path from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

const run=promisify(execFile);
export async function materializeWasm(staging,editor) {
  const loader=await fs.readFile(path.join(staging,'resources/editor/zcode-editor.js'),'utf8');
  const required=new Set([...loader.matchAll(/mcp-([0-9a-f]{64})\.wasm/g)].map(x=>x[1]));
  if(!required.size)throw Error('Missing native module map for the ZCode viewer');
  async function visit(dir) {
    for(const entry of await fs.readdir(dir,{withFileTypes:true})){
      if(!required.size)return;
      const name=path.join(dir,entry.name);
      if(entry.isDirectory()){await visit(name);continue;}
      if(!entry.isFile()||!name.endsWith('.js'))continue;
      const code=await fs.readFile(name,'utf8');
      for(const [url] of code.matchAll(/data:application\/wasm;base64,[A-Za-z0-9+/=]+/g)){
        const digest=createHash('sha256').update(url).digest('hex');
        if(!required.has(digest))continue;
        const wasm=Buffer.from(url.slice(url.indexOf(',')+1),'base64');
        if(!wasm.subarray(0,4).equals(Buffer.from([0,97,115,109])))throw Error('Invalid OfficeSDK WebAssembly resource');
        await fs.writeFile(path.join(editor,'mcp-'+digest+'.wasm'),wasm);
        required.delete(digest);
      }
    }
  }
  await visit(editor);
  if(required.size)throw Error('ZCode editor module mismatch. Reinstall the matching OfficeSDK editor resources. Missing SHA-256: '+[...required].join(', '));
}
export async function prepareMarket(staging,target,engine,version) {
  const info = path.join(staging,'dist/build-info.json');
  const metadata = JSON.parse(await fs.readFile(info,'utf8'));
  metadata.platform = process.platform + '-' + process.arch;
  await fs.writeFile(info,JSON.stringify(metadata)+'\n');
  const editor=path.join(staging,'resources/office-kit');
  const copy={recursive:true,mode:fs.constants.COPYFILE_FICLONE};
  await fs.cp(engine.editor,editor,copy);
  await fs.cp(engine.kit,path.join(staging,'resources/kit'),copy);
  await materializeWasm(staging,editor);
  const localeFile=path.join(staging,'install-locale.mjs');
  const {enableHostEditorLocales}=await import(pathToFileURL(localeFile));
  await enableHostEditorLocales(path.join(staging,'resources/editor/bundle/offline-editor.js'),path.join(staging,'resources/editor/zcode-editor.js'));
  await fs.rm(localeFile);
  const wrapper=staging+'-market';
  await fs.mkdir(path.join(wrapper,'plugins'),{recursive:true});
  const manifest={name:'officesdk',owner:{name:'OfficeSDK'},plugins:[{name:'officesdk',source:'./plugins/officesdk',version,description:'OfficeSDK',category:'productivity'}]};
  await fs.writeFile(path.join(wrapper,'marketplace.json'),JSON.stringify(manifest,null,2)+'\n');
  await fs.rename(staging,path.join(wrapper,'plugins/officesdk'));
  await fs.rename(wrapper,staging);
}
export async function marketManager(target) {
  const entry=resourceFile('ZCode','glm/zcode.cjs');
  const command=entry?process.execPath:'zcode';
  const manage=async(...args)=>(await run(command,[...(entry?[entry]:[]),'plugins',...args],{timeout:90000,maxBuffer:4*1024*1024})).stdout;
  const list=async()=>JSON.parse(await manage('list','--json'));
  const known=JSON.parse(await manage('marketplace','list','--json')).find(x=>x.name==='officesdk');
  if(known && (known.source?.source!=='directory' || await fs.realpath(known.source.path)!==await fs.realpath(target)))throw Error('A different marketplace is registered as OfficeSDK');
  const rows=await list(),previous=rows.find(x=>x.id==='officesdk@officesdk');
  const legacy=rows.filter(x=>x.enabled&&['officesdk@officesdk-development','officesdk@officesdk-zcode-local'].includes(x.id));
  let added=false,installed=false;const disabled=[];
  return {
    async activate(version){
      if(!known){await manage('marketplace','add',target);added=true;}
      else await manage('marketplace','update','officesdk');
      if(previous)await manage('update','officesdk@officesdk');
      else {await manage('install','officesdk@officesdk');installed=true;}
      await manage('enable','officesdk@officesdk');
      const plugin=(await list()).find(x=>x.id==='officesdk@officesdk');
      if(!plugin?.enabled||plugin.version!==version||!plugin.declaredMcpServerNames?.includes('officesdk')||!plugin.mcpServerNames?.includes('plugin:officesdk:officesdk')||plugin.diagnostics?.length)throw Error('ZCode did not load OfficeSDK '+version);
      const source=path.join(target,'plugins/officesdk');
      if(!plugin.rootPath)throw Error('ZCode did not return the installed plugin location');
      for(const relative of ['dist/server.mjs','dist/editor.html','resources/editor/zcode-editor.js']){
        const candidate=await fs.readFile(path.join(source,relative));
        const current=await fs.readFile(path.join(plugin.rootPath,relative));
        if(!candidate.equals(current))throw Error('ZCode is still using another build of '+relative);
      }
      for(const item of legacy){await manage('disable',item.id);disabled.push(item.id);}
    },
    async rollback(){
      for(const id of disabled)await manage('enable',id);
      if(installed)await manage('uninstall','officesdk@officesdk','--force');
      if(added)await manage('marketplace','remove','officesdk');
      if(known&&previous){await manage('marketplace','update','officesdk');await manage('update',previous.id);await manage(previous.enabled?'enable':'disable',previous.id);}
    }
  };
}
