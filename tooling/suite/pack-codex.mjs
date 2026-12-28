import fs from 'node:fs/promises';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';

export async function buildCodex({repo,scratch,layer,output,version,build,shipNotices,includeOfficeIntent=false,officeQA}) {
  const source=path.join(repo,'adapters/native/codex');
  const dest=path.join(scratch,'codex');
  const recipe=path.join(dest,'assembly');
  const inputs=path.join(recipe,'adapters/native/codex');
  await fs.mkdir(inputs,{recursive:true});
  for(const f of ['package.json','package-lock.json'])await fs.copyFile(path.join(source,'build-deps',f),path.join(recipe,f));
  for(const name of ['web','scripts'])await fs.cp(path.join(source,name),path.join(inputs,name),{recursive:true});
  for(const name of ['scripts/editor-locale-build.mjs','scripts/sheet-formula-cache.mjs','scripts/sheet-range-geometry.mjs','packages/core/src','packages/workspace']) {
    await fs.cp(path.join(repo,name),path.join(recipe,name),{recursive:true,
      filter:f=>!['templates','portable-update.mjs'].includes(path.basename(f))});
  }
  await fs.copyFile(path.join(source,'assemble.mjs'),path.join(recipe,'assemble.mjs'));
  for(const f of ['LICENSE','THIRD-PARTY-NOTICES.md','icon.svg','skills','templates','.mcp.json','mcp.json','.codex-plugin','plugin.json'])await fs.cp(path.join(source,f),path.join(dest,f),{recursive:true});
  if (officeQA) {
    await fs.cp(officeQA,path.join(dest,'skills/office-qa'),{recursive:true,
      filter:file=>!['__pycache__','.DS_Store'].includes(path.basename(file))});
  }
  // Prompt access is opt-in for local validation. Keep ordinary builds unchanged.
  if(includeOfficeIntent === true){
    await fs.mkdir(path.join(dest,'hooks'),{recursive:true});
    for(const f of ['hooks.json','office-intent.cjs']){
      await fs.copyFile(path.join(source,'hooks',f),path.join(dest,'hooks',f));
    }
  }
  for(const f of ['.codex-plugin/plugin.json','plugin.json']){
    const name=path.join(dest,f),manifest=JSON.parse(await fs.readFile(name));
    manifest.version=version;
    if(includeOfficeIntent === true && f==='plugin.json'){
      manifest.extensions['com.openai'].hooks='./hooks/hooks.json';
    }
    await fs.writeFile(name,JSON.stringify(manifest,null,2)+'\n');
  }
  await fs.cp(path.join(layer,'skills'),path.join(dest,'styles'),{recursive:true});
  for(const file of ['resources/editor','resources/host-fonts'])await fs.cp(path.join(layer,file),path.join(dest,file),{recursive:true});
  // The Codex assembler verifies the upstream SDK before applying its own locale and Sheet patches.
  await fs.copyFile(path.join(repo,'components/vendor/editor/bundle/offline-editor.js'),
    path.join(dest,'resources/editor/bundle/offline-editor.js'));
  await fs.mkdir(path.join(dest,'web/icons'),{recursive:true});
  for(const ext of ['docx','xlsx','pptx'])await fs.copyFile(path.join(repo,'packages/workspace/icons/title',ext+'.png'),path.join(dest,'web/icons',ext+'.png'));
  await fs.copyFile(path.join(repo,'adapters/shared/card-preview.py'),path.join(dest,'web/card-preview.py'));
  const packages=path.join(repo,'packages');
  const result=await build({absWorkingDir:repo,entryPoints:[path.join(source,'src/server.mjs')],outfile:path.join(dest,'server.mjs'),bundle:true,platform:'node',format:'esm',target:'node22',minify:true,metafile:true,
    nodePaths:[path.join(repo,'tooling/node_modules')],alias:{zod:path.join(repo,'tooling/node_modules/zod'),'@kit':path.join(packages,'kit-host/src/index.mjs'),'@core':path.join(packages,'core/src'),'@dsh':path.join(packages,'dsh-adapter/src/host')},
    define:{OFFICESDK_QA:JSON.stringify(Boolean(officeQA))},
    banner:{js:"import {createRequire as bundleRequire} from 'node:module';const require=bundleRequire(import.meta.url);"}});
  const modules=new Set(Object.keys(result.metafile.inputs).map(name=>name.match(/node_modules\/((?:@[^/]+\/)?[^/]+)\//)?.[1]).filter(Boolean));
  await shipNotices(dest,'codex',modules);
  const delivery=await build({entryPoints:[path.join(repo,'adapters/shared/delivery-app.mjs')],bundle:true,platform:'browser',format:'iife',target:'chrome126',write:false,define:{OFFICE_VERSION:JSON.stringify(version),NATIVE_DELIVERY_OPEN:'false',DELIVERY_RESERVED_HEIGHT:'200'}});
  await fs.writeFile(path.join(dest,'web/delivery.html'),'<!doctype html><html><head><meta charset="UTF-8"><title>OfficeSDK</title></head><body><div role="status"></div><script>'+delivery.outputFiles[0].text.replace(/<\/script/gi,'<\\/script')+'</script></body></html>');
  const asset='officesdk-codex-'+version+'.tar.gz',archive=path.join(output,asset);
  execFileSync('python3',[path.join(repo,'tooling/suite/native-archive.py'),dest,archive]);
  const bytes=await fs.readFile(archive);
  return {kind:'codex-market',asset,size:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex'),manifest:'.codex-plugin/plugin.json',name:'officesdk'};
}
