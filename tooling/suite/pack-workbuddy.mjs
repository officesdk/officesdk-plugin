import {compactCardStyle} from '../../packages/workspace/delivery-theme.mjs';
import fs from 'node:fs/promises';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
export async function buildWorkBuddy({repo,scratch,layer,output,version,build,browser,shipNotices}) {
  const source=path.join(repo,'adapters/native/workbuddy');
  const dest=path.join(scratch,'workbuddy');
  await fs.cp(source,dest,{recursive:true});
  for(const file of ['package.json','.workbuddy-plugin/plugin.json','web/widget.html','web/saved-file.html','web/panel.html','web/native-toolbar.html']) {
    const name=path.join(dest,file);
    const old=JSON.parse(await fs.readFile(path.join(source,'package.json'))).version;
    await fs.writeFile(name,(await fs.readFile(name,'utf8')).replaceAll(old,version).replace('/* shared card layout */',()=>compactCardStyle));
  }
  const vendor=path.join(dest,'vendor');
  for(const file of ['resources','templates','skills','capabilities.json','kit-manifest.json','skills-catalog.json','whats-new.json']){
    await fs.cp(path.join(layer,file),path.join(vendor,file),{recursive:true});
  }
  // Package only the modules the native editor service imports from the shared release.
  for(const module of ['kit-host/src/index.mjs','core/src/index.mjs','dsh-adapter/src/host/selection.mjs','dsh-adapter/src/host/review-store.mjs','dsh-adapter/src/host/template-match.mjs','dsh-adapter/src/host/style-catalog.mjs']) {
    await build({entryPoints:[path.join(repo,'packages',module)],outfile:path.join(vendor,'packages',module),bundle:true,
      platform:'node',format:'esm',target:'node22',minify:true,legalComments:'inline'});
  }
  const rail=await browser(path.join(repo,'packages/workspace/editor-change-rail.mjs'));
  await fs.writeFile(path.join(dest,'web/change-rail.js'),rail);
  await shipNotices(dest,'workbuddy');
  const asset='officesdk-workbuddy-'+version+'.tar.gz';
  const archive=path.join(output,asset);
  execFileSync('python3',[path.join(repo,'tooling/suite/native-archive.py'),dest,archive]);
  const bytes=await fs.readFile(archive);
  return {kind:'workbuddy-market',asset,size:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex'),manifest:'.workbuddy-plugin/plugin.json',name:'officesdk'};
}
