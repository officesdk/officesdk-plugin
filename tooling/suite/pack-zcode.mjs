import fs from 'node:fs/promises';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {fileHeaderRibbon} from '../../packages/workspace/file-header.mjs';

export async function buildZCode({repo,scratch,layer,output,version,browser,build}) {
  const input=path.join(repo,'adapters/native/zcode'), dest=path.join(scratch,'zcode');
  await fs.mkdir(dest);
  for(const f of ['.zcode-plugin','dist','hooks','skills','licenses','icon.svg','LICENSE','THIRD-PARTY-NOTICES.md']){
    await fs.cp(path.join(input,f),path.join(dest,f),{recursive:true});
  }
  for(const f of ['resources/editor','resources/host-fonts','whats-new.json','capabilities.json','kit-manifest.json','templates']){
    await fs.cp(path.join(layer,f),path.join(dest,f),{recursive:true});
  }
  await fs.copyFile(path.join(layer,'skills/shimo-docx/templates/blank.docx'),path.join(dest,'templates/blank.docx'));
  await fs.copyFile(path.join(repo,'adapters/shared/card-preview.py'),path.join(dest,'dist/card-preview.py'));
  for(const f of ['contact.mjs','native-file-actions.mjs'])await fs.copyFile(path.join(repo,'packages/workspace',f),path.join(dest,'dist',f));
  const old=JSON.parse(await fs.readFile(path.join(input,'dist/build-info.json'))).version;
  for(const f of ['.zcode-plugin/plugin.json','dist/build-info.json','dist/editor.html','dist/server.mjs']){
    const name=path.join(dest,f), text=await fs.readFile(name,'utf8');
    if(!text.includes(old))throw Error('Missing ZCode version in '+f);
    await fs.writeFile(name,text.replaceAll(old,version));
  }
  const infoPath=path.join(dest,'dist/build-info.json');
  const info=JSON.parse(await fs.readFile(infoPath,'utf8'));
  const {officeKit}=JSON.parse(await fs.readFile(path.join(dest,'kit-manifest.json'),'utf8'));
  await fs.writeFile(infoPath,JSON.stringify({...info,engine:officeKit.version}));
  // The upstream viewer is bundled. Keep the runtime choice explicit in the generated server.
  const server = path.join(dest,'dist/server.mjs');
  const source = await fs.readFile(server,'utf8');
  const executable = '"kit/offline-kit-runtime"';
  if (source.split(executable).length !== 2) throw Error('Unexpected ZCode engine entry');
  await fs.writeFile(server,source.replace(executable, 'process.platform==="win32"?"kit/offline-kit-runtime.exe":"kit/offline-kit-runtime"'));
  const workspace=await browser(path.join(input,'workspace.mjs'),'OfficeNative');
  const htmlPath=path.join(dest,'dist/editor.html');
  const theme=await fs.readFile(path.join(repo,'packages/core/src/browser/workspace-theme.css'),'utf8');
  const css=await fs.readFile(path.join(input,'host-appearance.css'),'utf8'),appearance=await fs.readFile(path.join(input,'host-appearance.js'),'utf8');
  let html=await fs.readFile(htmlPath,'utf8');
  html=html.replace('<script>',()=>'<script>'+workspace.replace(/<\/script/gi,'<\\/script')+'\n');
  html=html.replace('</head>',()=>'<style id="office-zcode-workspace-theme" media="screen">'+fileHeaderRibbon+theme+css+'</style><script>'+appearance+'</script></head>');
  // Preserve the panel request when Writer rejects the initial snapshot. Closing
  // the unmounted view discards no edits and the retry must not call panel_create.
  const openingFailure='catch(p){throw await Ae("panel_close",{id:u.id}).catch(()=>{}),U=null,tc=e';
  if(html.split(openingFailure).length!==2)throw Error('Unexpected ZCode panel open handler');
  html=html.replace(openingFailure,()=> 'catch(p){if(U===u&&OfficeNative.retryWriterImport(u,p,o.snapshotRetried)){'+
    'u.stopInputWatch?.();await Ae("panel_close",{id:u.id});if(U!==u)throw p;U=null;H("editor-root").replaceChildren();'+
    'return zn(e,false,n,{...o,requestId:r,snapshotRetried:true,restoreCreation:t})}throw await Ae("panel_close",{id:u.id}).catch(()=>{}),U=null,tc=e');
  const begin='t&&u.suite!=="presentation"&&await xe("documentUi",{beginCreation:';
  if(html.split(begin).length!==2 || html.split('...l,generating:!!t,requestId:r').length!==2)throw Error('Unexpected ZCode creation handler');
  html=html.replace(begin,'(t||o.restoreCreation)&&'+begin.slice(3))
    .replace('...l,generating:!!t,requestId:r','...l,generating:!!(t||o.restoreCreation),requestId:r');
  await fs.writeFile(htmlPath,html);
  const writer=await browser(path.join(input,'writer.mjs'),'OfficeZCodeWriter');
  const loader=await fs.readFile(path.join(input,'zcode-editor.js'),'utf8');
  const startup='a.suite==="sheet"?await Wn(e,_):await _.start()', declaration='async function Wn(';
  const factory='let r={document:nr,sheet:Hi,presentation:kr}';
  if(loader.split(factory).length!==2)throw Error('Unexpected ZCode agent factory');
  if(loader.split(startup).length!==2 || loader.split(declaration).length!==2)throw Error('Unexpected native renderer entry');
  await fs.writeFile(path.join(dest,'resources/editor/zcode-editor.js'),loader.replace(factory,'let r={document:OfficeZCodeWriter.documentAgent,sheet:OfficeZCodeWriter.sheetAgent,presentation:OfficeZCodeWriter.slideAgent}').replace(declaration,()=>writer+'\n'+declaration).replace(startup,()=>startup.replace('await _.start()','a.suite==="document"?await OfficeZCodeWriter.start(_,g,T.signal,h):await _.start()')));
  await build({entryPoints:[path.join(repo,'scripts/editor-locale-build.mjs')],bundle:true,format:'esm',platform:'node',target:'node22',outfile:path.join(dest,'install-locale.mjs')});
  const asset='officesdk-zcode-'+version+'.tar.gz', archive=path.join(output,asset);
  execFileSync('python3',[path.join(repo,'tooling/suite/native-archive.py'),dest,archive]);
  const bytes=await fs.readFile(archive);
  return {kind:'zcode-market',asset,size:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex'),manifest:'.zcode-plugin/plugin.json',name:'officesdk'};
}
