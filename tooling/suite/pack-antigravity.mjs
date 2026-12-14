import fs from 'node:fs/promises';
import path from 'node:path';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {fileHeaderRibbon,fileMenuStyle,websiteLink,websiteStyle} from '../../packages/workspace/file-header.mjs';

export async function buildAntigravity({repo,scratch,layer,output,version,build,shipNotices}) {
  const source=path.join(repo,'adapters/native/antigravity');
  const dest=path.join(scratch,'antigravity');
  await fs.mkdir(dest);
  for(const item of ['plugin.json','mcp_config.json','skills','styles','templates','LICENSE','assets','THIRD-PARTY-NOTICES.md']) {
    await fs.cp(path.join(source,item),path.join(dest,item),{recursive:true});
  }
  await fs.cp(path.join(layer,'skills/shimo-pptx'),path.join(dest,'styles/shimo-pptx'),{recursive:true});
  const manifestPath=path.join(dest,'plugin.json');
  const manifest=JSON.parse(await fs.readFile(manifestPath,'utf8'));
  manifest.version=version;
  await fs.writeFile(manifestPath,JSON.stringify(manifest,null,2)+'\n');
  const options={absWorkingDir:repo,preserveSymlinks:true,nodePaths:[path.join(repo,'tooling/node_modules')],bundle:true,metafile:true,
    loader:{'.png':'dataurl'},alias:{'@baseline':path.join(repo,'packages'),zod:path.join(repo,'tooling/node_modules/zod')},define:{OFFICE_VERSION:JSON.stringify(version)}};
  const modules=new Set();
  async function compile(entry, optionsForEntry) {
    const result=await build({...options,entryPoints:[path.join(source,'src',entry)],...optionsForEntry});
    for(const input of Object.keys(result.metafile.inputs)) {
      const name=input.match(/(?:^|\/)node_modules\/((?:@[^/]+\/)?[^/]+)\//);
      if(name)modules.add(name[1]);
    }
    return result.outputFiles?.[0]?.text;
  }
  await compile('server.mjs',{outfile:path.join(dest,'scripts/server.mjs'),platform:'node',format:'esm',target:'node22',
    banner:{js:"import {createRequire} from 'node:module';const require=createRequire(import.meta.url);"}});
  await compile('shell.js',{outfile:path.join(dest,'web/shell.js'),platform:'browser',format:'iife',target:'chrome125',minify:true});
  const view=await compile('view.mjs',{platform:'browser',format:'iife',target:'chrome125',write:false,minify:true});
  const read=file=>fs.readFile(path.join(source,'src',file),'utf8');
  await fs.writeFile(path.join(dest,'web/view.html'),(await read('view.html')).replace('/*APP*/',()=>view.replace(/<\/script/gi,'<\\/script')));
  let css=websiteStyle+fileMenuStyle+fileHeaderRibbon;
  for(const [suite,ext] of [['document','docx'],['sheet','xlsx'],['presentation','pptx']]) {
    const icon=await fs.readFile(path.join(repo,'packages/workspace/icons/title',ext+'.png'));
    css+='header[data-suite="'+suite+'"] .file-icon{background-image:url(data:image/png;base64,'+icon.toString('base64')+')}\n';
  }
  const shell=(await read('shell.html')).replace('</style>',()=>css+'</style>').replace('    <div id="menu"',()=>websiteLink+'\n    <div id="menu"');
  await fs.writeFile(path.join(dest,'web/shell.html'),shell);
  await fs.cp(path.join(layer,'resources'),path.join(dest,'resources'),{recursive:true});
  const page=path.join(dest,'resources/kit-page');
  await fs.copyFile(path.join(source,'src/kit-appearance.js'),path.join(page,'antigravity.js'));
  await fs.copyFile(path.join(source,'src/kit-appearance.css'),path.join(page,'antigravity.css'));
  const html=path.join(page,'index.html');
  await fs.writeFile(html,(await fs.readFile(html,'utf8')).replace('</head>','<script src="./antigravity.js"></script><link rel="stylesheet" media="screen" href="./antigravity.css"></head>'));
  await shipNotices(dest,'antigravity',modules);
  const asset='officesdk-antigravity-'+version+'.tar.gz';
  const archive=path.join(output,asset);
  execFileSync('python3',[path.join(repo,'tooling/suite/native-archive.py'),dest,archive]);
  const bytes=await fs.readFile(archive);
  return {kind:'file-host',asset,size:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex'),manifest:'plugin.json',name:manifest.name};
}
