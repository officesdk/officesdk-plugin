import fs from 'node:fs/promises';
import {createReadStream} from 'node:fs';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {createRequire} from 'node:module';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {buildZCode} from './pack-zcode.mjs';
import {buildCodex} from './pack-codex.mjs';
import {buildWorkBuddy} from './pack-workbuddy.mjs';
import {buildAntigravity} from './pack-antigravity.mjs';
import {extractTar} from '../../packages/dsh-adapter/src/host/fetch/tar.mjs';
import {prepareNativeScope} from './native-scope.mjs';

const source = fileURLToPath(new URL('../../',import.meta.url));
const requireTool = createRequire(new URL('../package.json',import.meta.url));
const {build:esbuild} = requireTool('esbuild');
const read = async file => JSON.parse(await fs.readFile(file,'utf8'));
const version = (await read(path.join(source,'packages/installer/package.json'))).version;
const [sourceTar, output] = process.argv.slice(2);
if (!sourceTar || !output) throw Error('Supply the DSH release tarball and output directory');
const scratch = await fs.realpath(await fs.mkdtemp(path.join(tmpdir(),'officesdk-release-')));
const layer = path.join(scratch,'release');
const repo = path.join(scratch,'native-source');
const build = options => esbuild({absWorkingDir:repo,preserveSymlinks:true,...options});
const shared = path.join(repo,'packages/workspace');
const routes = {dsh:{kind:'dsh-npm',package:'@officesdk/officesdk-plugin-dsh'}};
async function browser(entry, globalName) {
  const result = await build({entryPoints:[entry],bundle:true,write:false,nodePaths:[path.join(repo,'tooling/node_modules')],platform:'browser',target:'chrome125',
    format:globalName?'iife':'esm',globalName,loader:{'.png':'dataurl'},minify:true,
    define:{OFFICE_VERSION:JSON.stringify(version)}});
  return result.outputFiles[0].text;
}
async function shipNotices(destination, host, extraModules=[]) {
  const modules = ['react','react-dom','scheduler'];
  if (host==='hermes') modules.push('@deepseek-ai/dsh-atomic-write','@deepseek-ai/schemastery','@deepseek-ai/cosmokit','@standard-schema/spec');
  if (host==='grok') modules.push('@modelcontextprotocol/sdk','ajv','ajv-formats','fast-deep-equal','fast-uri','json-schema-traverse','zod-to-json-schema','zod');
  const dir = path.join(destination,'licenses');
  await fs.mkdir(dir,{recursive:true});
  const entries=[];
  for (const name of new Set([...modules,...extraModules])) {
    const source=path.join(repo,'tooling/node_modules',name);
    const metadata=await read(path.join(source,'package.json'));
    const file=name.replace('@','').replace('/','-')+'-LICENSE.txt';
    const upstream=(await fs.readdir(source)).find(x=>/^licen[cs]e(?:\.(?:md|txt))?$/i.test(x));
    if(!upstream)throw Error('Missing upstream license for '+name);
    await fs.copyFile(path.join(source,upstream),path.join(dir,file));
    entries.push('- '+name+' '+metadata.version+' · [License](licenses/'+file+')');
  }
  const notices=path.join(destination,'THIRD-PARTY-NOTICES.md');
  const original=await fs.readFile(notices,'utf8');
  await fs.writeFile(notices,original.replace('See the license files in the licenses directory.',entries.join('\n')));
}
async function prepend(file, code) {
  await fs.writeFile(file,code+'\n'+await fs.readFile(file,'utf8'));
}
async function pack() {
  await fs.mkdir(output,{recursive:true});
  await extractTar(createReadStream(sourceTar),layer,{gzip:true,strip:'package'});
  const base = await read(path.join(layer,'package.json'));
  if(base.name!=='@officesdk/officesdk-plugin-dsh'||base.version!==version) throw Error('Mismatched OfficeSDK source package');
  await prepareNativeScope({source,repo,layer,esbuild:build,obfuscator:requireTool('javascript-obfuscator')});
  if (process.argv[4] === '--office-qa-only') {
    // Isolate the pilot from the release routes, DSH catalog and normal host packages.
    const officeQA=path.join(source,'packages/office-qa');
    return await buildCodex({repo,scratch,layer,output,version:version+'-qa.local.1',build,shipNotices,officeQA});
  }
  const dshBytes=await fs.readFile(sourceTar);
  routes.dsh.asset='officesdk-officesdk-plugin-dsh-'+version+'.tgz';
  routes.dsh.size=dshBytes.length;
  routes.dsh.sha256=createHash('sha256').update(dshBytes).digest('hex');
  for(const host of ['hermes','minimax']) {
    const input = path.join(repo,'adapters/native',host);
    const dest = path.join(scratch,host);
    await fs.cp(input,dest,{recursive:true});
    const hermes = host==='hermes';
    await fs.copyFile(path.join(layer,'kit-manifest.json'),path.join(dest,'kit-manifest.json'));
    if (!hermes) await fs.cp(path.join(layer,'skills/shimo-pptx'),path.join(dest,'styles/shimo-pptx'),{recursive:true});
    const resources = path.join(dest,hermes?'resources':'miniapp/client/resources');
    const server = path.join(dest,hermes?'runtime':'miniapp/node');
    const templates = hermes?path.join(dest,'templates'):path.join(server,'templates');
    await fs.cp(path.join(layer,'resources'),resources,{recursive:true});
    await fs.mkdir(templates,{recursive:true});
    await fs.copyFile(path.join(layer,'skills/shimo-docx/templates/blank.docx'),path.join(templates,'blank.docx'));
    for(const type of ['xlsx','pptx']) await fs.copyFile(path.join(layer,'templates','blank.'+type),path.join(templates,'blank.'+type));
    await fs.copyFile(path.join(repo,'adapters/shared/card-preview.py'),path.join(server,'card-preview.py'));
    for(const name of ['contact.mjs','native-file-actions.mjs']) await fs.copyFile(path.join(shared,name),path.join(server,name));
    const manifest = hermes?'package.json':'.minimax-plugin/plugin.json';
    const previous = (await read(path.join(dest,manifest))).version;
    const files = hermes?['plugin.yaml',manifest,'runtime/server.mjs','runtime/baseline.json','desktop/plugin.js','dashboard/plugin_api.py']:[manifest,'miniapp/node/mcp.mjs','mcp/prepare-file.mjs'];
    for(const name of files) {
      const file = path.join(dest,name), text=await fs.readFile(file,'utf8');
      if(!text.includes(previous)) throw Error('Missing version field in '+name);
      await fs.writeFile(file,text.replaceAll(previous,version));
    }
    if(hermes) {
      const api = path.join(input,'runtime/host-api.mjs'), adapter=path.join(repo,'packages/dsh-adapter/src');
      const alias=Object.fromEntries(['dsh-typert-protocol','dsh-sandbox','dsh-home-paths','dsh-tools'].map(name=>['@deepseek-ai/'+name,api]));
      // Keep esbuild's module labels relative to this checkout even when a worktree shares dependencies.
      const modules=path.join(repo,'tooling/node_modules'), realModules=await fs.realpath(modules);
      for(const name of ['@deepseek-ai/dsh-atomic-write','@deepseek-ai/schemastery']) {
        const relative=path.relative(realModules,await fs.realpath(requireTool.resolve(name)));
        if(relative.startsWith('..'+path.sep)||path.isAbsolute(relative)) throw Error('Dependency outside tooling/node_modules: '+name);
        alias[name]=path.join(modules,relative);
      }
      for(const part of ['host','tools']) await build({absWorkingDir:repo,preserveSymlinks:true,entryPoints:[path.join(adapter,part,'index.mjs')],outfile:path.join(dest,'lib',part,'index.mjs'),alias,bundle:true,platform:'node',format:'esm',target:'node22',minifyWhitespace:true,minifySyntax:true,keepNames:true,legalComments:'inline'});
      await prepend(path.join(dest,'runtime/panel.js'),await browser(path.join(adapter,'client/plugin.mjs'),'OfficeNativeDSH'));
      await prepend(path.join(dest,'desktop/plugin.js'),await browser(path.join(input,'desktop/card.mjs'),'OfficeHermesCard'));
      for(const name of ['download-sources.json','whats-new.json','capabilities.json']) await fs.copyFile(path.join(layer,name),path.join(dest,name));
    } else {
      await fs.writeFile(path.join(dest,'miniapp/client/app.js'),await browser(path.join(input,'miniapp/client/app.js')));
    }
    await shipNotices(dest,host);
    const asset='officesdk-'+host+'-'+version+'.tar.gz';
    const archive=path.join(output,asset);
    execFileSync('python3',[path.join(repo,'tooling/suite/native-archive.py'),dest,archive]);
    const bytes=await fs.readFile(archive);
    routes[host]={kind:'file-host',asset,sha256:createHash('sha256').update(bytes).digest('hex'),size:bytes.length,manifest,name:(await read(path.join(dest,manifest))).name};
  }
  // Personal plugins share the same verified editor archive and add their host's native manifest at installation.
  for(const host of ['kimi','qwen','doubao'])
    routes[host]={...routes.hermes,kind:'personal-import'};
  routes.zcode=await buildZCode({repo,scratch,layer,output,version,build,browser});
  routes.codex=await buildCodex({repo,scratch,layer,output,version,build,shipNotices});
  routes.workbuddy=await buildWorkBuddy({repo,scratch,layer,output,version,build,browser,shipNotices});
  routes.antigravity=await buildAntigravity({repo,scratch,layer,output,version,build,browser,shipNotices});
  const grokSource=path.join(repo,'adapters/native/grok');
  const vsixStage=path.join(scratch,'ide');
  await fs.cp(grokSource,vsixStage,{recursive:true});
  const grokManifest=await read(path.join(vsixStage,'package.json'));
  const oldVersion=grokManifest.version;
  grokManifest.version=version;
  await fs.writeFile(path.join(vsixStage,'package.json'),JSON.stringify(grokManifest,null,2)+'\n');
  const xml=path.join(vsixStage,'.vsixmanifest');
  await fs.writeFile(xml,(await fs.readFile(xml,'utf8')).replace('Version="'+oldVersion+'"','Version="'+version+'"'));
  const core=await read(path.join(layer,'kit-manifest.json'));
  const {officeKit} = await read(path.join(repo,'components/office-kit.json'));
  if (core.officeKit.version !== officeKit.version) throw Error('Engine version differs from the pinned release');
  const binaries = {};
  for (const platform of officeKit.platforms) {
    const entry = core.kit[platform];
    if (!entry?.binary || !entry.files[entry.binary]?.executable) throw Error('Missing desktop engine for '+platform);
    binaries[platform] = entry.binary;
  }
  await fs.writeFile(path.join(vsixStage,'engine-version.json'),JSON.stringify({version:officeKit.version,binaries}));
  await fs.cp(path.join(layer,'resources'),path.join(vsixStage,'resources'),{recursive:true});
  await fs.mkdir(path.join(vsixStage,'delivery'));
  await fs.copyFile(path.join(repo,'adapters/shared/card-preview.py'),path.join(vsixStage,'delivery/card-preview.py'));
  const delivery=await build({entryPoints:[path.join(repo,'adapters/shared/delivery-app.mjs')],bundle:true,platform:'browser',format:'iife',target:'chrome126',write:false,
    define:{OFFICE_VERSION:JSON.stringify(version),NATIVE_DELIVERY_OPEN:'true',DELIVERY_RESERVED_HEIGHT:'0'}});
  await fs.writeFile(path.join(vsixStage,'delivery/delivery.html'),'<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>OfficeSDK</title></head><body><div role="status"></div><script>'+delivery.outputFiles[0].text.replace(/<\/script/gi,'<\\/script')+'</script></body></html>');
  await fs.writeFile(path.join(vsixStage,'webview.js'),await browser(path.join(grokSource,'webview.js'),'OfficeWebview'));
  const kitPage=path.join(vsixStage,'resources/kit-page');
  await fs.writeFile(path.join(kitPage,'native-view.js'),await browser(path.join(grokSource,'view.mjs'),'OfficeGrokView'));
  const html=path.join(kitPage,'index.html');
  await fs.writeFile(html,(await fs.readFile(html,'utf8')).replace('</head>','<script defer src="./native-view.js"></script></head>'));
  for(const file of ['contact.mjs','host-interactions.mjs','native-file-actions.mjs'])await fs.copyFile(path.join(shared,file),path.join(vsixStage,file));
  await fs.copyFile(path.join(layer,'skills/shimo-docx/templates/blank.docx'),path.join(vsixStage,'templates/blank.docx'));
  await fs.copyFile(path.join(layer,'templates/blank.pptx'),path.join(vsixStage,'templates/blank.pptx'));
  for(const file of ['skills','office-tasks.mdc'])await fs.cp(path.join(repo,'adapters/native/cursor',file),path.join(vsixStage,'cursor',file),{recursive:true});
  await shipNotices(vsixStage,'grok');
  const asset='officesdk-ide-'+version+'.vsix';
  execFileSync('python3',[path.join(repo,'tooling/suite/native-vsix.py'),vsixStage,path.join(output,asset)]);
  const vsix=await fs.readFile(path.join(output,asset));
  for(const host of ['grok','cursor'])routes[host]={kind:'vsix',asset,name:grokManifest.publisher+'.'+grokManifest.name,size:vsix.length,sha256:createHash('sha256').update(vsix).digest('hex')};
  // Route by the pinned engine manifest. Host-specific prerequisites are checked at setup.
  for (const route of Object.values(routes)) route.platforms = [...officeKit.platforms];
  await fs.writeFile(path.join(output,'routes.json'),JSON.stringify(routes,null,2)+'\n');
}
try { await pack(); } finally { await fs.rm(scratch,{recursive:true,force:true}); }
