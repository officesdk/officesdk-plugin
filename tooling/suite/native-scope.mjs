// 1.0.10 ships new workflows only in DSH. Native builds keep the public 1.0.9
// adapter contract, with current runtime, document, formula and host fixes.
import fs from 'node:fs/promises';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {adaptNativeSkills} from './native-skills.mjs';
import {bundleKitPage} from './bundle-adapter.mjs';
import {obfuscateText} from './obfuscate.mjs';

const baseline = '9f3a3f71ddbad0b3208b3d9b3d37a72dd71c70ac';
const nativeBase = [
  'packages/dsh-adapter/src', 'packages/dsh-adapter/locale',
  'packages/workspace/change-rail.mjs', 'packages/workspace/rail-styles.mjs',
  ...['agent-status','creation-surface','presentation-generation','selection-ui']
    .map(name => 'packages/core/src/browser/' + name + '.mjs'),
];

export async function prepareNativeScope({source, repo, layer, esbuild, obfuscator}) {
  // The Codex recipe ships sources for a local rebuild. Stage the same files
  // that are used by esbuild, including for hosts that build their own page.
  await fs.mkdir(repo, {recursive:true});
  for (const dir of ['adapters','scripts','packages/core/src','packages/kit-host/src','packages/workspace']) {
    await fs.cp(path.join(source,dir),path.join(repo,dir),{recursive:true,
      filter: file => !['file-versions.mjs','office-audit.mjs','__pycache__','node_modules'].includes(path.basename(file))});
  }
  for (const dir of ['components','tooling']) await fs.symlink(path.join(source,dir),path.join(repo,dir),'junction');
  const gitRoot = process.env.OFFICESDK_NATIVE_BASE_REPO || source;
  // Never silently substitute the current DSH sources in a shallow checkout.
  const archive = execFileSync('git',['--no-replace-objects','-C',gitRoot,'archive','--format=tar',baseline,'--',...nativeBase],
    {maxBuffer:32*1024*1024});
  execFileSync('tar',['-xf','-','-C',repo],{input:archive});
  const adapter = path.join(repo,'packages/dsh-adapter');
  await fs.copyFile(path.join(source,'packages/dsh-adapter/package.json'),path.join(adapter,'package.json'));
  for (const module of ['host/document', 'host/template-match', 'host/gbt9704', 'host/official-document',
    'tools/document', 'tools/spreadsheet', 'skills/catalog']) {
    const file = 'src/'+module+'.mjs';
    await fs.copyFile(path.join(source,'packages/dsh-adapter',file),path.join(adapter,file));
  }
  await adaptNativeSkills({repo,layer});
  const notes = path.join(layer,'whats-new.json');
  const history = JSON.parse(await fs.readFile(notes));
  const latest = history.entries[0];
  if (latest?.version === 'unreleased' || latest?.version === JSON.parse(await fs.readFile(path.join(adapter,'package.json'))).version) {
    // Native clients show the shared Word and Excel notes only.
    const shared = latest.highlights.map((_, i) => i).filter(i => !/DeepSeek Harness|\bDSH\b/.test(latest.highlights[i]));
    latest.highlights = shared.map(i => latest.highlights[i]);
    latest.highlightsEn = shared.map(i => latest.highlightsEn[i]);
  }
  await fs.writeFile(notes, JSON.stringify(history,null,2)+'\n');

  await bundleKitPage({repo,esbuild});
  const page = path.join(adapter,'resources/kit-page');
  const js = path.join(page,'kit-page.js');
  await fs.writeFile(js,obfuscateText(obfuscator,await fs.readFile(js,'utf8')));
  const nativePage = path.join(layer,'resources/kit-page');
  await fs.rm(nativePage,{recursive:true});
  await fs.rename(page,nativePage);
}
