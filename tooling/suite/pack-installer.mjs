import {writePersonalSkills} from './native-skills.mjs';
import {normalizePackageFiles} from './package-permissions.mjs';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {fileURLToPath} from 'node:url';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
const repo=fileURLToPath(new URL('../../',import.meta.url));
const output=path.resolve(process.argv[2]||'.');
const root=await fs.mkdtemp(path.join(os.tmpdir(),'officesdk-installer-'));
try {
  const pkg=path.join(root,'package');
  await fs.cp(path.join(repo,'packages/installer'),pkg,{recursive:true});
  const manifest=JSON.parse(await fs.readFile(path.join(pkg,'package.json'),'utf8'));
  const routes=JSON.parse(await fs.readFile(path.join(output,'routes.json'),'utf8'));
  for(const [host,route] of Object.entries(routes)){

    const expected=route.kind==='dsh-npm'?'officesdk-officesdk-plugin-dsh-'+manifest.version+'.tgz':route.kind==='personal-import'?'officesdk-hermes-'+manifest.version+'.tar.gz':route.kind==='vsix'?'officesdk-ide-'+manifest.version+'.vsix':'officesdk-'+host+'-'+manifest.version+'.tar.gz';
    if(route.asset!==expected)throw Error('Invalid release asset '+route.asset);
    const bytes=await fs.readFile(path.join(output,expected));
    if(bytes.length!==route.size||createHash('sha256').update(bytes).digest('hex')!==route.sha256) throw Error('Digest mismatch for '+expected);
  }
  await fs.writeFile(path.join(pkg,'routes.json'),JSON.stringify(routes,null,2)+'\n');
  await fs.cp(path.join(repo,'packages/dsh-adapter/src/host/fetch'),path.join(pkg,'runtime'),{recursive:true});
  await fs.copyFile(path.join(repo,'components/kit-manifest.json'),path.join(pkg,'kit-manifest.json'));
  await fs.cp(path.join(repo,'adapters/native/personal'),path.join(pkg,'personal'),{recursive:true});
  await writePersonalSkills(path.join(pkg,'personal'));
  manifest.files.push('personal','runtime','kit-manifest.json','NOTICE');
  await fs.writeFile(path.join(pkg,'package.json'),JSON.stringify(manifest,null,2)+'\n');
  await normalizePackageFiles(pkg, manifest.bin);
  execFileSync('npm',['pack','--pack-destination',output],{cwd:pkg,stdio:'inherit'});
} finally { await fs.rm(root,{recursive:true,force:true}); }
