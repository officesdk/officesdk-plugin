import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

const root=fileURLToPath(new URL('../../',import.meta.url));
const [dsh,output]=process.argv.slice(2);
if(!dsh||!output)throw Error('Pass the built DSH package and release directory');
const folder=path.resolve(output);
await fs.mkdir(folder,{recursive:true});
const tar=path.join(folder,path.basename(dsh));
if(path.resolve(dsh)!==tar)await fs.copyFile(dsh,tar);
for(const [script,args] of [
  ['pack-file-hosts.mjs',[tar,folder]],
  ['pack-installer.mjs',[folder]],
  ['verify-release-set.mjs',[folder]],
]){
  execFileSync(process.execPath,[path.join(root,'tooling/suite',script),...args],{stdio:'inherit'});
}
const routes=JSON.parse(await fs.readFile(path.join(folder,'routes.json'),'utf8'));
const {version}=JSON.parse(await fs.readFile(path.join(root,'packages/installer/package.json'),'utf8'));
const assets=new Set(['routes.json','officesdk-officesdk-plugin-'+version+'.tgz',...Object.values(routes).map(r=>r.asset)]);
const checks=[];
for(const asset of [...assets].sort()){
  const hash=createHash('sha256').update(await fs.readFile(path.join(folder,asset))).digest('hex');
  checks.push(hash+'  '+asset);
}
await fs.writeFile(path.join(folder,'SHA256SUMS'),checks.join('\n')+'\n');
