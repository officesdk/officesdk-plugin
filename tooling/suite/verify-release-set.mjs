import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {hosts} from '../../packages/installer/bin/hosts.mjs';

const folder=path.resolve(process.argv[2]||'.');
const manifest=JSON.parse(await fs.readFile(new URL('../../packages/installer/package.json',import.meta.url)));
const common=path.join(folder,'officesdk-officesdk-plugin-'+manifest.version+'.tgz');
const member=name=>JSON.parse(execFileSync('tar',['-xOzf',common,'package/'+name],{encoding:'utf8'}));
const packed=member('package.json');
if(packed.name!==manifest.name || packed.version!==manifest.version)throw Error('Wrong installer');
const routes=member('routes.json');
const missing=hosts.filter(host=>!Object.hasOwn(routes,host));
const checked=[];
for(const [host,route] of Object.entries(routes)) {
  if(!hosts.includes(host)||!route.asset||path.basename(route.asset)!==route.asset)throw Error('Invalid route for '+host);
  const bytes=await fs.readFile(path.join(folder,route.asset));
  if(bytes.length!==route.size||createHash('sha256').update(bytes).digest('hex')!==route.sha256)throw Error('Invalid release asset for '+host);
  checked.push(host);
}
if (!missing.length) execFileSync('python3',[fileURLToPath(new URL('./verify-host-scope.py',import.meta.url)), folder, common],{stdio:['ignore','inherit','inherit']});
console.log(JSON.stringify({version:packed.version,verifiedAssetsFor:checked,missing,complete:missing.length===0},null,2));
if(missing.length)process.exitCode=1;
