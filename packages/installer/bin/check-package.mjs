import {readFile,access} from 'node:fs/promises';
const root=new URL('../',import.meta.url);
try {
  const routes=JSON.parse(await readFile(new URL('routes.json',root)));
  await Promise.all(['runtime/runtime.mjs','kit-manifest.json','NOTICE'].map(file=>access(new URL(file,root))));
  if(!routes.dsh || !Object.values(routes).some(route=>route.asset))throw Error('Missing native packages');
} catch(cause) {
  throw Error('Assemble the verified native assets with tooling/suite/pack-installer.mjs before packing OfficeSDK.',{cause});
}
