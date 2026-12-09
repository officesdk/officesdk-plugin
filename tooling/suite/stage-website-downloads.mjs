// Run after packing the release. Stage verified, immutable artifacts in the website checkout before publishing to npm.
import {createHash, randomUUID} from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import {hosts} from '../../packages/installer/bin/hosts.mjs';

const [releaseDir, coreArchive, downloads] = process.argv.slice(2);
if (!downloads) throw Error('Usage: node tooling/suite/stage-website-downloads.mjs <packed-release-dir> <core-archive-directory> <website-public/downloads>');
const readJSON = async file => JSON.parse(await fs.readFile(file, 'utf8'));
const {version} = await readJSON(new URL('../../packages/installer/package.json', import.meta.url));
const manifest = await readJSON(new URL('../../components/kit-manifest.json', import.meta.url));
const routes = await readJSON(path.join(releaseDir, 'routes.json'));
const {officeKit} = await readJSON(new URL('../../components/office-kit.json', import.meta.url));
const isFolder = (await fs.stat(coreArchive)).isDirectory();
const platforms = new Set(Object.values(routes).flatMap(route => route.platforms ?? []));
if (!platforms.size) platforms.add('darwin-arm64');
if (platforms.size > 1 && !isFolder) throw Error('Supply the directory containing all desktop engine archives');

async function stage(source, folder, file, size, sha256) {
  if (path.basename(file) !== file) throw Error('Invalid artifact name: ' + file);
  const bytes = await fs.readFile(source);
  if (bytes.length !== size || createHash('sha256').update(bytes).digest('hex') !== sha256) throw Error('Invalid source: ' + file);
  await fs.mkdir(folder, {recursive:true});
  const dest = path.join(folder, file);
  const scratch = path.join(folder, '.' + randomUUID());
  try {
    await fs.writeFile(scratch, bytes, {flag:'wx'});
    try { await fs.link(scratch, dest); }
    catch (error) {
      if (error.code !== 'EEXIST') throw error;
      if (!(await fs.readFile(dest)).equals(bytes)) throw Error('Published URL already has different bytes: ' + dest);
    }
  } finally { await fs.rm(scratch, {force:true}); }
  console.log(file + ' ' + sha256);
}

const assets = new Set();
for (const host of hosts) {
  const route = routes[host];
  if (!route) throw Error('Incomplete release: missing ' + host);
  if (route.kind === 'dsh-npm' || assets.has(route.asset)) continue;
  await stage(path.join(releaseDir, route.asset), path.join(downloads, 'plugins', version), route.asset, route.size, route.sha256);
  assets.add(route.asset);
}
for (const platform of platforms) {
  const engine = manifest.kit[platform];
  if (!officeKit.platforms.includes(platform) || !engine?.binary) throw Error('Missing engine for ' + platform);
  const sha = Buffer.from(engine.sha256.replace(/^sha256-/, ''), 'base64').toString('hex');
  const source = isFolder ? path.join(coreArchive, engine.file) : coreArchive;
  await stage(source, path.join(downloads, 'core', manifest.officeKit.version), engine.file, engine.size, sha);
}
