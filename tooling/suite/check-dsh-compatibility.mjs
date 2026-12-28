#!/usr/bin/env node
// Check an unpacked adapter against each supplied DSH installation with its own loader.
// node tooling/suite/check-dsh-compatibility.mjs <adapter> <dsh-root> [<dsh-root> ...]
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [adapter, ...roots] = process.argv.slice(2);
if (!roots.length) throw Error('Pass the adapter directory and DSH roots containing node_modules.');
const json = file => JSON.parse(readFileSync(file, 'utf8'));
const manifest = json(join(adapter, 'package.json'));
const range = manifest.engines.dsh;
assert.equal(json(join(adapter, 'capabilities.json')).requires.dsh, range);
const accepted = ['0.2.1-rc.3', '0.2.1', '0.2.2-rc.5', '0.3.0-rc.1', '0.3.0-rc.2', '0.3.0-rc.5', '0.3.0', '0.3.1', '0.4.0-rc.1', '0.4.0-rc.10', '0.4.0', '0.4.1'];
const rejected = ['0.2.1-rc.2', '0.3.0-beta.1', '0.3.0-rc.0', '0.4.0-0', '0.4.0-alpha.3', '0.4.0-rc.0', '0.5.0-0', '0.5.0-rc.1', '0.5.0', '1.0.0'];

for (const root of roots) {
  const host = createRequire(resolve(root, 'package.json'));
  const boot = host.resolve('@deepseek-ai/dsh-app-boot');
  const { evaluatePluginCompatibility, getDshRuntimeVersion } = await import(pathToFileURL(boot));
  const semver = createRequire(boot)('semver');
  const runtime = getDshRuntimeVersion();
  assert.equal(evaluatePluginCompatibility(manifest), undefined, 'incompatible DSH ' + runtime);
  for (const version of [...accepted, ...rejected]) {
    const unmet = evaluatePluginCompatibility(manifest, {}, version);
    assert.equal(unmet === undefined, accepted.includes(version), 'unexpected admission for DSH ' + version);
  }
  // An explicit engines.dsh takes precedence over all peers in DSH. Verify peers separately.
  const peers = {};
  for (const [name, requirement] of Object.entries(manifest.peerDependencies)) {
    if (!name.startsWith('@deepseek-ai/')) continue;
    if (name.startsWith('@deepseek-ai/dsh-')) assert.equal(requirement, range, name);
    const { version } = json(join(root, 'node_modules', name, 'package.json'));
    assert.ok(semver.satisfies(version, requirement, { includePrerelease: true }), name + '@' + version + ' requires ' + requirement);
    peers[name] = version;
  }
  console.log(JSON.stringify({ plugin: manifest.version, runtime, range, accepted, rejected, peers }));
}
