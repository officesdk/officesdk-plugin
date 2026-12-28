import {test} from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {normalizePackageFiles} from '../package-permissions.mjs';

test('release permissions match a standard checkout even from a private copy', {skip: process.platform === 'win32'}, async t => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'officesdk-build-mode-'));
  t.after(() => fs.rm(root, {recursive: true, force: true}));
  await fs.mkdir(path.join(root, 'bin'));
  const entry = path.join(root, 'bin', 'install.mjs');
  const file = path.join(root, 'LICENSE');
  for (const name of [entry, file]) await fs.writeFile(name, 'sample', {mode: 0o600});
  await normalizePackageFiles(root, {install: './bin/install.mjs'});
  assert.equal((await fs.stat(entry)).mode & 0o777, 0o755);
  assert.equal((await fs.stat(file)).mode & 0o777, 0o644);
  await fs.chmod(file, 0o600);
  await fs.link(file, path.join(root, 'another-link'));
  await assert.rejects(normalizePackageFiles(root), /unexpected distribution file/);
  assert.equal((await fs.stat(file)).mode & 0o777, 0o600);
});
