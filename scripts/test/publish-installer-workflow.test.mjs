import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { chmod, mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

// The npm-publish workflow's publish-installer job publishes the released universal installer with an inline script.
// These tests run that exact script (taken from the workflow file) against a mocked registry and a fake npm.

const WORKFLOW = resolve(dirname(fileURLToPath(import.meta.url)), '../../.github/workflows/npm-publish.yml');
const VERSION = '9.9.9';

/** The inline `node --input-type=module <<'JS'` script of the workflow step named `step`. */
async function inlineScript(step) {
  const lines = (await readFile(WORKFLOW, 'utf8')).split('\n');
  const at = lines.findIndex(line => line.trim() === `- name: ${step}`);
  assert.ok(at >= 0, `step "${step}" not found`);
  const start = lines.findIndex((line, i) => i > at && line.trim() === "node --input-type=module <<'JS'");
  const end = lines.findIndex((line, i) => i > start && line.trim() === 'JS');
  assert.ok(start > at && end > start, `inline script of "${step}" not found`);
  const body = lines.slice(start + 1, end);
  const indent = Math.min(...body.filter(line => line.trim()).map(line => line.match(/^ */)[0].length));
  return body.map(line => line.slice(indent)).join('\n');
}

// Replaces fetch with the MOCK_REGISTRY sequence (one response per call, the last one repeats; null means 404),
// counts the calls in MOCK_CALLS, and makes every timer fire at once while moving Date.now() on by its delay, so the
// polling runs to its deadline without waiting.
const PRELOAD = `
import fs from 'node:fs';
const seq = JSON.parse(process.env.MOCK_REGISTRY);
let calls = 0;
globalThis.fetch = async url => {
  const item = seq[Math.min(calls++, seq.length - 1)];
  fs.writeFileSync(process.env.MOCK_CALLS, String(calls));
  if (!String(url).endsWith('/@officesdk%2fofficesdk-plugin/${VERSION}')) throw new Error('unexpected url ' + url);
  if (item === null) return new Response('{}', { status: 404 });
  if (typeof item === 'number') return new Response('{}', { status: item });
  return new Response(JSON.stringify({ dist: { integrity: item } }), { status: 200 });
};
const setTimeoutNow = globalThis.setTimeout, realNow = Date.now;
let skew = 0;
Date.now = () => realNow() + skew;
globalThis.setTimeout = (fn, ms = 0, ...args) => { skew += ms; return setTimeoutNow(fn, 0, ...args); };
`;

const FAKE_NPM = `#!/bin/sh
printf '%s\\n' "$*" >> "$MOCK_NPM_ARGS"
[ -n "$MOCK_NPM_STDERR" ] && printf '%s\\n' "$MOCK_NPM_STDERR" >&2
exit "\${MOCK_NPM_STATUS:-0}"
`;

const E409 = 'npm error code E409\nnpm error 409 Conflict - PUT https://registry.npmjs.org/@officesdk%2fofficesdk-plugin - Cannot publish over previously staged version "9.9.9".';

/** Runs the publish step in a fresh directory holding a released installer tarball. */
async function publishStep({ registry, npmStatus = 0, npmStderr = '', dryRun = false, tgzVersion = VERSION }) {
  const dir = await mkdtemp(join(tmpdir(), 'publish-installer-'));
  const pkg = join(dir, 'src', 'package');
  await mkdir(pkg, { recursive: true });
  await writeFile(join(pkg, 'package.json'), JSON.stringify({ name: '@officesdk/officesdk-plugin', version: tgzVersion }));
  const file = `officesdk-officesdk-plugin-${VERSION}.tgz`;
  const tar = spawnSync('tar', ['-czf', join(dir, file), '-C', join(dir, 'src'), 'package']);
  assert.equal(tar.status, 0, String(tar.stderr));
  const integrity = 'sha512-' + createHash('sha512').update(await readFile(join(dir, file))).digest('base64');
  const bin = join(dir, 'bin');
  await mkdir(bin);
  await writeFile(join(bin, 'npm'), FAKE_NPM);
  await chmod(join(bin, 'npm'), 0o755);
  await writeFile(join(dir, 'preload.mjs'), PRELOAD);
  const env = {
    ...process.env,
    PATH: `${bin}:${process.env.PATH}`,
    VERSION, TAG: 'latest', DRY_RUN: String(dryRun),
    MOCK_REGISTRY: JSON.stringify(registry(integrity)),
    MOCK_CALLS: join(dir, 'calls'), MOCK_NPM_ARGS: join(dir, 'npm-args'),
    MOCK_NPM_STATUS: String(npmStatus), MOCK_NPM_STDERR: npmStderr,
  };
  const run = spawnSync(process.execPath, ['--import', join(dir, 'preload.mjs'), '--input-type=module'], {
    cwd: dir, env, input: await inlineScript('Publish the released bytes to npm'), encoding: 'utf8', timeout: 60_000,
  });
  const read = async name => readFile(join(dir, name), 'utf8').catch(() => '');
  return { status: run.status, out: run.stdout + run.stderr, npm: (await read('npm-args')).trim().split('\n').filter(Boolean), calls: Number(await read('calls')) };
}

const OTHER = 'sha512-' + 'A'.repeat(86) + '==';

test('an identical version already on npm is done without calling npm', async () => {
  const r = await publishStep({ registry: sri => [sri] });
  assert.equal(r.status, 0, r.out);
  assert.match(r.out, /Identical installer already published/);
  assert.deepEqual(r.npm, []);
});

test('other bytes already on npm under the version fail', async () => {
  const r = await publishStep({ registry: () => [OTHER] });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /npm already has different bytes for this version/);
  assert.deepEqual(r.npm, []);
});

test('a new version is published with the release tag and provenance', async () => {
  const r = await publishStep({ registry: () => [null] });
  assert.equal(r.status, 0, r.out);
  assert.deepEqual(r.npm, [`publish ./officesdk-officesdk-plugin-${VERSION}.tgz --registry https://registry.npmjs.org --tag latest --ignore-scripts --provenance --access public`]);
});

test('npm output is kept in the log when publishing succeeds', async () => {
  const r = await publishStep({ registry: () => [null], npmStderr: 'npm notice Publishing to https://registry.npmjs.org/' });
  assert.equal(r.status, 0, r.out);
  assert.match(r.out, /npm notice Publishing to/);
  assert.equal(r.calls, 1);
});

test('a dry run passes --dry-run to npm', async () => {
  const r = await publishStep({ registry: () => [null], dryRun: true });
  assert.equal(r.status, 0, r.out);
  assert.match(r.npm[0], / --dry-run$/);
});

test('a version an earlier run staged (E409) is done once npm shows the same bytes', async () => {
  const r = await publishStep({ registry: sri => [null, null, null, sri], npmStatus: 1, npmStderr: E409 });
  assert.equal(r.status, 0, r.out);
  assert.match(r.out, /previously staged version/, 'npm output stays in the log');
  assert.match(r.out, /Identical installer already published \(staged by an earlier run\)/);
  assert.equal(r.npm.length, 1);
  assert.equal(r.calls, 4);
});

test('a staged version (E409) with other bytes fails', async () => {
  const r = await publishStep({ registry: () => [null, OTHER], npmStatus: 1, npmStderr: E409 });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /npm already has different bytes for this version/);
  assert.equal(r.calls, 2);
});

test('an E409 in a dry run fails without polling', async () => {
  const r = await publishStep({ registry: () => [null], npmStatus: 1, npmStderr: E409, dryRun: true });
  assert.notEqual(r.status, 0);
  assert.equal(r.calls, 1);
});

test('a staged version (E409) that never becomes visible fails after a bounded wait', async () => {
  const r = await publishStep({ registry: () => [null], npmStatus: 1, npmStderr: E409 });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /not visible on npm yet/);
  assert.equal(r.calls, 1 + 28, 'one lookup, then one every 15 s for 7 minutes');
});

test('a staged version (E409) whose lookup errors fails', async () => {
  const r = await publishStep({ registry: () => [null, 500], npmStatus: 1, npmStderr: E409 });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /Could not verify the npm version: 500/);
  assert.equal(r.calls, 2);
});

test('any other npm publish failure fails at once without polling', async () => {
  const r = await publishStep({ registry: () => [null], npmStatus: 1, npmStderr: 'npm error code E403\nnpm error 403 Forbidden' });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /E403/);
  assert.equal(r.calls, 1);
});

test('a tarball of another version is refused before npm is asked', async () => {
  const r = await publishStep({ registry: () => [null], tgzVersion: '9.9.8' });
  assert.notEqual(r.status, 0);
  assert.match(r.out, /package name or version mismatch/);
  assert.deepEqual(r.npm, []);
});
