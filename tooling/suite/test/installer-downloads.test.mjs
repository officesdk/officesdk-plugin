import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import test from 'node:test';
import {assetBytes} from '../../../packages/installer/bin/file-host.mjs';
import {kitSources} from '../../../packages/dsh-adapter/src/host/fetch/office-kit.mjs';

const bytes = Buffer.from('OfficeSDK release fixture');
const route = {asset:'host.tgz', size:bytes.length, sha256:createHash('sha256').update(bytes).digest('hex')};

test('the website can deliver a verified adapter while GitHub is unreachable', async t => {
  const fetch = t.mock.method(globalThis, 'fetch', async url => {
    assert.equal(url, 'https://officesdk.com/downloads/plugins/1.0.5/host.tgz');
    return new Response(bytes);
  });
  assert.deepEqual(await assetBytes(route, '1.0.5'), bytes);
  assert.equal(fetch.mock.callCount(), 1);
});

for (const failure of ['missing', 'timeout', 'corrupt', 'oversize']) {
  test('uses the verified GitHub copy after a ' + failure + ' website response', async t => {
    const sources = [];
    t.mock.method(globalThis, 'fetch', async url => {
      sources.push(new URL(url).hostname);
      if (sources.length === 2) return new Response(bytes);
      if (failure === 'timeout') throw new DOMException('Request timed out', 'TimeoutError');
      if (failure === 'missing') return new Response(null, {status:404});
      return new Response(Buffer.alloc(bytes.length + (failure === 'oversize' ? 1 : 0)));
    });
    assert.deepEqual(await assetBytes(route, '1.0.5'), bytes);
    assert.deepEqual(sources, ['officesdk.com', 'github.com']);
  });
}

test('two invalid copies report the file and both domains', async t => {
  t.mock.method(globalThis, 'fetch', async () => new Response(Buffer.alloc(bytes.length)));
  await assert.rejects(assetBytes(route, '1.0.5'), /host\.tgz.*officesdk\.com.*checksum.*github\.com.*checksum/);
});

test('each desktop Kit tries the website between a configured mirror and the official release', () => {
  const version='0.3.0-rc.1';
  const release={id:'github',kind:'url',base:'https://github.com/officesdk/officesdk-core/releases/download/v'+version+'/'};
  const manifest={officeKit:{version},sources:[release]};
  const sources=kitSources(manifest,{mirror:'https://mirror.example',platform:'darwin-arm64'});
  assert.deepEqual(sources.map(s=>s.id),['mirror','officesdk.com','github']);
  for (const platform of ['darwin-x64','win32-x64','win32-arm64']) {
    assert.deepEqual(kitSources(manifest,{platform}).map(s=>s.id),['officesdk.com','github']);
  }
  assert.deepEqual(kitSources(manifest,{platform:'linux-x64'}),[release]);
  assert.deepEqual(kitSources(manifest,{platform:'darwin-arm64',profile:{kit:[]}}),[]);
});
