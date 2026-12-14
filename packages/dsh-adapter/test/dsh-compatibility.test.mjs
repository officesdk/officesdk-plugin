import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { Context, Service } from '@deepseek-ai/cordis';
import ShimoPreview from '../src/host/index.mjs';

test('the adapter and its DSH peers declare the same host range', async () => {
  const { engines, peerDependencies } = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'));
  const peers = Object.entries(peerDependencies).filter(([name]) => name.startsWith('@deepseek-ai/dsh-'));
  assert.ok(peers.length);
  for (const [name, range] of peers) assert.equal(range, engines.dsh, name);
});

for (const splitAuth of [false, true]) {
  test(`DSH ${splitAuth ? '0.3 scoped' : '0.2 inline'} authentication gates Kit requests`, async t => {
    const dataRoot = await mkdtemp(join(tmpdir(), 'officesdk-auth-'));
    t.after(() => rm(dataRoot, { recursive: true, force: true }));
    const app = new Context();
    let handle;
    const accepted = { id: 'tab', principal: { kind: 'owner' }, signal: new AbortController().signal };
    const verify = req => req.denied ? { rejection: req.denied } : { peer: accepted };
    class Connection extends Service {
      constructor(ctx) { super(ctx, 'connection'); }
      admit(req) { return splitAuth ? this.authentication.authenticate(req) : verify(req); }
    }
    class Authentication extends Service {
      constructor(ctx) { super(ctx, 'connection.authentication'); }
      authenticate(req) { return verify(req); }
    }
    const kitDocuments = {
      view(id, peer) {
        assert.equal(peer.id, accepted.id);
        return { id, path: 'a.docx', realPath: join(dataRoot, 'a.docx'), suite: 'document', principal: peer.principal };
      },
      dispose() {},
    };
    class Preview extends ShimoPreview {
      constructor(ctx) { super(ctx, {}, { dataRoot, kitDocuments }); }
    }
    for (const [key, value] of Object.entries({
      workspaceFiles: {}, typert: {}, webServer: { register(route) { handle = route.handler; return () => {}; } },
    })) { app.provide(key); app.set(key, value); }
    if (splitAuth) app.plugin(Authentication);
    app.plugin(Connection);
    const plugin = app.plugin(Preview, {});
    t.after(() => plugin.dispose());
    await new Promise(resolve => setImmediate(resolve));
    const id = '00000000-0000-0000-0000-000000000001';
    for (const denied of [401, 403, 503, undefined]) {
      const res = { setHeader() {}, end(body) { this.body = body; } };
      await handle({ method: 'GET', url: '/shimo/kit/v/' + id + '/meta', headers: {}, denied }, res);
      assert.equal(res.statusCode, denied ?? 200);
      if (denied) assert.equal(res.body, undefined);
      else assert.equal(JSON.parse(res.body).id, id);
    }
  });
}
