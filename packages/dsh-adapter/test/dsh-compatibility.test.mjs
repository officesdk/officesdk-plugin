import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { Readable } from 'node:stream';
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
    let suite = 'document';
    const kitDocuments = {
      view(id, peer) {
        assert.equal(peer.id, accepted.id);
        return { id, path: 'a.docx', realPath: join(dataRoot, 'a.docx'), suite, principal: peer.principal };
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
      else {
        assert.equal(JSON.parse(res.body).id, id);
        assert.equal(JSON.parse(res.body).writerRulers, true);
        assert.equal(JSON.parse(res.body).ribbonComments, true);
        assert.equal(JSON.parse(res.body).writerOutlineTree, true);
      }
    }
    for (const [kind, expected] of [['presentation', false], ['sheet', undefined], ['pdf', undefined]]) {
      suite = kind;
      const res = { setHeader() {}, end(body) { this.body = body; } };
      await handle({ method: 'GET', url: '/shimo/kit/v/' + id + '/meta', headers: {} }, res);
      assert.equal(JSON.parse(res.body).ribbonComments, expected);
      assert.equal(JSON.parse(res.body).writerOutlineTree, undefined);
    }
    suite = 'document';
    const setRulers = async (visible, denied, headers = {}) => {
      const req = Object.assign(Readable.from([Buffer.from(JSON.stringify({visible}))]), {
        url: '/shimo/kit/v/' + id + '/writer-rulers', method: 'POST', headers, denied,
      });
      const res = { setHeader() {}, end() {} };
      await handle(req, res);
      return res.statusCode;
    };
    const previous = async () => {
      const res = { setHeader() {}, end(body) { this.body = body; } };
      await handle({ method:'GET', url:'/shimo/kit/v/' + id + '/meta', headers:{} }, res);
      return JSON.parse(res.body).writerRulers;
    };
    assert.equal(await setRulers(false), 200);
    const file = join(dataRoot, 'writer-rulers.json');
    assert.deepEqual(JSON.parse(await readFile(file, 'utf8')), { visible:false });
    assert.equal(await previous(), false);
    assert.equal(await setRulers(true, 403), 403);
    assert.equal(await setRulers('true'), 400);
    assert.equal(await setRulers(true, undefined, {'sec-fetch-site':'cross-site'}), 403);
    assert.equal(await previous(), false);
    assert.equal(await setRulers(true), 200);
    assert.equal(await previous(), true);
  });
}

test('local picker resolves only the selected native desktop file and always removes the input', async () => {
  const { chooseLocalDocument } = await import('../src/client/plugin.mjs');
  for (const path of ['/work/One.DOCX', '/work/t.md', '/work/Note.markdown', '/work/Test.PDF', 'fake/test.pdf', '/work/script.js', null]) {
    const file = { name:'test', arrayBuffer:() => assert.fail('never read or upload bytes') };
    let released = false;
    const input = { files:[file], click() { if (path) this.onchange(); else this.oncancel(); }, remove() { released = true; } };
    const doc = {createElement:() => input, body:{appendChild:child => assert.equal(child, input)}};
    const picked = chooseLocalDocument(doc, { pathFor(value) { assert.equal(value,file); return path; } }, 'darwin', false);
    if (path === 'fake/test.pdf' || path === '/work/script.js') await assert.rejects(picked, /PDF/);
    else assert.equal(await picked, path ?? undefined);
    assert.equal(input.type,'file');
    assert.ok(released);
  }
});

test('PDF lease only exposes preview and cannot save, export or edit', () => {
  const lease = ShimoPreview.prototype.kitHandle.call({kitDocs:{}}, {suite:'pdf',id:'p',mode:'view'}, '1');
  assert.equal(lease.format, 'pdf');
  assert.equal(lease.mode, 'view');
  assert.deepEqual(lease.capabilities, {import:true,preview:true,edit:false,save:false,export:false});
});

test('a failed PDF renderer terminates instead of opening itself as the fallback', async () => {
  const { DocumentController } = await import('../src/client/controller.mjs');
  const controller = {lease:{format:'pdf'}, state:{backend:'kit'}, fail(error){ this.failure = error; }};
  DocumentController.prototype.applyFrameMessage.call(controller, {event:'failed',message:'Invalid PDF'});
  assert.equal(controller.failure.message, 'Invalid PDF');
});

test('native drop filters invalid paths, deduplicates, and never treats file names as paths', async () => {
  const { droppedPaths } = await import('../src/client/local-documents.mjs');
  let calls = 0;
  const bridge = {pathFor:f=>{calls++;return f.path;}};
  const files = ['a.DocX','sample.XLSX','deck.pptx','p.PDF','note.md','note.markdown'].map(name=>({name,path:'/work/'+name}));
  assert.deepEqual(droppedPaths(files,bridge,'darwin',false), {paths:files.map(f=>f.path),skipped:0});
  assert.equal(calls,6);
  const extra=[files[0],files[0],{name:'bad.md',path:'relative'},{name:'x.exe'},{name:'url.pdf',path:'http://outside/report.pdf'}];
  assert.deepEqual(droppedPaths(extra,bridge,'darwin',true), {paths:[files[0].path],skipped:3});
  assert.throws(()=>droppedPaths([...files,files[0]],bridge,'darwin',false),/6/);
  assert.throws(()=>droppedPaths([{name:'note.md'}],bridge,'darwin',false),/Markdown/);
  assert.throws(()=>droppedPaths([{name:'img.png'}],bridge,'darwin',false),/Markdown/);
});
