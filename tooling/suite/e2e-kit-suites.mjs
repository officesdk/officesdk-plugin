#!/usr/bin/env node
/**
 * DOCX and XLSX through office-kit's Kit in a real browser (spec §13.7 #3–4): the built package's Kit, editor
 * bundle, SDK resources, host fonts and page, served by kit-host's HTTP handler; the parent page plays the
 * DSH tab. Each suite starts from a fresh (cold) Kit work root.
 *
 *   node tooling/suite/e2e-kit-suites.mjs [--suite workflow|document|writer-rulers|sheet|local-edit|presentation-generation|presentation-ribbon|file-creation|sheet-geometry|sheet-growth|sheet-appearance|editor-opening|desktop-smoke|all] [--resources packages/dsh-adapter/resources]
 *        [--large-docx <file>] [--large-xlsx <file>] [--shots <dir>] [--headed]
 */
import { createServer } from 'node:http';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { homedir, tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { isDeepStrictEqual, parseArgs } from 'node:util';
import { crc32, deflateSync } from 'node:zlib';
import { chromium } from 'playwright';
import { columnLetters, parseRange, summarizeWorkbook } from '../../packages/core/src/agent/xlsx.mjs';

const repo = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const { values } = parseArgs({ options: { suite: { type: 'string', default: 'all' }, resources: { type: 'string', default: path.join(repo, 'packages/dsh-adapter/resources') },
  'large-docx': { type: 'string' }, 'large-xlsx': { type: 'string' }, shots: { type: 'string' }, headed: { type: 'boolean', default: false } } });
const { KitDocuments, KitProcess, createKitHttpHandler } = await import(pathToFileURL(path.join(repo, 'packages/kit-host/src/index.mjs')));
const resources = path.resolve(values.resources);
const fixtures = path.join(repo, 'test/fixtures');
/** A valid 32×32 RGB PNG (an orange square), so the suites' image decoders accept it. */
function picturePng(size = 32) {
  const chunk = (type, data) => { const length = Buffer.alloc(4); length.writeUInt32BE(data.length); const body = Buffer.concat([Buffer.from(type), data]); const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(body)); return Buffer.concat([length, body, crc]); };
  const header = Buffer.alloc(13); header.writeUInt32BE(size, 0); header.writeUInt32BE(size, 4); header[8] = 8; header[9] = 2;
  const rows = Buffer.concat(Array.from({ length: size }, () => Buffer.concat([Buffer.from([0]), Buffer.alloc(size * 3, Buffer.from([255, 140, 0]))])));
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header), chunk('IDAT', deflateSync(rows)), chunk('IEND', Buffer.alloc(0))]);
}
const PICTURE = picturePng();

const PARENT = `<!doctype html><meta charset="utf-8"><style>html,body{margin:0;height:100%}iframe{border:0;width:100%;height:100%}</style>
<div id="mount" style="height:100%"></div><script type="module">
import { createEditorFrame } from '/editor-frame.mjs';
const surface = createEditorFrame(document.getElementById('mount'), {title:'OfficeSDK', printable:true});
const frame = surface.frame;
frame.id = 'doc';
window.editorSurface = surface;
const pending = new Map(); let view, revision = 1, n = 0;
window.events = [];
addEventListener('message', event => {
  const m = event.data;
  if (event.source !== frame.contentWindow || event.origin !== location.origin || !m || m.v !== 1 || m.id !== view || typeof m.type !== 'string') return;
  const name = m.type.replace('officesdk:', '');
  window.events.push({ name, ...m });
  if (name === 'ready') window.ready = true;
  if (name === 'failed') window.failed = m;
  if (name === 'agent-result') { pending.get(m.requestId)?.(m); pending.delete(m.requestId); }
});
window.openView = (id, entry) => { view = id; window.ready = false; window.failed = undefined; window.events = []; frame.src = entry + '&revision=1&parentOrigin=' + encodeURIComponent(location.origin); };
window.agent = (op, args) => new Promise(resolve => { const requestId = 'r' + (++n); pending.set(requestId, resolve); frame.contentWindow.postMessage({ type: 'officesdk:command', v: 1, id: view, revision, command: 'agent', requestId, op, args: args ?? {} }, location.origin); });
</script>`;

const results = [];
const check = (suite, name, ok, detail) => { results.push({ suite, name, ok }); console.log(`${ok ? 'ok  ' : 'FAIL'} [${suite}] ${name}${detail !== undefined ? ` ${JSON.stringify(detail).slice(0, 300)}` : ''}`); };
const within = (promise, ms, what) => Promise.race([promise, new Promise((_, reject) => setTimeout(() => reject(new Error(`${what} timed out after ${ms} ms`)), ms))]);
const unzipText = (file, pattern) => process.platform==='win32'
  ? execFileSync('tar.exe',['-xOf',file,pattern],{encoding:'utf8',windowsHide:true,maxBuffer:256*1024*1024})
  : execFileSync('sh', ['-c', `unzip -p "$1" "$2"`, 'sh', file, pattern], { encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 });
const unzipOptional = (file, member) => execFileSync('sh', ['-c', 'unzip -p "$1" "$2" 2>/dev/null || true', 'sh', file, member], { encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 });
const occurrences = (text, needle) => text.split(needle).length - 1;
/**
 * A MOW/MOP model for comparison, as office-kit's parity test reads it: `null` and absent members are the
 * same in BOS, and Writer stamps a per-load `meta.documentId` that never travels in a changeset.
 */
function model(json, { withoutTableNodeIds = false } = {}) {
  const parsed = JSON.parse(json, (key, value) => value === null || typeof value !== 'object' || Array.isArray(value) ? value
    : Object.fromEntries(Object.entries(value).filter(([name, member]) => member !== null
      // Writer numbers table nodes when it loads (`table-node:<n>`); proven page-only by the mount-time check below.
      && !(withoutTableNodeIds && name === 'nodeId' && typeof member === 'string' && /^table-node:\d+$/.test(member))
      // An empty attribute map is no attributes, as an absent one is.
      && !(name === 'attrs' && member && typeof member === 'object' && !Array.isArray(member) && Object.keys(member).length === 0)).sort(([a], [b]) => a.localeCompare(b))));
  if (typeof parsed.meta?.documentId === 'string' && parsed.meta.documentId.startsWith('writer-document:')) {
    delete parsed.meta.documentId;
    if (Object.keys(parsed.meta).length === 0) delete parsed.meta;
  }
  return parsed;
}
function differences(left, right, at = '$', out = []) {
  if (out.length >= 8 || Object.is(left, right)) return out;
  if (typeof left !== 'object' || typeof right !== 'object' || left === null || right === null || Array.isArray(left) !== Array.isArray(right)) {
    out.push(`${at}: ${JSON.stringify(left)?.slice(0, 80)} != ${JSON.stringify(right)?.slice(0, 80)}`);
    return out;
  }
  for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) differences(left[key], right[key], Array.isArray(left) ? `${at}[${key}]` : `${at}.${key}`, out);
  return out;
}
const mediaCount = (file, dir) => Number(execFileSync('sh', ['-c', 'unzip -l "$1" | grep -c "$2" || true', 'sh', file, dir], { encoding: 'utf8' }).trim());
/**
 * Another program rewrites the file in place (same inode, as an editor saving over it): same content,
 * different bytes (a space in [Content_Types].xml).
 */
function alterOnDisk(dir, name) {
  const scratch = mkdtempSync(path.join(tmpdir(), 'kit-alter-'));
  // Info-ZIP treats ZIP and ZIPOPT as command-line defaults, including an alternate output archive.
  const env = { ...process.env };
  for (const key of ['ZIP', 'ZIPOPT', 'UNZIP', 'UNZIPOPT']) delete env[key];
  try {
    execFileSync('unzip', ['-q', path.join(dir, name), '-d', 'z'], { cwd: scratch, env });
    writeFileSync(path.join(scratch, 'z', '[Content_Types].xml'), ' ', { flag: 'a' });
    execFileSync('zip', ['-q', '-r', '-X', '../altered.zip', '.'], { cwd: path.join(scratch, 'z'), env });
    copyFileSync(path.join(scratch, 'altered.zip'), path.join(dir, name));
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
}

/** One suite's environment: a cold Kit work root, a Host over it, a browser page as the DSH tab. */
async function environment(browser, suite) {
  const base = realpathSync(mkdtempSync(path.join(tmpdir(), `kit-e2e-${suite}-`)));
  const workspace = path.join(base, 'ws');
  mkdirSync(workspace);
  const kit = new KitProcess({ binary: path.join(resources, 'kit', process.platform==='win32'?'offline-kit-runtime.exe':'offline-kit-runtime'), work: path.join(base, 'kit') });
  kit.on('log', text => { if (/error|panic/i.test(text)) console.log('[kit]', text.trim().slice(0, 300)); });
  const docs = new KitDocuments({ kit, exportRoot: path.join(base, 'exports'),
    // Like WorkspaceFiles: a version that changes whenever the file is rewritten.
    authorize: async () => {}, stat: async (scope, file) => { const absolutePath = path.resolve(workspace, file); const info = statSync(absolutePath); return { absolutePath, version: `${info.mtimeMs}:${info.size}:${info.ino}` }; },
    writeAccess: async (scope, real) => real.startsWith(workspace + path.sep) ? 'allowed' : 'outside' });
  const scope = { sessionId: 's', workspaceRoot: workspace };
  const peer = { id: 'tab', principal: 'owner', signal: new AbortController().signal };
  let origin;
  const handler = createKitHttpHandler({ documents: docs, admit: () => ({ peer }), allowedOrigin: value => value === origin,
    zoom: (view,value) => { view.zoom = value; },
    staticRoots: { page: path.join(resources, 'kit-page'), editor: path.join(resources, 'editor'), resources: path.join(resources, 'office-kit'), fonts: path.join(resources, 'host-fonts') },
    meta: view => ({ v: 1, id: view.id, suite: view.suite, mode: view.writer ? 'edit' : 'view', name: path.basename(view.path), diskChanged: view.diskChanged, user: { uid: 'local:e2e', name: 'e2e' } }) });
  const server = createServer(async (req, res) => {
    if (req.url === '/') { res.writeHead(200, { 'content-type': 'text/html' }); res.end(PARENT); return; }
    if (req.url === '/editor-frame.mjs') {
      res.writeHead(200, { 'content-type': 'text/javascript' });
      res.end(readFileSync(path.join(repo, 'packages/dsh-adapter/src/client/editor-frame.mjs')));
      return;
    }
    if (!(await handler(req, res))) { res.statusCode = 404; res.end(); }
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  origin = `http://127.0.0.1:${server.address().port}`;
  const page = await browser.newPage({ viewport: { width: 1280, height: 800 } });
  const errors = [];
  const fonts=new Set();
  const finished=req=>fonts.delete(req);
  page.on('request', req=>{if(req.resourceType()==='font'||/font|\.(woff2?|ttf|otf)/i.test(req.url()))fonts.add(req)});
  page.on('requestfinished',finished);page.on('requestfailed',finished);
  async function waitForFonts(){
    const until=Date.now()+30000;
    let quiet=Date.now();
    while(Date.now()-quiet<800){
      if(Date.now()>until)throw Error('Fonts are still loading');
      await page.waitForTimeout(50);
      if(fonts.size)quiet=Date.now();
    }
  }
  let liveView;
  page.on('pageerror', error => errors.push(error.message.slice(0, 200)));
  page.on('console', message => { if (message.type() === 'error' && !/Failed to load resource/.test(message.text())) errors.push(message.text().slice(0, 200)); });
  page.on('response', response => { const where = new URL(response.url()).pathname; if (response.status() >= 400 && response.status() !== 416 && (!where.includes('/kit/v/') || where.includes(`/kit/v/${liveView}/`))) errors.push(`${response.status()} ${where}`); });
  await page.goto(`${origin}/`);
  const open = async (name, { as = peer, session = scope, generation, slideProgress, slidePlan } = {}) => {
    const view = await docs.open(session, name, as);
    liveView = view.id;
    const started = Date.now();
    const query = new URLSearchParams({ view: view.id, lang: 'zh' });
    if (generation) query.set('generation', generation);
    if (slidePlan) query.set('slidePlan', JSON.stringify(slidePlan));
    if (slideProgress) query.set('slideProgress', JSON.stringify(slideProgress));
    await page.evaluate(({ id, entry }) => window.openView(id, entry), { id: view.id, entry: '/shimo/kit/static/page/index.html?' + query });
    await page.waitForFunction(() => window.ready || window.failed, null, { timeout: 120_000 });
    return { view, failed: await page.evaluate(() => window.failed), ms: Date.now() - started };
  };
  // Like the DSH tab: the frame goes away before its view is released.
  const closeView = async (view, options) => {
    // Requests already queued by the old iframe may finish after it is detached. They are stale once this view
    // closes, so the response probe must stop treating its expected 409s as page errors.
    if (liveView === view.id) liveView = undefined;
    await page.evaluate(() => { document.getElementById('doc').removeAttribute('src'); });
    await page.waitForTimeout(300);
    return docs.close(view.id, peer, options).catch(() => ({ closed: true }));
  };
  // Kit's record, read directly: `docs.content` after the page mounted would be a rebuild that restarts the change sequence.
  const kitContent = async view => { const read = await (await kit.ready()).request('content', { documentId: docs.views.get(view.id)?.documentId ?? view.documentId }); return { content: read.ok ? read.content : '' }; };
  const agent = (op, args) => within(page.evaluate(([o, a]) => window.agent(o, a), [op, args]), 30_000, op).catch(error => ({ ok: false, message: error.message }));
  const frame = () => page.frames().find(f => f.url().includes('/kit/static/page/'));
  const shot = async name => { if (values.shots) { mkdirSync(values.shots, { recursive: true }); await page.screenshot({ path: path.join(values.shots, `${suite}-${name}.png`) }); } };
  const dispose = async () => { await page.close(); server.close(); await docs.dispose(); rmSync(base, { recursive: true, force: true }); };
  return { base, workspace, kit, docs, scope, peer, page, errors, open, waitForFonts, closeView, agent, frame, shot, dispose, kitContent };
}

/** Types until the editor reports a change (a click right after a mount or save can land early). */
async function typeUntilChanged(env, place, text, commit = async () => {}, type = value => env.page.keyboard.insertText(value)) {
  const before = (await env.agent('flush')).result?.editRevision ?? 0;
  for (let attempt = 0; attempt < 3; attempt++) {
    await place();
    await type(text);
    await commit();
    await env.page.waitForTimeout(300);
    const after = (await env.agent('flush')).result?.editRevision ?? 0;
    if (after > before) return after;
    await env.page.waitForTimeout(500);
  }
  throw new Error(`typing "${text}" never reached the editor`);
}

/** The shared matrix (spec §13.7): what Kit keeps, saves, recovers and refuses, for one suite. */
/** The model's way of editing: a Python library rewrites the file in place (spec §13.8). */
const PYTHON = process.env.OFFICESDK_TEST_PYTHON || path.join(homedir(), '.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python', process.platform === 'win32' ? 'python.exe' : 'bin/python3');
const rewriteWithPython = (file, script) => execFileSync(PYTHON, ['-I', '-c', script, file]);

async function sharedChecks(env, suite, { name, place, savedText, typed, kitText, commit, type, rewrite }) {
  const { docs, kit, scope, peer } = env;
  // §13.8: a hand edit is written back by the autosave path (hand-over without settling, then save); then the
  // model rewrites the file; the disk check calls it someone else's write; the reopened editor has both edits.
  let auto = await env.open(name);
  await typeUntilChanged(env, place, typed('AUTO'), commit, type);
  const handOver = await env.agent('flush', { settle: false });
  const autosaved = await docs.save(auto.view.id, peer);
  const ownWrite = await docs.checkDisk(auto.view.id, peer).then(() => 'same', error => error.code);
  rewrite(path.join(env.workspace, name), typed('MODEL'));
  const external = await docs.checkDisk(auto.view.id, peer).then(() => 'same', error => error.code);
  await env.agent('flush');
  auto = await env.open(name);
  const both = kitText((await env.kitContent(auto.view)).content);
  check(suite, 'autosaved hand edits and the model\'s rewrite are both in the reopened editor', handOver.ok && autosaved.saved && ownWrite === 'same' && external === 'source-changed'
    && !auto.failed && auto.view.diskChanged !== true && both.includes(typed('AUTO')) && both.includes(typed('MODEL')) && savedText().includes(typed('AUTO')),
    { ownWrite, external, diskChanged: auto.view.diskChanged, auto: both.includes(typed('AUTO')), model: both.includes(typed('MODEL')) });
  await env.closeView(auto.view, { autosave: false });

  // Kit restart: the unsaved edit survives into the reopened document.
  let current = await env.open(name);
  await typeUntilChanged(env, place, typed('CRASH'), commit, type);
  const flushed = await env.agent('flush');
  (await kit.ready()).request('crash').catch(() => {});
  const generation = kit.generation;
  for (let i = 0; i < 100 && kit.generation === generation; i++) await new Promise(resolve => setTimeout(resolve, 50));
  await env.closeView(current.view, { autosave: false });
  current = await env.open(name);
  const recovered = await env.kitContent(current.view);
  check(suite, 'after a Kit crash the unsaved edit is still in the reopened document', flushed.ok && !current.failed && docs.views.get(current.view.id)?.unsaved === true && kitText(recovered?.content ?? '').includes(typed('CRASH')) && !savedText().includes(typed('CRASH')),
    { generation: kit.generation, unsaved: docs.views.get(current.view.id)?.unsaved });

  // A changed file: no silent overwrite; cancel keeps the edits, overwrite writes them.
  alterOnDisk(env.workspace, name);
  const refused = await docs.save(current.view.id, peer).then(() => 'saved', error => `${error.code}:${error.details?.overwrite}`);
  const keptAfterCancel = docs.views.get(current.view.id)?.unsaved === true && !savedText().includes(typed('CRASH'));
  await docs.save(current.view.id, peer, { overwrite: true });
  check(suite, 'a file changed on disk is only replaced with the user\'s overwrite; cancelling keeps the edits', refused === 'source-changed:true' && keptAfterCancel && savedText().includes(typed('CRASH')), { refused, keptAfterCancel });

  // A second conversation gets a read-only view.
  const other = { id: 'tab-2', principal: 'owner', signal: new AbortController().signal };
  const readOnly = await docs.open({ ...scope, sessionId: 's2' }, name, other);
  const denied = await docs.change(readOnly.id, other, { seq: 0, format: 'x', body: '{}' }).then(() => 'accepted', error => error.code);
  check(suite, 'a second conversation on the same file gets a read-only view', readOnly.mode === 'view' && denied === 'read-only', { mode: readOnly.mode, denied });
  await docs.close(readOnly.id, other);

  // A disk change while edits are kept: keep, then use the disk.
  await typeUntilChanged(env, place, typed('DISK'), commit, type);
  await env.agent('flush');
  await env.closeView(current.view, { autosave: false });
  alterOnDisk(env.workspace, name);
  const fourth = await env.open(name);
  const keep = await docs.resolveDiskChange(fourth.view.id, peer, { useDisk: false });
  const keptContent = await env.kitContent(fourth.view);
  await docs.resolveDiskChange(fourth.view.id, peer, { useDisk: true });
  await env.closeView(fourth.view, { autosave: false });
  const fifth = await env.open(name);
  const diskContent = await env.kitContent(fifth.view);
  check(suite, 'a disk change: keeping edits keeps them, using the disk replaces them', fourth.view.diskChanged === true && keep.kept && kitText(keptContent.content).includes(typed('DISK')) && !kitText(diskContent.content).includes(typed('DISK')),
    { diskChanged: fourth.view.diskChanged, kept: kitText(keptContent.content).includes(typed('DISK')), replaced: !kitText(diskContent.content).includes(typed('DISK')) });

  // Closing the editing tab saves it.
  await typeUntilChanged(env, place, typed('CLOSE'), commit, type);
  await env.agent('flush');
  const closed = await env.closeView(fifth.view);
  check(suite, 'closing the editing tab autosaves its edits', closed.saved === true && savedText().includes(typed('CLOSE')), closed);

  // Another conversation holds the writer: this tab's view is read only and its editor must still mount.
  const holder = { id: 'tab-hold', principal: 'owner', signal: new AbortController().signal };
  const held = await docs.open({ ...scope, sessionId: 's3' }, name, holder);
  const readOnlyTab = await env.open(name);
  check(suite, 'a read-only view mounts its editor', held.mode === 'edit' && readOnlyTab.view.mode === 'view' && !readOnlyTab.failed, { mode: readOnlyTab.view.mode, failed: readOnlyTab.failed?.message });
  await env.closeView(readOnlyTab.view, { autosave: false });
  await docs.close(held.id, holder, { autosave: false });
}

async function largeFile(env, suite, file) {
  if (!file) return;
  const name = `large${path.extname(file)}`;
  copyFileSync(path.resolve(file), path.join(env.workspace, name));
  const started = Date.now();
  const opened = await env.open(name);
  const mounted = Date.now() - started;
  const saving = Date.now();
  const saved = await env.docs.save(opened.view.id, env.peer).then(result => result.saved, error => error.code);
  check(suite, 'a large file opens and saves', !opened.failed && saved === true, { bytes: statSync(path.resolve(file)).size, openAndMountMs: mounted, saveMs: Date.now() - saving, saved, failed: opened.failed?.message });
  await env.closeView(opened.view, { autosave: false });
}

async function writerRulerSuite(browser) {
  const suite = 'writer-rulers';
  const env = await environment(browser, suite);
  const {page, docs, peer, workspace, frame, closeView} = env;
  const file = 'ruler.docx', other = 'second.docx';
  const open = async name => {
    const result = await env.open(name);
    if (result.failed) throw Error(result.failed.message);
    await frame().locator('svg[data-paint-key^="page:"]').first().waitFor();
    await page.waitForTimeout(400);
    return result.view;
  };
  const toggle = async () => {
    await frame().locator('[role="tab"][data-tab-key="view"]:visible').first().click();
    await frame().locator('[data-item-id="view.show.ruler"] [role="checkbox"]:visible').first().click();
    await page.waitForTimeout(300);
  };
  const aligned = async () => frame().evaluate(() => {
    const rect = s => document.querySelector(s).getBoundingClientRect();
    const h = rect('[data-role="h-ruler-page-region"]'), v = rect('[data-role="v-ruler-page-region"]');
    const viewport = rect('.writer-document-preview__scroll');
    const panel = rect('[data-role="left-panel"],.office-writer-outline[aria-expanded="false"]');
    // The preview keeps offscreen pages mounted. The ruler tracks the visible sheet.
    const papers = Array.from(document.querySelectorAll('svg[data-paint-key^="page:"]'),el => el.getBoundingClientRect());
    return h.width > 0 && v.height > 0 && v.x === 0 && panel.left >= v.right && papers.some(paper =>
      paper.bottom > viewport.top && paper.top < viewport.bottom && paper.right > viewport.left && paper.left < viewport.right &&
      Math.max(Math.abs(h.x-paper.x),Math.abs(v.y-paper.y),Math.abs(h.width-paper.width),Math.abs(v.height-paper.height)) < 1);
  });
  const axesHidden = async () => frame().locator('.editor-h-ruler:visible,.editor-v-ruler:visible').count().then(n => n === 0);
  const handles = ['first-line-indent','hanging-indent','left-indent','right-indent','margin.left','margin.right','margin.top','margin.bottom'];
  const vertical = key => /top|bottom/.test(key);
  const point = async key => {
    const id = 'ruler.' + (vertical(key) ? 'vertical.' : 'horizontal.') + key;
    const b = await frame().getByTestId(id).boundingBox();
    return {x:b.x+b.width/2,y:b.y+b.height/2};
  };
  const coordinate = key => point(key).then(p => vertical(key) ? p.y : p.x);
  const drag = async (key, undo) => {
    const {x,y} = await point(key);
    const axis = vertical(key) ? 'y' : 'x';
    const start = axis === 'x' ? x : y;
    const dx = key === 'margin.left' ? -8 : key === 'margin.right' ? 8 : 0;
    const delta = /right|bottom/.test(key) ? -32 : 32;
    await page.mouse.move(x+dx,y);
    await page.mouse.down();
    let target;
    try {
      await page.mouse.move(x+dx+(axis==='x'?delta:0),y+(axis==='y'?delta:0),{steps:10});
      const guide = frame().locator('.writer-ruler-marker-drag-guide,.writer-ruler-margin-drag-guide');
      const line = await guide.boundingBox({timeout:2000});
      target = line[axis]+0.5;
      if (undo && (key === 'first-line-indent' || key === 'margin.top')) await env.shot(key);
    } finally { await page.mouse.up(); }
    await page.waitForTimeout(300);
    const end = await coordinate(key);
    if (undo) {
      await page.keyboard.press('Control+z');
      await page.waitForTimeout(300);
      const restored = await coordinate(key);
      check(suite,key+' follows the guide and undoes cleanly', (end-start)*delta>0 &&
        Math.abs(end-target)<1 && Math.abs(restored-start)<1, {start,target,end,restored});
    }
  };
  try {
    page.setDefaultTimeout(5000);
    for (const name of [file,other]) copyFileSync(path.join(fixtures,'kit-edit.docx'),path.join(workspace,name));
    let view = await open(file);
    check(suite,'both rulers align on first use',await aligned());
    await env.shot('first-open');
    await toggle();
    check(suite,'hiding rulers does not dirty the original',await axesHidden() && !docs.views.get(view.id).unsaved);
    await closeView(view,{autosave:false});
    view = await open(other);
    check(suite,'a different document remembers hidden rulers',await axesHidden());
    await toggle();
    await closeView(view,{autosave:false});
    await page.emulateMedia({colorScheme:'dark'});
    view = await open(file);
    check(suite,'reopening remembers visible rulers',await aligned());
    const pane=()=>frame().locator('[data-role="left-panel"]');
    const resize=async width=>{await page.setViewportSize({width,height:800});await page.waitForTimeout(400);};
    await pane().waitFor();
    check(suite,'wide editor reserves space for headings before extra pages',
      await pane().locator('[data-role="left-panel-tab-outline"][aria-selected=true]').count()===1);
    const blended=await pane().evaluate(el=>{
      const style=getComputedStyle(el),canvas=getComputedStyle(document.querySelector('.writer-document-preview'));
      return style.borderRightWidth==='0px' && style.backgroundColor==='rgba(0, 0, 0, 0)' &&
        getComputedStyle(el.parentElement).backgroundColor==='rgba(0, 0, 0, 0)' &&
        getComputedStyle(el.closest('.writer-next-workbench__body')).backgroundColor===canvas.backgroundColor;
    });
    check(suite,'heading tree shares the dark canvas and has no divider',blended);
    await resize(640);
    check(suite,'narrow editor automatically folds the outline',await pane().isHidden() && await aligned());
    await resize(1040);
    check(suite,'outline reopens as space permits without changing the file',await pane().isVisible() && !docs.views.get(view.id).unsaved);
    await pane().locator('[data-role=left-panel-close]').click();await pane().waitFor({state:'hidden'});
    await resize(1280);
    check(suite,'resizing respects a manual close',await pane().isHidden());
    await frame().locator('.office-writer-outline').click();
    await page.waitForTimeout(350);
    check(suite,'the outline leaves the vertical ruler clear',await aligned());
    await env.shot('outline-dark');
    for (const key of handles) await drag(key,true);
    await frame().locator('[data-role="left-panel-close"]').click();
    await page.waitForTimeout(360);
    for (const key of ['margin.left','margin.right','margin.top','margin.bottom','left-indent','first-line-indent','right-indent']) await drag(key,false);
    await env.agent('flush');
    await docs.whenIdle(view.id);
    // A manual close belongs to this editor. Reopening may restore the auto
    // outline, which recentres the entire page, not the positions on the page.
    const offsets=async()=>{
      const origin=await frame().evaluate(()=>({
        x:document.querySelector('[data-role=h-ruler-page-region]').getBoundingClientRect().x,
        y:document.querySelector('[data-role=v-ruler-page-region]').getBoundingClientRect().y
      }));
      return Promise.all(handles.map(async key=>(await coordinate(key))-(vertical(key)?origin.y:origin.x)));
    };
    const before = await offsets();
    const saved = await docs.save(view.id,peer);
    await closeView(view,{autosave:false});
    const xml = unzipText(path.join(workspace,file),'word/document.xml');
    const margins = xml.match(/<w:pgMar\b[^>]*>/)?.[0] || '';
    const indent = xml.match(/<w:ind\b[^>]*>/)?.[0] || '';
    check(suite,'DOCX records the four margins and paragraph indents',saved.saved &&
      ['top','bottom','left','right'].every((edge,i)=>Number(margins.match(new RegExp('w:'+edge+'="(\\d+)"'))?.[1]) > (i<2?1440:1800)) &&
      ['left','right','firstLine'].every(k=>indent.includes('w:'+k+'="')), {margins,indent});
    view = await open(file);
    const after = await offsets();
    check(suite,'reopened controls match the saved layout',await aligned() && before.every((v,i)=>Math.abs(v-after[i])<1), {before,after});
    await env.shot('saved');
    await frame().locator('[role="tab"][data-tab-key="view"]:visible').first().click();
    await frame().locator('[data-item-id="view.zoom.reset100"]:visible').first().click();
    await page.setViewportSize({width:574,height:745});
    await page.waitForTimeout(400);
    await frame().locator('.writer-document-preview__scroll').evaluate(e=>e.scrollTo(145,203));
    await page.waitForTimeout(300);
    check(suite,'narrow pane at 100% tracks both scroll axes',await aligned());
    await env.shot('scrolled');
    await closeView(view,{autosave:false});
    const holder = {id:'other',principal:'owner',signal:new AbortController().signal};
    const held = await docs.open({...env.scope,sessionId:'other'},file,holder);
    view = await open(file);
    await env.shot('read-only');
    const enabled = await frame().locator('.editor-h-ruler button:enabled,.editor-v-ruler button:enabled').count();
    check(suite,'read-only rulers cannot edit the document',view.mode==='view' && enabled===0, {mode:view.mode,enabled});
    check(suite,'read-only rulers align with the visible page',await aligned());
    await closeView(view,{autosave:false});
    await docs.close(held.id,holder,{autosave:false});
    check(suite,'no editor errors',env.errors.length===0,env.errors);
  } finally { await env.dispose(); }
}

async function documentSuite(browser) {
  const suite = 'document';
  const env = await environment(browser, suite);
  const { docs, kit, peer, page } = env;
  try {
    copyFileSync(path.join(fixtures, 'kit-edit.docx'), path.join(env.workspace, 'doc.docx'));
    copyFileSync(path.join(fixtures, 'sample.docx'), path.join(env.workspace, 'tracked.docx'));
    const savedText = () => unzipText(path.join(env.workspace, 'doc.docx'), 'word/document.xml');
    const kitText = content => content;
    const typed = tag => `KIT-${tag}`;
    // Click into the body text of the first page, then go to the end of that paragraph.
    const place = async () => {
      const glyph=env.frame().locator('text[data-writer-document-content]').first();
      await glyph.click({force:true,timeout:5000});
      await page.keyboard.press('End');
    };

    const first = await env.open('doc.docx');
    check(suite, 'a cold Kit work root opens the document within the 30 s font budget', !first.failed && first.ms < 30_000, { ms: first.ms, failed: first.failed?.message });
    if (first.failed) throw new Error('the document did not mount');
    await env.shot('mounted');
    // Before any edit the page holds what Kit imported, apart from the editor's own table node numbering.
    const imported = await (await kit.ready()).request('content', { documentId: docs.views.get(first.view.id).documentId });
    const mountedModel = await env.agent('snapshot');
    const atMount = imported.ok && mountedModel.ok ? differences(model(imported.content), model(mountedModel.result.content)) : ['unavailable'];
    const remaining = imported.ok && mountedModel.ok ? differences(model(imported.content, { withoutTableNodeIds: true }), model(mountedModel.result.content, { withoutTableNodeIds: true })) : ['unavailable'];
    check(suite, 'at mount the page model is Kit\'s import except Writer\'s load-time table node ids', remaining.length === 0 && atMount.every(line => line.includes('table-node:')), { remaining, atMount: atMount.length });
    // The zoom menu marks the active mode: "fit whole page" must be the selected item.
    await page.waitForTimeout(1000);
    await env.frame().locator('.editor-statusbar__zoom-value').click();
    const fitItem = env.frame().locator('[data-menu-binding-token="root:fit-whole-page"]');
    await fitItem.waitFor({ timeout: 5000 }).catch(() => {});
    const selected = await fitItem.getAttribute('data-selected').catch(() => null);
    const zoomText = (await env.frame().locator('.editor-statusbar__zoom-value').textContent().catch(() => '')).trim();
    await page.keyboard.press('Escape');
    check(suite, 'the document opens with the whole first page visible, like the preview', selected === 'true', { selected, zoom: zoomText });

    await typeUntilChanged(env, place, typed('HAND'));
    const flushed = await env.agent('flush');
    check(suite, 'a hand edit reaches Kit as numbered changes and the page reports it', flushed.ok && flushed.result.editRevision > 0 && docs.views.get(first.view.id).unsaved, flushed.ok ? flushed.result : flushed);
    check(suite, 'the file is untouched until a save', !savedText().includes(typed('HAND')));
    const kitContent = await (await kit.ready()).request('content', { documentId: docs.views.get(first.view.id).documentId });
    const snapshot = await env.agent('snapshot');
    const strip = { withoutTableNodeIds: true };
    const diff = kitContent.ok && snapshot.ok ? differences(model(kitContent.content, strip), model(snapshot.result.content, strip)) : ['unavailable'];
    check(suite, 'Kit\'s composed content equals the page\'s own model', kitContent.ok && snapshot.ok && diff.length === 0, { kit: kitContent.ok, page: snapshot.ok ? 'ok' : snapshot.message, diff });

    // A composition still open when the save starts is committed by prepare, once.
    await place();
    const cdp = await page.context().newCDPSession(page);
    const preedit = 'dianshizhizuochengguo'.repeat(8);
    await cdp.send('Input.imeSetComposition',{text:preedit,selectionStart:preedit.length,selectionEnd:preedit.length});
    await env.frame().waitForFunction(()=>document.querySelector('textarea[style*="--office-ime-span"]'));
    const contained=await env.frame().evaluate(()=>{
      const field=document.activeElement.getBoundingClientRect(), pane=document.querySelector('.writer-document-preview__scroll').getBoundingClientRect();
      return field.left>=pane.left-1 && field.right<=pane.right+1 && !document.querySelector('text[data-writer-document-content] set[attributeName="x"]');
    });
    check(suite,'long marked text stays inside the viewport without moving committed glyphs',contained);
    await cdp.send('Input.imeSetComposition', { text: 'KIT-IME', selectionStart: 7, selectionEnd: 7 });
    await page.waitForTimeout(300);
    const imeFlush = await env.agent('flush');
    await docs.save(first.view.id, peer);
    await cdp.detach().catch(() => {});
    const saved = savedText();
    check(suite, 'a composition in progress when saving is saved exactly once', imeFlush.ok && occurrences(saved, 'KIT-IME') === 1, { flush: imeFlush.ok, count: occurrences(saved, 'KIT-IME') });
    check(suite, 'save writes the edit into word/document.xml', saved.includes(typed('HAND')) && docs.views.get(first.view.id).unsaved === false);

    await env.closeView(first.view, { autosave: false });
    const second = await env.open('doc.docx');
    const reopened = await env.kitContent(second.view);
    check(suite, 'reopening shows the saved edit', !second.failed && reopened.content.includes(typed('HAND')));
    await typeUntilChanged(env, place, typed('AGAIN'));
    await env.agent('flush');
    await docs.save(second.view.id, peer);
    check(suite, 'a second edit after reopening saves too', savedText().includes(typed('AGAIN')) && savedText().includes(typed('HAND')));

    const fontMenu = env.frame();
    await fontMenu.getByTestId('toolbar.format-font-family.select.trigger').click();
    await fontMenu.getByTestId('toolbar.format-font-family.search').fill('Arial');
    await fontMenu.getByTestId('toolbar.format-font-family.option').filter({hasText:/Arial/i}).first().waitFor();
    const group = fontMenu.locator('.toolbar-font-select__menu .ui-menu__group-label:visible').first();
    check(suite, 'font search shows a localized result heading', (await group.textContent()) === '搜索结果');
    await page.keyboard.press('Escape');

    // A picture from the toolbar is stored through the Host and saved into the DOCX.
    const mediaBefore = mediaCount(path.join(env.workspace, 'doc.docx'), 'word/media/');
    await place();
    const inserted = await insertPicture(env, async () => {
      const f = env.frame();
      await f.getByRole('tab', {name:'插入', exact:true}).click();
      await page.waitForTimeout(400);
      await f.getByTestId('toolbar.insert-picture.trigger').click();
      await f.locator('[data-menu-binding-token="root:insert-picture-local"]').click();
    });
    await env.agent('flush');
    await docs.save(second.view.id, peer).catch(error => console.log('save after insert:', error.code, error.message));
    const mediaAfter = mediaCount(path.join(env.workspace, 'doc.docx'), 'word/media/');
    check(suite, 'a picture inserted from the toolbar is stored through the Host and saved into the DOCX', inserted && mediaAfter === mediaBefore + 1, { inserted, media: [mediaBefore, mediaAfter] });
    await env.closeView(second.view, { autosave: false });
    const third = await env.open('doc.docx');
    const withPicture = await env.kitContent(third.view);
    check(suite, 'the inserted picture is there after reopening', /modoc-asset:\/image\//.test(withPicture.content) && mediaAfter > mediaBefore);
    // A second, agent-inserted image must coexist with the one inserted from the ribbon.
    const jpeg = await page.evaluate(() => {
      const canvas = document.createElement('canvas');
      canvas.width = 1000; // The layout preview is resized. The saved file must contain the original JPEG.
      return canvas.toDataURL('image/jpeg').split(',')[1];
    });
    const add = await env.agent('apply', { ops: [
      { op: 'insertParagraph', text: 'Photo', ref: 'photo' },
      { op: 'addImage', paragraphRef: 'photo', path: 'photo.jpg', imageType: 'image/jpeg', imageBase64: jpeg },
    ] });
    await env.agent('flush');
    await docs.save(third.view.id, peer);
    await env.closeView(third.view, { autosave: false });
    const fourth = await env.open('doc.docx');
    const pictures = (await env.kitContent(fourth.view)).content;
    const file = path.join(env.workspace, 'doc.docx');
    const jpegMember = execFileSync('unzip', ['-Z1', file], { encoding: 'utf8' }).split('\n').find(member => /^word\/media\/.*\.jpe?g$/i.test(member));
    check(suite, 'agent image added to an existing Word file survives reopening alongside its original picture',
      add.ok && mediaCount(file, 'word/media/') === mediaAfter + 1 && pictures.includes('Photo') &&
      jpegMember && execFileSync('unzip', ['-p', file, jpegMember]).equals(Buffer.from(jpeg, 'base64')));
    await env.closeView(fourth.view, { autosave: false });

    const rewrite = (file, text) => rewriteWithPython(file, `import docx,sys\np=sys.argv[1]\nd=docx.Document(p)\nd.add_paragraph('${text}')\nd.save(p)`);
    await sharedChecks(env, suite, { name: 'doc.docx', place, savedText, typed, kitText, rewrite });

    // Tracked revisions: since office-kit 0.1.2 (Writer 0.1.1) the editor shows them without changing the document at
    // mount, so the view opens with nothing unsaved, the page holds Kit's import and the file stays as it was.
    const trackedFile = path.join(env.workspace, 'tracked.docx');
    const trackedBefore = readFileSync(trackedFile);
    const tracked = await env.open('tracked.docx');
    const trackedView = docs.views.get(tracked.view.id);
    const trackedUnsaved = trackedView?.unsaved;
    const trackedRevision = tracked.failed ? undefined : (await env.agent('flush')).result?.editRevision;
    const trackedImport = trackedView && await (await kit.ready()).request('content', { documentId: trackedView.documentId });
    const trackedModel = trackedView && await env.agent('snapshot');
    const trackedDiff = trackedImport?.ok && trackedModel?.ok ? differences(model(trackedImport.content, { withoutTableNodeIds: true }), model(trackedModel.result.content, { withoutTableNodeIds: true })) : ['unavailable'];
    if (trackedView) await env.closeView(tracked.view, { autosave: false });
    check(suite, 'a DOCX with tracked revisions opens unchanged and its file stays as it was', !tracked.failed && trackedUnsaved === false && trackedRevision === 0 && trackedDiff.length === 0
      && readFileSync(trackedFile).equals(trackedBefore) && unzipText(trackedFile, 'word/settings.xml').includes('<w:trackRevisions/>'),
      { failed: tracked.failed?.message, unsaved: trackedUnsaved, editRevision: trackedRevision, diff: trackedDiff.slice(0, 3) });

    await largeFile(env, suite, values['large-docx']);
    check(suite, 'no page errors', env.errors.length === 0, env.errors.slice(0, 5));
  } finally { await env.dispose(); }
}

/** Opens the suite's picture command, answers the file chooser with a PNG, and waits for the Host store. */
async function insertPicture(env, openCommand) {
  const picture = path.join(env.base, 'picture.png');
  writeFileSync(picture, PICTURE);
  const chooser = env.page.waitForEvent('filechooser', { timeout: 10_000 }).catch(() => null);
  const stored = env.page.waitForResponse(response => /\/kit\/v\/[^/]+\/media\?extension=/.test(response.url()) && response.request().method() === 'POST', { timeout: 20_000 }).catch(() => null);
  await openCommand().catch(error => console.log('insert command:', error.message));
  const fileChooser = await chooser;
  if (!fileChooser) { console.log('insert: no file chooser'); return false; }
  await fileChooser.setFiles(picture);
  const response = await stored;
  if (response?.status() !== 200) console.log('insert: store', response?.status() ?? 'never called');
  await env.page.waitForTimeout(1500);
  return response?.status() === 200;
}

async function sheetSuite(browser) {
  const suite = 'sheet';
  const env = await environment(browser, suite);
  const { docs, kit, peer, page } = env;
  try {
    copyFileSync(path.join(fixtures, 'kit-edit.xlsx'), path.join(env.workspace, 'book.xlsx'));
    // Strings may be shared or inline, depending on who wrote the file last.
    const savedText = () => unzipOptional(path.join(env.workspace, 'book.xlsx'), 'xl/sharedStrings.xml') + unzipText(path.join(env.workspace, 'book.xlsx'), 'xl/worksheets/sheet1.xml');
    const kitText = content => content;
    const typed = tag => `KIT-${tag}`;
    // Go to a cell through the name box (the input that shows the active cell's address), then type into it.
    const goTo = async cell => {
      const box = await env.frame().evaluate(() => {
        const input = [...document.querySelectorAll('input')].find(node => node.offsetParent && /^[A-Z]{1,3}[0-9]{1,7}$/.test(node.value));
        const rect = input?.getBoundingClientRect();
        return rect && { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
      });
      if (!box) throw new Error('the sheet has no name box');
      await page.mouse.click(box.x, box.y);
      await page.keyboard.press('Meta+A');
      await page.keyboard.type(cell);
      await page.keyboard.press('Enter');
      await page.waitForTimeout(200);
    };
    const write = async (cell, text) => { await goTo(cell); await page.keyboard.type(text); await page.keyboard.press('Enter'); };
    let row = 5;
    const place = async () => { await goTo(`A${row++}`); };

    const first = await env.open('book.xlsx');
    check(suite, 'a cold Kit work root opens the workbook', !first.failed, { ms: first.ms, failed: first.failed?.message });
    if (first.failed) throw new Error('the workbook did not mount');
    await env.shot('mounted');
    const iconFonts = await env.frame().evaluate(async () => { await document.fonts.ready; return ['LockIcons', 'DateMentionIcons'].map(family => [family, [...document.fonts].some(face => face.family.replaceAll('"', '') === family)]); });
    check(suite, 'the Host supplies the Sheet icon faces (LockIcons, DateMentionIcons)', iconFonts.every(([, found]) => found), iconFonts);

    for (let attempt = 0; attempt < 3 && !(await env.kitContent(first.view)).content.includes(typed('HAND')); attempt++) { await write('C1', typed('HAND')); await env.agent('flush'); }
    await env.shot('cell-edit');
    const flushed = await env.agent('flush');
    check(suite, 'a cell edit reaches Kit as numbered changes and the page reports it', flushed.ok && flushed.result.editRevision > 0 && docs.views.get(first.view.id).unsaved, flushed.ok ? flushed.result : flushed);
    check(suite, 'the file is untouched until a save', !savedText().includes(typed('HAND')));

    // A formula whose input changes: prepare stabilizes the formula cache, and the saved file carries it.
    // A formula input changes: the saved file must carry the recalculated cache (B3 = A3*3 = 15).
    await write('A3', '5');
    await page.waitForTimeout(1500);
    await env.agent('flush');
    await docs.save(first.view.id, peer);
    const sheetXml = unzipText(path.join(env.workspace, 'book.xlsx'), 'xl/worksheets/sheet1.xml');
    const b3 = /<c r="B3"[^>]*>(.*?)<\/c>/.exec(sheetXml)?.[1] ?? '';
    check(suite, 'save writes the cell edits into the XLSX', savedText().includes(typed('HAND')) && /<c r="A3"[^>]*><v>5<\/v>/.test(sheetXml) && /<f>A3\*3<\/f>/.test(b3),
      { row1: /<row r="1"[^>]*>.*?<\/row>/.exec(sheetXml)?.[0], shared: unzipOptional(path.join(env.workspace, 'book.xlsx'), 'xl/sharedStrings.xml').slice(-200) });
    // Known limitation (spec §13.6, Acceptance v8): the recalculated cache is not written; Excel recalculates on open.
    const calc = /<calcPr[^>]*>/.exec(unzipText(path.join(env.workspace, 'book.xlsx'), 'xl/workbook.xml'))?.[0] ?? '';
    check(suite, 'the formula is kept and the workbook recalculates on open (cache not written: known limitation)', /<f>A3\*3<\/f>/.test(b3) && /calcId="0"/.test(calc), { b3, calc, cacheWritten: /<v>15<\/v>/.test(b3) });

    await env.closeView(first.view, { autosave: false });
    const second = await env.open('book.xlsx');
    const reopened = await env.kitContent(second.view);
    check(suite, 'reopening shows the saved edit', !second.failed && reopened.content.includes(typed('HAND')));

    await goTo('D2');
    const inserted = await insertPicture(env, async () => {
      const f = env.frame();
      await f.getByRole('tab', {name:'插入', exact:true}).click();
      await page.waitForTimeout(400);
      await env.shot('insert-menu');
      await f.getByRole('button', { name: '图片', exact: true }).first().click();
      await f.locator('[data-menu-binding-token="root:floating-image"]').click();
    });
    await env.agent('flush');
    await docs.save(second.view.id, peer).catch(error => console.log('save after insert:', error.code, error.message));
    const workbook = path.join(env.workspace, 'book.xlsx');
    const members = execFileSync('unzip', ['-Z1', workbook], { encoding: 'utf8' }).split('\n');
    const media = members.filter(name => /^xl\/media\/[^/]+$/.test(name));
    const hasOriginal = media.some(name => execFileSync('unzip', ['-p', workbook, name]).equals(PICTURE));
    check(suite, 'a floating picture inserted from the toolbar saves its original image bytes into XLSX', inserted && hasOriginal, { inserted, media: media.length });
    await env.closeView(second.view, { autosave: false });
    // The picture is drawn from this view's media/ route by its Kit reference. (With this Sheet SDK a PNG,
    // floating or in a cell, loads through the editor's resolved URL; the worker bridge is covered by unit tests.)
    const picture = page.waitForResponse(response => /\/kit\/v\/[^/]+\/media\/modoc-assets%3A%2Fmedia%2F[A-Za-z0-9._-]+/.test(response.url()) && response.status() === 200, { timeout: 30_000 }).then(response => response.headers()['content-type'], () => undefined);
    const third = await env.open('book.xlsx');
    const shown = await picture;
    check(suite, 'the picture is there after reopening, read through this view\'s media route', shown === 'image/png' && /modoc-assets:\/media\//.test((await env.kitContent(third.view)).content), { contentType: shown });
    await env.closeView(third.view, { autosave: false });

    const rewrite = (file, text) => rewriteWithPython(file, `import openpyxl,sys\np=sys.argv[1]\nw=openpyxl.load_workbook(p)\nw.active['F9']='${text}'\nw.save(p)`);
    await sharedChecks(env, suite, { name: 'book.xlsx', place, savedText, typed, kitText, commit: () => page.keyboard.press('Enter'), type: value => page.keyboard.type(value), rewrite });
    await largeFile(env, suite, values['large-xlsx']);
    check(suite, 'no page errors', env.errors.length === 0, env.errors.slice(0, 5));
  } finally { await env.dispose(); }
}

// Submit through the real selection chip. Model replies are deterministic so we
// can deliver the second reply first and inspect the rendered tracks and file.
async function localEditSuite(browser) {
  for (const [suite,file] of [['sheet','kit-edit.xlsx'],['presentation','sample.pptx']]) {
    const env=await environment(browser,suite);
    try {
      copyFileSync(path.join(fixtures,file),path.join(env.workspace,file));
      await env.page.setViewportSize({width:1150,height:800});
      const opened=await env.open(file);
      if(opened.failed) throw new Error(opened.failed.message);
      const f=env.frame(), page=env.page, ppt=suite==='presentation';
      const call=async(op,args)=>{
        const response=await env.agent(op,args);
        if (!response.ok) throw new Error(response.message);
        return response.result;
      };
      const initial=await call('inspect',{});
      const refs=[];
      for (const number of [1,2]) {
        if (ppt) {
          const point=await f.waitForFunction(n=>{
            const body=document.querySelector('svg[data-mop-svg-definition-namespace^="mop-main"] [data-mop-logical-id="slide-1-object-'+n+'"][data-mop-svg-text-body]');
            const runs=Array.from(body?.querySelectorAll('text') ?? []).filter(run=>run.textContent.trim() && run.getBoundingClientRect().width>1);
            if (!runs.length) return;
            const box=runs[Math.floor(runs.length/2)].getBoundingClientRect();
            return {x:box.left+box.width/2,y:box.top+box.height/2};
          },number,{timeout:5000});
          const {x,y}=await point.jsonValue();
          await page.mouse.dblclick(x,y);
        } else {
          await page.mouse.click(number===1?230:550,230);
          if(number===1) await page.keyboard.press('Shift+ArrowDown');
        }
        await f.locator('[data-shimo-selection="chip"]').click({timeout:5000});
        const input=f.locator('[data-shimo-selection="input"]');
        await input.fill('改得更简洁');await input.press('Enter');
        await page.waitForFunction(n=>window.events.filter(e=>e.name==='selection-request').length===n,number);
        const sent=await page.evaluate(()=>window.events.findLast(e=>e.name==='selection-request'));
        const ref=sent.references[0], id='sel-0000cc0'+number;
        if (ref.kind!==(ppt?'pptx':'xlsx') || sent.references.length!==1) throw new Error('Incorrect edit target');
        await call('selectionStatus',{requestId:sent.requestId,ok:true,ids:[{number:ref.number,id}],independent:true});
        refs.push({...ref,id});
      }
      await f.waitForFunction(()=>Array.from(document.querySelectorAll('[data-shimo-agent="frame"]')).filter(el=>{
        const bar=el.querySelector('path[stroke-linecap="round"]');
        return el.getBoundingClientRect().width && bar && bar.style.display!=='none';
      }).length===2);
      const expectLabels = labels => f.waitForFunction(expected => {
        const visible = Array.from(document.querySelectorAll('[data-shimo-agent="cursor"]'))
          .filter(cursor => cursor.style.display !== 'none').map(cursor => cursor.querySelector('span')?.textContent);
        return JSON.stringify(visible) === JSON.stringify(expected);
      }, labels, {timeout:5000});
      await call('documentUi',{confirmation:{turn:false,selectionIds:[refs[1].id]}});
      await expectLabels(['Agent · 修改中','Agent · 待用户确认']);
      await env.shot('second-selection-confirmation');
      await call('documentUi',{confirmation:null});
      await expectLabels(['Agent · 修改中','Agent · 修改中']);
      check(suite,'only the second selected range waits for confirmation and both cursors resume',true);
      if (ppt) {
        const wordName = 'kit-edit.docx';
        copyFileSync(path.join(fixtures,wordName),path.join(env.workspace,wordName));
        const word = await env.docs.open(env.scope,wordName,env.peer);
        await page.evaluate(id => {
          if (!window.editorSurface.park()) throw new Error('PPT was not retained');
          document.querySelector('#mount').remove();
          const foreground = document.createElement('iframe');
          foreground.id = 'word';
          document.body.appendChild(foreground);
          addEventListener('message', e => {
            if (e.source===foreground.contentWindow && e.data?.id===id && e.data.type==='officesdk:ready') {
              window.wordReady = true;
              foreground.contentWindow.focus();
            }
          });
          const url = new URL(window.editorSurface.frame.src);
          url.searchParams.set('view', id);
          foreground.src = url.href;
        },word.id);
        await page.waitForFunction(()=>window.wordReady && document.activeElement?.id==='word');
      }
      for(const ref of [...refs].reverse()) {
        const text='改写'+ref.number;
        await call('rewrite',{...ref,...(ppt?{text}:{values:ref.cells.map(row=>row.map(()=>text))})});
      }
      const cards=await page.evaluate(()=>window.events.findLast(e=>e.draftState).draftState.changes);
      if (cards.map(c=>c.id).join()!==refs.map(r=>r.id).reverse().join()) throw new Error('Missing or out-of-order cards');
      if (ppt) {
        await call('flush',{});
        await env.docs.save(opened.view.id,env.peer);
        const focus = await page.evaluate(()=>document.activeElement?.id);
        if (focus !== 'word') throw new Error('Background rewrite took keyboard focus');
        if (!unzipText(path.join(env.workspace,file),'ppt/slides/slide1.xml').includes('改写2')) throw new Error('Background result missing from saved PPT');
        await page.evaluate(() => {
          document.querySelector('#word').remove();
          const mount = document.createElement('div');
          mount.style.height = '100%';
          document.body.appendChild(mount);
          window.editorSurface.attach(mount);
        });
        if (!JSON.stringify(await call('inspect',{})).includes('改写2')) throw new Error('Switched-back editor lost its rewrite');
        check(suite,'PPT finishes and saves while Word keeps focus; returning retains its edits and cards',true);
      }
      await call('changeDetail',{id:refs[0].id,action:'remove'});
      await call('changeDetail',{id:refs[1].id,action:'accept'});
      const final=await call('inspect',{});
      if (ppt && final.slides[0].shapes[0].text!==initial.slides[0].shapes[0].text) throw new Error('Undo changed neighbouring slide text');
      if (!JSON.stringify(final).includes('改写2')) throw new Error('Undo lost the independent change');
      check(suite,'two local edits wait independently and commit in reply order',true);
    } finally { await env.dispose(); }
  }
}

async function plannedPresentationSuite(browser) {
  const env = await environment(browser, 'presentation');
  const file = 'planned.pptx';
  const call = async (op, args) => {
    const answer = await env.agent(op, args);
    if (!answer.ok) throw new Error(answer.message);
    return answer.result;
  };
  try {
    copyFileSync(path.join(repo,'packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx'), path.join(env.workspace,file));
    await env.page.setViewportSize({width:850, height:680});
    const {view,failed} = await env.open(file);
    if (failed) throw new Error(failed.message);
    const frame = env.frame();
    const count = 6;
    const creating = call('apply',{prepareSlideCount:count});
    await frame.waitForFunction(n => document.querySelectorAll('.office-slide-generation[data-phase="creating"] [data-agent]').length === n, count);
    const {slideIds} = await creating;
    const state = () => frame.evaluate(() => ({
      sorter: !!document.querySelector('#ppt-editor-main[inert]'),
      viewTab: document.querySelector('[role=tab][aria-selected=true]')?.textContent,
      waiting: [...document.querySelectorAll('.office-slide-generation[data-phase=waiting]')].map(layer => layer.parentElement.dataset.thumbnailSlideId),
      patterns: [...document.querySelectorAll('.office-slide-generation [data-placeholder]')].map(layer => layer.innerHTML),
      layers: document.querySelectorAll('.office-slide-generation').length,
    }));
    let visible = await state();
    check('presentation-generation','all planned pages share the initial creation gesture and keep distinct placeholders', visible.sorter && /^(视图|View)$/i.test(visible.viewTab) && visible.waiting.length === count && new Set(visible.patterns).size === count, visible.viewTab);
    await env.shot('planned-waiting');
    const deck = await call('inspect',{});
    check('presentation-generation','cover and closing layouts are at the intended ends', deck.slides[0].shapes.length === 2 && deck.slides.at(-1).shapes.length === 1 && deck.slides.every((s,i) => s.id === slideIds[i]));
    const titles = ['城市步行观察','观察路线','记录方法','路口停留','街道变化','下一次观察'];
    const text = i => ({op:'setText', slideId:slideIds[i], shapeId:deck.slides[i].shapes[0].id, text:titles[i]});
    const write = (indices, extra) => call('apply',{ops:indices.map(text),...extra});
    const repeatedAdd = await env.agent('apply',{ops:[{op:'addSlide'}]});
    check('presentation-generation','duplicate page creation is rejected and leaves the plan intact', !repeatedAdd.ok && (await state()).waiting.length === count);
    const middle = call('apply',{ops:[3,2].flatMap(i=>[
      text(i),
      {op:'addShape',slideId:slideIds[i],shape:'Rectangle',left:60,top:150,width:220,height:120,fill:'#147D75',text:'实地观察'},
      {op:'addImage',slideId:slideIds[i],imageType:'image/png',imageBase64:PICTURE.toString('base64'),left:370,top:130,width:150,height:150},
    ])});
    const targets = [2,3].map(i=>({id:slideIds[i],shape:deck.slides[i].shapes[0].id,text:titles[i]}));
    await frame.waitForFunction(targets => targets.every(({id,shape,text}) => {
      const thumb = document.querySelector('[data-thumbnail-slide-id="'+id+'"]');
      const module = thumb?.querySelector('[data-module=setText][data-pulling]');
      if (!module || thumb.querySelector('svg').textContent.includes(text)) return false;
      // rc.33 paints empty inherited placeholders only once they have content.
      // Title bounds come from slideLayout2.xml in the test deck (9144000 EMUs wide).
      const page = thumb.getBoundingClientRect();
      const expected = thumb.querySelector('[data-mop-move-preview-id="'+shape+'"]')?.getBoundingClientRect()
        ?? {left:page.left + page.width * 457200 / 9144000, width:page.width * 8229600 / 9144000};
      const actual = module.getBoundingClientRect();
      const border = module.querySelector('[data-marquee]').getBoundingClientRect();
      return Math.abs(actual.left-expected.left)<2 && Math.abs(actual.width-expected.width)<2 && border.width>1 && border.width<actual.width-1;
    }), targets,{timeout:6000});
    check('presentation-generation','each agent pulls its actual inherited title bounds before any text is written',true);
    await frame.waitForFunction(targets => targets.every(({id,text}) => {
      const thumb = document.querySelector('[data-thumbnail-slide-id="'+id+'"]');
      const module = thumb.querySelector('[data-module=addShape][data-pulling]');
      return module && thumb.querySelector('svg').textContent.includes(text) && !thumb.querySelector('svg').textContent.includes('实地观察');
    }), targets,{timeout:6000});
    check('presentation-generation','both titles remain visible while the next modules are selected independently',true);
    await env.shot('planned-module-selection');
    await frame.waitForFunction(targets => targets.every(({id}) => {
      const thumb = document.querySelector('[data-thumbnail-slide-id="'+id+'"]');
      const module = thumb.querySelector('[data-module=addImage][data-pulling]');
      return module && thumb.querySelector('svg').textContent.includes('实地观察') && !thumb.querySelector('svg image')
        && Math.abs(parseFloat(module.style.left)-370/720*100)<.01;
    }), targets,{timeout:6000});
    check('presentation-generation','shape content is visible before the agent places the image at its requested coordinates',true);
    await middle;
    await frame.waitForFunction(ids=>ids.every(id=>document.querySelector('[data-thumbnail-slide-id="'+id+'"] svg image')),targets.map(t=>t.id));
    visible = await state();
    check('presentation-generation','two middle pages finish before the cover while the other four keep waiting', visible.sorter && visible.waiting.length === 4 && visible.waiting.includes(slideIds[0]) && !visible.waiting.includes(slideIds[3]));
    await frame.waitForFunction(pages => pages.every(([id,title]) =>
      [...document.querySelectorAll('[data-thumbnail-slide-id]')].find(el => el.dataset.thumbnailSlideId === id)?.querySelector('svg')?.textContent.includes(title)),
      [2,3].map(i => [slideIds[i],titles[i]]), {timeout:6000});
    check('presentation-generation','finished text is actually painted on both sorter thumbnails',true);
    await env.shot('planned-partial');
    await env.page.setViewportSize({width:470,height:690});
    await write([0],{completedSlideIds:[]});
    await write([5,1,4]);
    check('presentation-generation','a multi-batch page keeps the sorter open in a narrow pane', (await state()).sorter && (await state()).layers === 1);
    await call('apply',{ops:[{op:'setText',slideId:slideIds[0],shapeId:deck.slides[0].shapes[1].id,text:'以六页记录一次观察'}]});
    await frame.waitForFunction(() => document.querySelector('#ppt-editor-main:not([inert])') && !document.querySelector('.office-slide-generation'));
    const final = await call('inspect',{});
    check('presentation-generation','normal view selects page one and every page has its own returned content', final.selectedSlideIds[0] === slideIds[0] && final.slides.every((slide,i) => slide.shapes.some(s => s.text === titles[i])));
    check('presentation-generation','the completed deck opens the Home ribbon', await frame.locator('[role=tab][data-tab-key=Home]').getAttribute('aria-selected') === 'true');
    await env.page.setViewportSize({width:850,height:680});
    await env.shot('planned-finished');
    await call('flush',{});
    await env.docs.save(view.id,env.peer);
    await env.closeView(view,{autosave:false});
    const reopenedView = await env.open(file);
    const reopened = await call('inspect',{});
    check('presentation-generation','the saved file contains all pages and no temporary visuals', reopened.slides.length === count && reopened.slides.every((slide,i) => slide.shapes.some(s => s.text === titles[i])) && !(await state()).layers);
    // Opening the saved deck starts asynchronous font downloads. Let the view finish
    // mounting before navigating away so deliberately detaching it does not abort them.
    await env.frame().evaluate(async () => { await document.fonts.ready; });
    // The slide renderer also loads font binaries via fetch, outside the CSS FontFaceSet.
    await env.waitForFonts();
    await env.closeView(reopenedView.view,{autosave:false});
    const single = 'single.pptx';
    copyFileSync(path.join(repo,'packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx'), path.join(env.workspace,single));
    await env.page.emulateMedia({reducedMotion:'reduce'});
    await env.open(single);
    const one = await call('apply',{prepareSlideCount:1,slideLayouts:['blank']});
    const singleFrame = env.frame();
    await singleFrame.waitForFunction(() => document.querySelector('[data-thumbnail-slide-id] [data-phase=waiting]'));
    await call('apply',{ops:[{op:'addTextBox',slideId:one.slideIds[0],text:'一页概览',left:40,top:50,width:250,height:40}],completedSlideIds:[]});
    await call('documentUi',{endGeneration:true});
    const interrupted = await call('inspect',{});
    check('presentation-generation','ending a single-page partial generation clears the cursor and retains the written text', interrupted.slides.length === 1 && interrupted.slides[0].shapes.some(shape=>shape.text === '一页概览') && !await singleFrame.locator('.office-slide-generation').count());
    check('presentation-generation','no page errors',!env.errors.length,env.errors);
  } finally { await env.dispose(); }
}

async function confirmedPresentationSuite(browser) {
  const env = await environment(browser,'presentation');
  try {
    const target = 'Wuhan.pptx';
    const roles = ['cover','blank','title','title','blank','title','title','title','title','closing'];
    copyFileSync(path.join(repo,'packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx'), path.join(env.workspace,target));
    const boot = await env.open(target,{generation:'ppt-template', slideProgress:{done:[],partial:[]}, slidePlan:{slideCount:roles.length,slideLayouts:roles}});
    if (boot.failed) throw new Error(boot.failed.message);
    const inspect = async () => {
      const result = await env.agent('inspect',{});
      if (!result.ok) throw new Error(result.message);
      return result.result;
    };
    const prepared = await inspect();
    check('presentation-generation','a confirmed 10-page flexible deck opens on its cover with the planned thumbnails and agent stages before any parent edit',
      prepared.slides.length === roles.length && prepared.selectedSlideIds[0] === prepared.slides[0].id &&
      await env.frame().locator('.office-slide-generation[data-phase=waiting]').count() === roles.length);
    await env.shot('confirmed-wuhan');
    await env.agent('apply',{ops:[{op:'setText',slideId:prepared.slides[0].id,shapeId:prepared.slides[0].shapes[0].id,text:'武汉城市介绍'}]});
    check('presentation-generation','the first live edit writes to the initialized cover', (await inspect()).slides[0].shapes[0].text === '武汉城市介绍');
    check('presentation-generation','confirmed deck opens without editor errors',!env.errors.length,env.errors);
    const resumedFile = 'interrupted.pptx';
    copyFileSync(path.join(repo,'packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx'),path.join(env.workspace,resumedFile));
    const resumed = await env.open(resumedFile,{generation:'ppt-resume',slidePlan:{slideCount:8,slideLayouts:Array(8).fill('blank')}});
    if (resumed.failed) throw new Error(resumed.failed.message);
    const restored = await inspect();
    check('presentation-generation','an explicitly resumed empty draft is ready with eight slides in the sorter',restored.slides.length===8 && await env.frame().locator('.office-slide-generation[data-phase=waiting]').count()===8);
    await env.shot('resumed-eight');
    await env.page.evaluate(()=>{
      document.documentElement.style.setProperty('--office-scheme','dark');
      document.body.setAttribute('data-ds-dark-theme','');
    });
    const frame=env.frame();
    await frame.waitForFunction(()=>document.documentElement.dataset.officeTheme==='dark');
    for (const width of [1040,440]) {
      await env.page.setViewportSize({width,height:730});
      const colors=await frame.locator('[data-component="slide-thumbnail-list"]:visible').last().evaluate(list=>{
        const viewport=list.parentElement, box=viewport.getBoundingClientRect();
        return {grid:getComputedStyle(list).backgroundColor, viewport:getComputedStyle(viewport).backgroundColor,
          right:box.right, bottom:box.bottom, frameWidth:innerWidth, frameHeight:innerHeight};
      });
      check('presentation-generation',`slide sorter paints the whole dark viewport at ${width}px`,
        colors.grid==='rgb(35, 37, 40)' && colors.viewport===colors.grid && colors.right>=colors.frameWidth-2 && colors.bottom>colors.frameHeight-60,colors);
    }
    const second = restored.slides[1].id;
    const secondThumb = frame.getByRole('option').and(frame.locator('[data-slide-id="'+second+'"]'));
    await secondThumb.click();
    check('presentation-generation','page two is selected before the host ends the resumed generation', (await inspect()).selectedSlideIds[0] === second);
    const end = async () => {
      const reply = await env.agent('documentUi',{endGeneration:true});
      if (!reply.ok) throw new Error(reply.message);
    };
    await end();
    await frame.locator('#ppt-editor-main:not([inert])').waitFor();
    check('presentation-generation','host completion returns to slide one in Normal view with Home selected',
      (await inspect()).selectedSlideIds[0] === restored.slides[0].id &&
      await frame.locator('[role=tab][data-tab-key=Home]').getAttribute('aria-selected') === 'true' &&
      !await frame.locator('.office-slide-generation').count());
    await secondThumb.click();
    await end();
    check('presentation-generation','a late duplicate completion preserves subsequent navigation', (await inspect()).selectedSlideIds[0] === second);
  } finally { await env.dispose(); }
}

async function presentationRibbonSuite(browser) {
  const suite = 'presentation-ribbon';
  const env = await environment(browser,suite);
  try {
    await env.page.setViewportSize({width:576, height:730});
    const file = '上海介绍.pptx';
    copyFileSync(path.join(repo,'packages/dsh-adapter/skills/shimo-pptx/styles/slide-008/flexible.pptx'),path.join(env.workspace,file));
    const slidePlan = {slideCount:6,slideLayouts:['cover','title','title','blank','title','closing']};
    const boot = await env.open(file,{generation:'ppt-template',slidePlan,slideProgress:{done:[],partial:[]}});
    if (boot.failed) throw new Error(boot.failed.message);
    const frame = env.frame();
    const menu = frame.locator('[data-role="toolbar-ribbon-layout-switch-menu"]');
    const trigger = frame.locator('[data-role="toolbar-extra-menu"]:visible').first();
    const variant = '[data-role="toolbar-ribbon-body"]';
    const closed = async layout => await frame.locator(variant).first().getAttribute('data-toolbar-variant') === layout
      && await trigger.getAttribute('data-open') === 'false' && !await menu.isVisible();
    check(suite,'six Agent pages are ready with the single-line ribbon and its menu closed',
      await frame.locator('.office-slide-generation[data-phase=waiting]').count() === 6 && await closed('single-line'));
    await env.shot('initial');
    await trigger.click();
    await menu.waitFor({state:'visible'});
    await menu.locator('[data-layout="double-line"]').click();
    await menu.waitFor({state:'hidden'});
    check(suite,'users can open the native menu and select Classic',await closed('multi-line'));
    await trigger.click();
    await menu.locator('[data-layout="single-line"]').click();
    await menu.waitFor({state:'hidden'});
    check(suite,'users can switch back to Single line',await closed('single-line'));
    for (const [focused,expected] of [[true,'multi-line'],[false,'single-line']]) {
      await env.agent('documentUi',{focusMode:focused});
      await frame.locator(variant+'[data-toolbar-variant="'+expected+'"]').first().waitFor();
      await menu.waitFor({state:'hidden'});
      check(suite,focused ? 'focus mode applies Classic without leaving a menu' : 'leaving focus restores the preference with the menu closed',await closed(expected));
    }
    check(suite,'no editor errors',!env.errors.length,env.errors);
  } finally { await env.dispose(); }
}

// Hit-test the painted frame with the Sheet's own mouse handling. A second call to
// getBounding() would only compare the adapter with itself and miss coordinate drift.
async function sheetGeometrySuite(browser) {
  const suite = 'sheet-geometry';
  const env = await environment(browser, suite);
  try {
    copyFileSync(path.join(repo, 'packages/dsh-adapter/templates/blank.xlsx'), path.join(env.workspace, 'geometry.xlsx'));
    const { failed } = await env.open('geometry.xlsx');
    if (failed) throw new Error(failed.message);
    const frame = env.frame();
    const hitCell = async (x, y) => {
      await env.page.mouse.click(x, y);
      return frame.evaluate(() => [...document.querySelectorAll('input')].find(node => node.offsetParent && /^[A-Z]+[0-9]+$/.test(node.value))?.value);
    };
    const scale = frame.locator('.text-zoom-scale');
    for (const clicks of [0, -2, 4]) {
      for (let n = 0; n < Math.abs(clicks); n++) {
        const before = await scale.innerText();
        await frame.locator(clicks < 0 ? '.btn-zoomout' : '.btn-zoomin').click();
        await frame.waitForFunction(value => document.querySelector('.text-zoom-scale')?.innerText !== value, before);
      }
      const zoom = parseInt(await scale.innerText(), 10);
      const command = await env.agent('documentUi', {beginCreation: 'C4:F8'});
      if (!command.ok) throw new Error(command.message);
      const marquee = frame.locator('[data-shimo-agent=frame]:visible').first();
      await marquee.locator('path[stroke-linecap=round]').waitFor({state:'visible'});
      const {x, y, width, height} = await marquee.boundingBox();
      const corners = [[3, 3, 'C4'], [width-3, height-3, 'F8'], [-3, 3, 'B4'], [width+3, height-3, 'G8'], [3, -3, 'C3'], [width-3, height+3, 'F9']];
      const hits = [];
      for (const [dx, dy] of corners) {
        hits.push(await hitCell(x + dx, y + dy));
      }
      check(suite, 'C4:F8 boundaries match the native grid at ' + zoom + '%', corners.every((point, i) => hits[i] === point[2]), {x, y, width, height, hits});
      await env.agent('documentUi', {endGeneration:true});
    }
    const layout = await env.agent('apply', {ops: [
      {op:'insertColumns', column:'A', count:26}, {op:'insertRows', row:1, count:50},
      {op:'freezeRows', count:2},
    ]});
    if (!layout.ok) throw new Error(layout.message);
    const oldCell = await hitCell(370, 300);
    const nameBox = frame.locator('input:visible');
    for (const input of await nameBox.all()) {
      if ((await input.inputValue()) === oldCell) { await input.click(); break; }
    }
    await env.page.keyboard.press('Meta+A');
    await env.page.keyboard.type('Z50');
    await env.page.keyboard.press('Enter');
    await frame.waitForTimeout(300);
    const start = await hitCell(370, 300);
    const {row, column} = parseRange(start);
    check(suite, 'native Sheet viewport scrolled', row > parseRange(oldCell).row, {oldCell, start});
    const endColumn = columnLetters(column + 3);
    const address = (offset, end = false) => (end ? endColumn : columnLetters(column)) + (row + 1 + offset);
    const adjusted = await env.agent('apply', {ops:[{op:'setColumnWidth', columns:columnLetters(column+1), width:125}]});
    if (!adjusted.ok) throw new Error(adjusted.message);
    await env.agent('documentUi', {beginCreation:start + ':' + address(8,true)});
    const rows = Array.from({length:9}, (_, i) => [i, i+1, i+2, i+3]);
    const writing = env.agent('apply', {ops:[{op:'setValues',range:start,values:rows}]});
    const boxes = await frame.waitForFunction(() => {
      const rects = [...document.querySelectorAll('[data-shimo-agent=frame]')].filter(el => el.getClientRects().length && el.style.display !== 'none').map(el => {
        const {left, top, right, bottom} = el.getBoundingClientRect();
        return {left, top, right, bottom};
      });
      return rects.length === 3 && rects.every(r => r.right-r.left > 30 && r.bottom-r.top > 10) ? rects.sort((a,b) => a.top-b.top) : false;
    }, null, {timeout:8000});
    const positions = await boxes.jsonValue();
    const applied = await writing;
    if (!applied.ok) throw new Error(applied.message);
    const hits = [];
    for (const {left, top, right, bottom} of positions) {
      hits.push(await hitCell(left+3, top+3), await hitCell(right-3, bottom-3));
    }
    check(suite, 'three write frames follow scrolled cells with frozen rows and custom column width',
      isDeepStrictEqual(hits, [address(0),address(2,true),address(3),address(5,true),address(6),address(8,true)]), hits);
  } finally { await env.dispose(); }
}

async function sheetAppearanceSuite(browser) {
  const suite = 'sheet-appearance';
  const env = await environment(browser, suite);
  try {
    await env.page.setViewportSize({width: 425, height: 750});
    copyFileSync(path.join(fixtures, 'kit-edit.xlsx'), path.join(env.workspace, 'appearance.xlsx'));
    const opened = await env.open('appearance.xlsx');
    if (opened.failed) throw new Error(opened.failed.message);
    const frame = env.frame();
    const badge = frame.locator('[data-officesdk-community-badge]');
    await badge.waitFor({state: 'visible'});
    check(suite, 'the editor supplies its own attribution without a file toolbar', true);
    await env.page.evaluate(() => {
      const header = document.createElement('header');
      const link = document.createElement('a');
      link.href = 'https://officesdk.com/';
      link.textContent = 'OfficeSDK';
      header.style.cssText = 'display:flex;justify-content:flex-end;height:36px;align-items:center';
      header.append(link);
      document.body.prepend(header);
      document.querySelector('#mount').style.height = 'calc(100% - 36px)';
      window.editorSurface.setWebsiteLink(link);
    });
    await badge.waitFor({state: 'hidden'});
    check(suite, 'the file toolbar supplies the only visible website link', await env.page.getByRole('link', {name:'OfficeSDK'}).isVisible());

    for (const scheme of ['dark', 'light']) {
      await env.page.evaluate(theme => {
        document.documentElement.style.setProperty('--office-scheme', theme);
        document.body.toggleAttribute('data-ds-dark-theme', theme === 'dark');
      }, scheme);
      await frame.waitForFunction(theme => document.documentElement.dataset.officeTheme === theme, scheme);
      const [arrow, footer, tab] = await Promise.all(['.ui-tabs__scroll-button--right', '.sm-sheet-footer', '.sm-sheet-tab-item.active-tab'].map(
        selector => frame.locator(selector).evaluate(el => getComputedStyle(el).backgroundColor)
      ));
      const expected = scheme === 'dark' ? ['rgb(35, 37, 40)', 'rgb(35, 37, 40)', 'rgb(54, 58, 65)'] :
        ['rgb(255, 255, 255)', 'rgb(249, 249, 249)', 'rgb(255, 255, 255)'];
      check(suite, scheme + ' ribbon arrow, footer and selected tab', isDeepStrictEqual([arrow, footer, tab], expected), [arrow, footer, tab]);
      check(suite, scheme + ' keeps the editor corner clear', !(await badge.isVisible()));
    }
    await env.page.locator('header').evaluate(header => { header.hidden = true; header.style.display = 'none'; });
    await badge.waitFor({state: 'visible'});
    check(suite, 'hiding the file toolbar restores the editor attribution', true);
    await env.page.locator('header').evaluate(header => { header.hidden = false; header.style.display = 'flex'; });
    await badge.waitFor({state: 'hidden'});
    check(suite, 'restoring the toolbar clears the duplicate again', true);
    await env.page.locator('#doc').evaluate(frame => frame.requestFullscreen());
    await badge.waitFor({state: 'visible'});
    check(suite, 'the fullscreen editor carries its own attribution', true);
    await env.page.evaluate(() => document.exitFullscreen());
    await badge.waitFor({state: 'hidden'});
    check(suite, 'leaving fullscreen restores the toolbar as the sole attribution', true);
  } finally { await env.dispose(); }
}

async function sheetGrowthSuite(browser) {
  const suite = 'sheet-growth';
  const env = await environment(browser, suite);
  try {
    const file = 'wide.xlsx';
    copyFileSync(path.join(repo, 'packages/dsh-adapter/templates/blank.xlsx'), path.join(env.workspace, file));
    const opened = await env.open(file);
    if (opened.failed) throw new Error(opened.failed.message);
    const command = async (op, args) => {
      const reply = await env.agent(op, args);
      if (!reply.ok) throw new Error(reply.message+' '+JSON.stringify(env.errors));
      return reply.result;
    };
    const before = (await command('inspect')).sheets[0];
    const previousEdge = columnLetters(before.columnCount - 1);
    await command('apply', {ops:[{op:'setValues', range:'A1', values:[['Windows106']]}]});
    const changed = await command('rewrite', {kind:'xlsx', id:'expand-a1', original:'Windows106',
      anchor:{sheet:before.name,row:0,column:0,rowCount:1,columnCount:1},
      cells:[[{text:'Windows106',raw:'Windows106'}]], values:[['Windows106 扩写内容']]});
    check(suite, 'selection rewrite is confirmed in the live grid', changed.applied === true &&
      (await command('inspect')).sheets[0].cells.rows[0][0].text === 'Windows106 扩写内容', changed);
    await command('apply', {ops:[{op:'setValues', range:previousEdge+'1', values:[[7]]}]});
    const frame = env.frame();
    const zoomOut = async frame => {
      const zoom = frame.locator('.text-zoom-scale');
      for (let i = 0; i < 12 && parseInt(await zoom.innerText(), 10) > 20; i++) {
        const old = await zoom.innerText();
        await frame.locator('.btn-zoomout').click();
        await frame.waitForFunction(value => document.querySelector('.text-zoom-scale').innerText !== value, old);
      }
      return parseInt(await zoom.innerText(), 10);
    };
    const zoom = await zoomOut(frame);
    const planned = Math.max(21, before.columnCount + 3);
    const right = columnLetters(planned - 1);
    await command('documentUi', {beginCreation: 'A1:' + right + '40'});
    const afterPlan = (await command('inspect')).sheets[0];
    check(suite, 'creation covers the planned columns', afterPlan.columnCount >= planned, [before.columnCount, afterPlan.columnCount, right]);
    const marquee = frame.locator('[data-shimo-agent=frame]:visible').first();
    await marquee.locator('path[stroke-linecap=round]').waitFor({state:'visible'});
    const box = await marquee.boundingBox();
    await env.page.mouse.click(box.x + box.width - 2, box.y + box.height - 2);
    const hit = await frame.evaluate(() => [...document.querySelectorAll('input')].find(el => el.offsetParent && /^[A-Z]+[0-9]+$/.test(el.value))?.value);
    check(suite, 'native grid hit at the expanded marquee corner matches the plan at 20%', hit === right+'40' && zoom === 20, hit);
    const next = columnLetters(planned);
    const formulaCol = columnLetters(Math.max(26, planned + 1));
    await command('apply', {ops: [
      {op:'setValues', range:right+'2', values:[[20,21]]},
      {op:'setFormula', cell:formulaCol+'2', formula:'='+next+'2+'+previousEdge+'1'},
      {op:'formatRange', range:next+'2', bold:true},
      {op:'setColumnWidth', columns:formulaCol, width:85},
    ]});
    await command('documentUi', {endGeneration:true});
    await command('flush');
    await env.docs.save(opened.view.id, env.peer);
    await env.closeView(opened.view, {autosave:false});
    const reopened = await env.open(file);
    if (reopened.failed) throw new Error(reopened.failed.message);
    const sheet = (await command('inspect')).sheets[0];
    const cells = sheet.cells.rows;
    check(suite, 'A1 rewrite survives save and reopen', cells[0][0]?.text === 'Windows106 扩写内容', cells[0][0]);
    check(suite, 'existing edge and newly appended cells reopen at their original addresses',
      cells[0][before.columnCount-1]?.text === '7' && cells[1][planned-1]?.text === '20' && cells[1][planned]?.text === '21');
    const reopenedFrame = env.frame();
    await zoomOut(reopenedFrame);
    await command('documentUi', {beginCreation:formulaCol+'2'});
    const marker = reopenedFrame.locator('[data-shimo-agent=frame]:visible').first();
    await marker.waitFor({state:'visible'});
    const pos = await marker.boundingBox();
    await env.page.mouse.click(pos.x+pos.width/2, pos.y+pos.height/2);
    const selected = await command('readSelection');
    const expectedFormula = next+'2+'+previousEdge+'1';
    const summary = summarizeWorkbook({sheets:[sheet]}).sheets[0];
    check(suite, 'whole-sheet summary retains the formula-only last column',
      summary.formulas?.[formulaCol+'2'] === '='+expectedFormula, {used:summary.used, formulas:summary.formulas});
    const cellXml = unzipText(path.join(env.workspace,file),'xl/worksheets/sheet1.xml')
      .match(new RegExp('<c r="'+formulaCol+'2"[^>]*>(.*?)</c>'))?.[1];
    check(suite, 'formula in appended column reopens with the correct reference and saved value',
      selected.original === '='+expectedFormula && cellXml?.includes('<f>'+expectedFormula+'</f><v>28</v>'),
      {address:formulaCol+'2', formula:selected.original, cellXml});
  } finally { await env.dispose(); }
}

async function newFileSuite(browser) {
  for (const suite of ['word-creation','sheet-creation']) {
    const word = suite === 'word-creation';
    const env = await environment(browser,suite);
    try {
      const file = word ? '新建文稿.docx' : '新建表格.xlsx';
      copyFileSync(word ? path.join(repo,'packages/dsh-adapter/skills/shimo-docx/templates/gongwen.docx') : path.join(repo,'packages/dsh-adapter/templates/blank.xlsx'), path.join(env.workspace,file));
      const { view, failed } = await env.open(file);
      if (failed) throw new Error(failed.message);
      const frame = env.frame();
      const call = async (op,args) => { const result=await env.agent(op,args); if(!result.ok) throw new Error(op+': '+result.message); return result.result; };
      const bars = frame.locator('[data-shimo-agent=frame] path[stroke-linecap=round]:visible').first();
      await call('documentUi',{beginCreation:word?'page':'sheet'});
      await bars.waitFor({timeout:5000});
      const box=await frame.locator('[data-shimo-agent=frame]:visible').first().boundingBox();
      check(suite,'the initial placeholder covers the page or the visible grid',box.height>250 && box.width>300,box);
      await env.shot('01-planned');
      if (!word) {
        await call('documentUi',{endGeneration:true});
        await call('documentUi',{beginCreation:'A1:D9'});
        await bars.waitFor({timeout:4000});
        const range=await frame.locator('[data-shimo-agent=frame]:visible').first().boundingBox();
        check(suite,'a specified range uses its own dimensions',range.width<box.width && range.height<box.height,range);
      }
      const before=await call('inspect',{});
      const texts=['活动安排','场地准备','分组记录'].map((heading,i)=>heading+'。'+['记录每一处变化，并及时核对现场的情况。','按路线依次整理物品，留出通行空间。','写下观察时间和地点，再补充说明。'][i].repeat(4));
      const data=Array.from({length:9},(_,i)=>['第'+(i+1)+'组',i+1,i*2,i===0?'=B1+C1':null]);
      const ops=word ? texts.map(text=>({op:'insertParagraph',text})) : [{op:'setValues',range:'A1',sheet:before.sheets[0].name,values:data}];
      if (word) await frame.evaluate(() => {
        const holds = new Map();
        const sample = () => {
          for (const [node, held] of holds) {
            if (node.isConnected && getComputedStyle(node).display === 'none') held.visible = false;
          }
          if (holds.size) requestAnimationFrame(sample);
        };
        window.paragraphHolds = [];
        const observer = new MutationObserver(records => {
          const now = performance.now();
          for (const record of records) {
            if (record.type === 'attributes' && record.target.matches('[data-shimo-agent="cursor"][data-phase="complete"]')) {
              if (!holds.size) requestAnimationFrame(sample);
              holds.set(record.target, {start:now, visible:getComputedStyle(record.target).display !== 'none'});
            }
            for (const node of record.removedNodes) {
              const held = holds.get(node);
              if (held) {
                window.paragraphHolds.push({duration:now-held.start, visible:held.visible});
                holds.delete(node);
              }
            }
          }
        });
        observer.observe(document.body, {subtree:true, childList:true, attributes:true, attributeFilter:['data-phase']});
      });
      const write=call('apply',{ops,readToken:before.readToken});
      const many=await frame.waitForFunction(()=>[...document.querySelectorAll('[data-shimo-agent=cursor]')].filter(el=>getComputedStyle(el).display!=='none').length>=2,null,{timeout:6000}).then(()=>true,()=>false);
      check(suite,'independent agent cursors appear while content is writing',many);
      if (many) {
        await env.page.waitForTimeout(word ? 440 : 530);
        await env.shot('02-writing');
      }
      await write;
      if (word) {
        await frame.waitForFunction(count => window.paragraphHolds.length >= count, texts.length, {timeout:4000});
        const holds = await frame.evaluate(() => window.paragraphHolds);
        check(suite,'each completed paragraph retains its visible cursor for one second',holds.every(h => h.visible && h.duration >= 980 && h.duration < 1600), holds);
        await call('apply',{ops:[{op:'insertPageBreak'},{op:'insertParagraph',text:'第二页的最后一段。'}]});
        await frame.evaluate(()=>document.querySelector('.writer-document-preview__scroll')?.scrollTo(0,1000));
      }
      else await call('apply',{ops:[{op:'addSheet',name:'复核'},{op:'activateSheet',sheet:'复核'}]});
      await call('documentUi',{endGeneration:true});
      const end=await call('inspect',{});
      if (!word) check(suite,'the selected cell is A1 on the first worksheet',(await call('readSelection',{}))?.original === data[0][0]);
      const first = word ? await frame.evaluate(() => {
        const scroll = document.querySelector('.writer-document-preview__scroll');
        const paper = scroll.querySelector('svg[data-paint-key="page:1"]').getBoundingClientRect();
        const viewport = scroll.getBoundingClientRect();
        return Math.abs(paper.top - viewport.top) < 16 && paper.bottom <= viewport.bottom + 16;
      }) : end.sheets[0].active;
      check(suite,'completion returns to the beginning and clears the temporary frames',first && !await frame.locator('[data-shimo-agent=frame]:visible').count());
      if (word) {
        await env.page.setViewportSize({width:380,height:744});
        await frame.waitForFunction(()=>window.innerWidth<=380);
        await call('documentUi',{readingView:{generated:true}});
        await env.page.waitForTimeout(400);
        const origin = () => frame.evaluate(()=>{
          const s=document.querySelector('.writer-document-preview__scroll');
          return {x:s.scrollLeft,y:s.scrollTop,maxX:s.scrollWidth-s.clientWidth,maxY:s.scrollHeight-s.clientHeight,
            zoom:document.querySelector('.editor-statusbar__zoom-value')?.textContent};
        });
        const position=await origin();
        check(suite,'narrow Writer generation ends at both scroll origins',position.maxX>0 && position.maxY>0 && !position.x && !position.y,position);
        await frame.evaluate(()=>{
          const scroll=document.querySelector('.writer-document-preview__scroll');
          scroll.dispatchEvent(new WheelEvent('wheel',{bubbles:true,deltaX:32,deltaY:96}));
          scroll.scrollTo(32,96);
        });
        await env.page.waitForTimeout(500);
        const moved=await origin();
        check(suite,'later manual navigation stays put',moved.x>0 && moved.y>0 && moved.zoom===position.zoom,moved);
      }
      await call('flush',{});
      await env.docs.save(view.id,env.peer);
      await env.closeView(view,{autosave:false});
      const reloaded=await env.open(file);
      if(reloaded.failed)throw Error(reloaded.failed.message);
      const reopened=await call('inspect',{});
      const sheetXml=word ? '' : unzipText(path.join(env.workspace,file),'xl/worksheets/sheet1.xml');
      check(suite,'saved content survives reopen',word ? texts.every(text=>reopened.paragraphs.some(p=>p.text===text)) : data.every((line,i)=>reopened.sheets[0].cells.rows[i][0].text===line[0]) && sheetXml.includes('<f>B1+C1</f>'));
      await env.shot('03-finished');
    } catch(error){check(suite,'new file generation completed',false,error.message);}
    finally {await env.dispose();}
  }
}

async function liveReportingSuite(browser) {
  const suite = 'live-reporting', env = await environment(browser, suite);
  const root = path.join(repo, 'packages/dsh-adapter/skills/shimo-pptx');
  const { blankExistingDeck } = await import('../../packages/dsh-adapter/src/host/existing-deck.mjs');
  try {
    const name = 'quarter.pptx', file = path.join(env.workspace, name);
    const reportingData = { chart: { title: '构成', categories: ['甲','乙','丙'], values: [2,3,5] }, bars: [3,7,11,5,2] };
    writeFileSync(file, await blankExistingDeck({ stylesRoot: path.join(root, 'styles'), style: 'slide-002', dataRoot: env.workspace, reportingData }));
    let { view, failed } = await env.open(name, { generation: 'ppt-template' });
    if (failed) throw Error(failed.message);
    const call = async (method, params) => {
      const response = await env.agent(method, params);
      if (!response.ok) throw Error(response.message);
      return response.result;
    };
    const deck = await call('inspect', {});
    const waiting = () => env.frame().locator('.office-slide-generation[data-phase=waiting]').count();
    check(suite, 'eight waiting pages with empty editable titles', await waiting() === 8 && deck.slides.every(s => s.shapes.some(x => x.name === 'title-line0' && !x.text)));
    await env.shot('opening');
    await env.frame().evaluate(() => {
      window.maxAgents = 0;
      window.observer = new MutationObserver(() => { window.maxAgents = Math.max(window.maxAgents, document.querySelectorAll('.office-slide-generation[data-phase=writing]').length); });
      window.observer.observe(document.body, { subtree: true, attributes: true, childList: true });
    });
    for (let i = 0; i < 8; i += 2) {
      const pages = deck.slides.slice(i, i+2);
      const ops = pages.map((page, j) => ({ op: 'setText', slideId: page.id, shapeId: page.shapes.find(x => x.name === 'title-line0').id, text: '季度工作汇报 ' + (i+j+1) }));
      await call('apply', { ops, completedSlideIds: pages.map(page => page.id), slideProgress: { done: deck.slides.slice(0, i).map(s => s.id), partial: [] } });
      if (i === 2) check(suite, 'next edit restores sorter progress after loss of the live view', await waiting() === 4);
      if (i === 0) {
        check(suite, 'two visible agents completed their own pages; six pages are still waiting', await env.frame().evaluate(() => window.maxAgents) === 2 && await waiting() === 6);
        await env.shot('first-batch');
        // The desktop can remount its preview while a different conversation is selected.
        await call('flush', {}); await env.docs.whenIdle(view.id);
        await env.closeView(view, { autosave: true });
        const resume = { done: pages.map(page => page.id), partial: [] };
        ({ view, failed } = await env.open(name, { generation: 'ppt-template', slideProgress: resume }));
        if (failed) throw Error(failed.message);
        check(suite, 'remounted editor shows the first two finished slides, six waiting, and no concealed finished title',
          await waiting() === 6 && await env.frame().locator('[data-thumbnail-slide-id="' + pages[0].id + '"] .office-slide-generation').count() === 0);
        await env.shot('resumed');
        // Also recover when the same frame was returned to normal view between batches.
        await call('documentUi', { endGeneration: true });

      }
    }
    check(suite, 'normal view restored after all eight pages finish', await env.frame().locator('.office-slide-generation').count() === 0 && (await call('inspect', {})).selectedSlideIds?.includes(deck.slides[0].id));
    await call('flush', {}); await env.docs.whenIdle(view.id);
    const saved = await env.docs.save(view.id, env.peer);
    await env.closeView(view, { autosave: false });
    const reopened = await env.open(name);
    if (reopened.failed) throw Error(reopened.failed.message);
    const final = await call('inspect', {});
    const chart = unzipOptional(file,'ppt/*charts/chart*.xml');
    check(suite,'eight streamed titles and supplied native chart data survive reopening', saved.saved && final.slides.every((page, i) => page.shapes.some(s => s.text === '季度工作汇报 ' + (i+1))) && chart.includes('doughnutChart') && ['甲','乙','丙',2,3,5].every(x => chart.includes('>'+x+'<')));
    await env.shot('reopened'); check(suite, 'no editor errors', !env.errors.length, env.errors);
  } catch (error) { check(suite, 'live reporting', false, error.stack); } finally { await env.dispose(); }
}

// Delay the real document metadata request, so a fast local Kit cannot skip the waiting-state assertions.
async function editorOpeningSuite(browser) {
  const suite = 'editor-opening';
  for (const file of ['kit-edit.docx', 'kit-edit.xlsx', 'sample.pptx']) {
    const env = await environment(browser, suite);
    let release, opening;
    try {
      copyFileSync(path.join(fixtures,file), path.join(env.workspace,file));
      const word = file.endsWith('.docx');
      const dark = !file.endsWith('.xlsx');
      const scheme = dark ? 'dark' : 'light';
      await env.page.emulateMedia({colorScheme:dark?'light':'dark', reducedMotion:word?'no-preference':'reduce'});
      await env.page.locator('#doc').evaluate((frame,scheme)=>frame.style.setProperty('--office-scheme',scheme),scheme);
      const gate = new Promise(resolve => {release = resolve;});
      await env.page.route('**/kit/v/*/meta', async route=>{await gate; await route.continue();});
      opening = env.open(file);
      const loader = env.page.frameLocator('#doc').locator('#office-editor-loading');
      await loader.waitFor({state:'visible'});
      await env.page.waitForFunction(scheme=>document.querySelector('#doc').contentDocument?.documentElement.dataset.officeTheme===scheme,scheme);
      const appearance = await loader.evaluate(el => {
        const art = getComputedStyle(el,'::before');
        return {width:parseFloat(art.width),height:parseFloat(art.height),background:getComputedStyle(el).backgroundColor,animated:art.backgroundImage.includes('editor-loading.svg#')};
      });
      check(suite, file+' loading graphic uses the host theme and stays square',
        appearance.background===(dark?'rgb(35, 37, 40)':'rgb(255, 255, 255)') && appearance.animated===word && appearance.width===128 && appearance.height===128, appearance);
      if (word) {
        for (const [width, expected] of [[574,128],[400,96],[240,256/3],[90,60]]) {
          await env.page.setViewportSize({width,height:745});
          const measured=await loader.evaluate(el=>parseFloat(getComputedStyle(el,'::before').width));
          check(suite,'loading size at '+width+'px',Math.abs(measured-expected)<0.1,measured);
        }
        await env.page.setViewportSize({width:574,height:745});
        const image = await loader.screenshot();
        await env.page.waitForTimeout(8650);
        const next = await loader.screenshot();
        check(suite,'Word remains animated beyond a full cycle', !image.equals(next) && await loader.isVisible());
        await env.shot('word-dark');
        await env.page.setViewportSize({width:1280,height:800});
      } else {
        // Once painted, the reduced-motion mark must stay still until ready.
        await env.page.waitForTimeout(180);
        const image = await loader.screenshot();
        await env.page.waitForTimeout(340);
        check(suite, file+' respects reduced motion',image.equals(await loader.screenshot()));
      }
      release();
      const opened = await opening;
      if (opened.failed) throw Error(opened.failed.message);
      check(suite,file+' removes the overlay on ready',await loader.isHidden());
      if (word) {
        const frame=env.frame(), pane=frame.locator('[data-role="left-panel"]');
        const setFocus=active=>env.agent('documentUi',{focusMode:active});
        await pane.waitFor();
        check(suite,'wide Word editor opens the outline automatically',await pane.isVisible());
        await env.page.setViewportSize({width:620,height:800});
        await pane.waitFor({state:'hidden'});
        await setFocus(true);
        await pane.locator('[data-role="left-panel-tab-outline"][aria-selected="true"]').waitFor();
        const handle=pane.locator('[data-role="left-panel-resize-handle"]');
        check(suite,'outline opens at the native minimum',await handle.getAttribute('aria-valuenow')===await handle.getAttribute('aria-valuemin'));
        await handle.press('ArrowRight');
        check(suite,'outline remains resizable',Number(await handle.getAttribute('aria-valuenow'))>Number(await handle.getAttribute('aria-valuemin')));
        const counts=frame.locator('[data-testid="statusbar.word-count"]');
        const bounds=await counts.boundingBox();
        for (const x of [5,bounds.width/2,bounds.width-5]) {
          await env.page.mouse.click(bounds.x+x,bounds.y+bounds.height/2);
        }
        check(suite,'live counts are visible without opening a stats dialog',
          await counts.isVisible() && await counts.isDisabled() && await counts.getAttribute('role')==='group' &&
          await counts.locator('.editor-statusbar__stat-value').count()===2 && await frame.locator('[data-testid="dialog.file-info"]').count()===0);
        await pane.locator('[data-role="left-panel-close"]').click();
        await pane.waitFor({state:'hidden'});
        await setFocus(true);
        check(suite,'repeated focus synchronization respects a manual close',await pane.isHidden());
        await setFocus(false);
        await setFocus(true);
        await pane.waitFor();
        check(suite,'re-entering focus opens Headings again',await pane.locator('[data-role="left-panel-tab-outline"]').getAttribute('aria-selected')==='true');
        await setFocus(false);
        await pane.waitFor({state:'hidden'});
        check(suite,'leaving focus restores the ordinary view',await pane.isHidden());
      }
      await env.closeView(opened.view,{autosave:false});
      if (word) {
        await env.page.unroute('**/kit/v/*/meta');
        await env.page.route('**/kit/v/*/meta',route=>route.fulfill({status:503,contentType:'application/json',body:'{"message":"Fixture unavailable"}'}));
        const failed=await env.open(file);
        check(suite,'opening failure returns control to the host error view',Boolean(failed.failed) && await loader.isHidden());
      }
    } catch (error) { check(suite,file,false,error.message); }
    finally { release?.(); await opening?.catch(()=>{}); await env.dispose(); }
  }
}

// A round trip through each real editor, including Unicode paths and spaces.
async function desktopSmokeSuite(browser,workflow=false) {
  for (const kind of workflow?['docx','xlsx','pptx']:['docx','tracked-docx','xlsx','pptx']) {
    const ext=kind.split('-').at(-1);
    const suite=(workflow?'workflow-':'desktop-smoke-')+kind;
    const env=await environment(browser,suite);
    try {
      const file='兼容 测试.'+ext;
      // sample.docx has Track Changes enabled. Exercise keyboard input there and the Agent on a normal DOCX.
      if(workflow){
        const {renderWork}=await import('../../packages/dsh-adapter/src/tools/work-output.mjs');
        const units=Array.from({length:ext==='pptx'?20:3},(_,i)=>({
          title:'单元 '+(i+1),lines:['OfficeSDK draft '+(i+1)],rows:[['OfficeSDK draft '+(i+1),i+1]]
        }));
        writeFileSync(path.join(env.workspace,file),await renderWork(ext,units));
      }else copyFileSync(path.join(fixtures,kind==='docx'?'kit-edit.docx':'sample.'+ext),path.join(env.workspace,file));
      const open=async()=>{
        const opened=await env.open(file);
        if(opened.failed)throw Error(opened.failed.message);
        return opened.view;
      };
      const call=async(op,args)=>{
        const response=await env.agent(op,args);
        if(!response.ok)throw Error(response.message);
        return response.result;
      };
      const view=await open(), before=await call('inspect'), marker='OfficeSDK 验证 '+ext;
      if(workflow){
        const expected=ext==='pptx'?20:3;
        check(suite,'generated content reaches the editor',JSON.stringify(before).includes('OfficeSDK draft '+expected) &&
          (ext!=='pptx' || before.slides.length===20),env.errors);
        await env.shot('opened');
      }
      const operation=ext==='docx'?{op:'insertParagraph',text:marker}
        :ext==='xlsx'?{op:'setValues',range:'A1',values:[[marker]]}
        :{op:'addTextBox',slideId:before.slides[0].id,text:marker,left:30,top:40,width:350,height:60};
      if(kind==='tracked-docx'){
        await typeUntilChanged(env,async()=>{
          await env.frame().locator('text[data-writer-document-content]').first().click({force:true,timeout:5000});
          await env.page.keyboard.press('End');
        },marker);
      }else await call('apply',{ops:[operation]});
      await call('flush');
      await env.docs.whenIdle(view.id);
      const saved=await env.docs.save(view.id,env.peer);
      await env.closeView(view,{autosave:false});
      await open();
      const after=await call('inspect');
      check(suite,'edited content survives closing and reopening',saved.saved && JSON.stringify(after).includes(marker),env.errors);
      await env.shot('reopened');
    } catch(error){check(suite,'open, edit, save and reopen',false,[error.message,...env.errors.slice(0,2)]);}
    finally {await env.dispose();}
  }
}

const browser = await chromium.launch({ headless: !values.headed,
  ...(process.platform==='win32' && process.env.OFFICESDK_TEST_BROWSER ? {executablePath:process.env.OFFICESDK_TEST_BROWSER} : {}) });
try {
  for (const [name, run] of [['editor-opening', editorOpeningSuite], ['desktop-smoke', desktopSmokeSuite], ['workflow', browser=>desktopSmokeSuite(browser,true)], ['live-reporting', liveReportingSuite], ['document', documentSuite], ['writer-rulers', writerRulerSuite], ['sheet', sheetSuite], ['local-edit', localEditSuite], ['presentation-generation', plannedPresentationSuite], ['presentation-generation', confirmedPresentationSuite], ['presentation-ribbon', presentationRibbonSuite], ['file-creation', newFileSuite], ['sheet-geometry', sheetGeometrySuite], ['sheet-growth', sheetGrowthSuite], ['sheet-appearance', sheetAppearanceSuite]]) {
    if (values.suite !== 'all' && values.suite !== name) continue;
    try { await run(browser); } catch (error) { check(name, `the ${name} run finished`, false, error.message); }
  }
} finally { await browser.close(); }
const failed = results.filter(result => !result.ok);
console.log(`${results.length - failed.length}/${results.length} passed`);
process.exit(failed.length ? 1 : 0);
