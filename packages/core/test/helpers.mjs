import { zip } from '../src/zip.mjs';
export { zip };
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { SuiteError, SuiteService } from '../src/index.mjs';

export const scope = { sessionId: 'session-a', workspaceRoot: '/authorized' };
export const signal = () => new AbortController().signal;
export const peerOf = (id = 'peer-a', principal = 'owner') => ({ id, principal, signal: new AbortController().signal });
export const MAIN = { docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' };

/** Import layouts mirror what a converter writes; export packs the snapshot's content into an Office zip. */
export function fakeConverter(overrides = {}) {
  const calls = { import: 0, export: 0, exports: [] };
  const converter = {
    calls,
    capabilities: () => Object.fromEntries(['docx', 'xlsx', 'pptx'].map(f => [f, { import: true, preview: true, edit: true, save: true, export: true }])),
    async import({ format, output }, sgn) {
      calls.import++;
      if (overrides.import) return overrides.import({ format, output }, sgn);
      if (format === 'docx') {
        await writeFile(join(output, 'content.json'), '{"doc":1}');
        await mkdir(join(output, 'image')); await writeFile(join(output, 'image', 'a.png'), 'png');
        return { format, content: 'content.json', assets: ['image'] };
      }
      if (format === 'xlsx') {
        await mkdir(join(output, 'workbook.modoc', 'media'), { recursive: true });
        await writeFile(join(output, 'workbook.modoc', 'content'), 'modoc-1');
        await writeFile(join(output, 'workbook.modoc', 'media', 'a.png'), 'png');
        return { format, content: 'workbook.modoc/content', assets: ['workbook.modoc/media'] };
      }
      await writeFile(join(output, 'content.json'), '{"slides":[]}');
      await mkdir(join(output, 'media')); await writeFile(join(output, 'media', 'a.png'), 'png');
      return { format, content: 'content.json', assets: ['media'] };
    },
    async export({ format, snapshot, content, output }, sgn) {
      calls.export++;
      if (overrides.export) return overrides.export({ format, snapshot, content, output }, sgn);
      const text = await readFile(join(snapshot, content), 'utf8');
      calls.exports.push(text);
      await writeFile(output, zip({ '[Content_Types].xml': '<Types/>', [MAIN[format]]: text, ...(overrides.extra ?? {}) }));
      return { output };
    },
  };
  return converter;
}

export async function fixture(t, options = {}) {
  const root = await mkdtemp(join(tmpdir(), 'suite-core-test-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const runtimeRoot = join(root, 'runtime'), tempRoot = join(root, 'temp'), dataRoot = join(root, 'data');
  await mkdir(runtimeRoot); await writeFile(join(runtimeRoot, 'preview.html'), '<html>preview</html>');
  const state = { version: 1, data: Buffer.from('original'), allowed: true, denyActions: new Set(), writes: [], authorizations: [], outside: new Set(), denied: new Set() };
  const source = {
    async stat(s, path, sgn) {
      sgn.throwIfAborted();
      if (s.sessionId !== scope.sessionId) throw new SuiteError('forbidden', 'denied');
      return { absolutePath: '/authorized/' + path, version: `v${state.version}`, bytes: state.data.length };
    },
    async readBytes(s, path, opts, sgn) { const info = await this.stat(s, path, sgn); return { ...info, data: opts.range ? state.data.subarray(0, 1) : state.data, eof: true }; },
  };
  const writer = {
    async replace(s, path, data, { expectedVersion, approved }, sgn) {
      sgn.throwIfAborted();
      if (state.writeError) throw state.writeError;
      if (state.outside.has(path) && !approved) throw new SuiteError('sandbox-denied', 'The target is outside the writable roots.');
      if (expectedVersion !== `v${state.version}`) throw new SuiteError('source-changed', 'changed');
      state.version++; state.data = Buffer.from(data); state.writes.push({ path, data });
      return { version: `v${state.version}`, absolutePath: '/authorized/' + path };
    },
    async writeAccess(s, path) { return state.denied?.has(path) ? 'denied' : state.outside.has(path) ? 'outside' : 'allowed'; },
    async create(s, path, data) {
      if (state.writes.some(w => w.path === path)) throw new SuiteError('exists', 'exists');
      state.writes.push({ path, data, created: true });
      return { absolutePath: '/authorized/' + path, version: 'new' };
    },
  };
  const authorizer = {
    async authorize(peer, s, sgn, args) {
      state.authorizations.push(args.action);
      if (!state.allowed || state.denyActions.has(args.action)) throw new SuiteError('forbidden', 'denied');
    },
  };
  const converter = options.converter ?? fakeConverter();
  const service = new SuiteService({ source, writer: options.noWriter ? undefined : writer, authorizer, converter, runtimeRoot, tempRoot, dataRoot, limits: options.limits, now: options.now, hostCapabilities: options.hostCapabilities });
  t.after(() => service.dispose());
  return { service, state, root, tempRoot, dataRoot, converter, source, writer };
}

export const taskDirs = async dir => (await import('node:fs/promises')).readdir(dir).then(n => n.filter(x => x.startsWith('officesdk-')), () => []);
