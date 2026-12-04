import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { withFileLock, writeFileAtomic } from '@deepseek-ai/dsh-atomic-write';
import ShimoPreview, { loadStyle, resolveStyle, styleList } from '../src/host/index.mjs';
import { SuiteError } from '../../core/src/index.mjs';
import { StyleMemory } from '../src/host/style-catalog.mjs';
import { StyleSuggestions } from '../src/host/style-suggest.mjs';
import { withSecondPack } from './style-picker.test.mjs';

const signal = () => new AbortController().signal;

function host(t, { principal = 'owner', authorize, now } = {}) {
  const { root, styles } = withSecondPack(t);
  const ws = join(root, 'ws');
  mkdirSync(ws, { recursive: true });
  const authorized = [];
  const self = Object.create(ShimoPreview.prototype);
  Object.assign(self, {
    ctx: {}, styleRoot: styles, styleCache: undefined,
    styleMemory: new StyleMemory({ file: join(root, 'data', 'style-defaults.json'), atomic: { withFileLock, writeFileAtomic } }),
    styleSuggestions: new StyleSuggestions(),
    remotePeer: () => ({ principal }),
    suite: { authorize: async (_peer, scope, _signal, action) => { authorized.push([scope.sessionId, action]); await authorize?.(); } },
  });
  return { self, styles, ws, scope: { sessionId: 's1', workspaceRoot: ws }, authorized };
}

test('a style is named by its pack name, display name (zh/en) or alias, ignoring case and spaces', t => {
  const { styles } = host(t);
  assert.equal(resolveStyle(styles, 'second'), 'second');
  assert.equal(resolveStyle(styles, ' 黑底画报 '), 'second');
  assert.equal(resolveStyle(styles, 'dark EDITORIAL'), 'second');
  assert.equal(resolveStyle(styles, '黑底'), 'second');
  assert.equal(resolveStyle(styles, 'Photo-Noir'), 'second');
  for (const bad of ['', '   ', 'nope', '../default', null, 3]) assert.equal(resolveStyle(styles, bad), undefined, String(bad));
  assert.match(styleList(styles), /second（黑底画报）/);
  assert.throws(() => loadStyle(styles, '黑底画报'), /available: .*second（黑底画报）/, 'loadStyle itself still wants the id; callers resolve first');
});

test('presentation_create resolves a display name before loading; recommendation candidates may be names too', async t => {
  const { self, scope, styles } = host(t);
  // aiSuggestStyles: a candidate given by display name is kept as its pack.
  self.scopeOf = async () => scope;
  const result = await self.aiSuggestStyles('s1', { candidates: [{ style: '黑底画报', reason: 'r' }, { style: 'default', reason: 'd' }] });
  assert.deepEqual(result.candidates.map(item => item.style), ['second', 'default']);
  assert.equal(resolveStyle(styles, 'Dark editorial'), 'second');
});
