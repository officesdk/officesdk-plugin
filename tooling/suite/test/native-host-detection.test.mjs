import test from 'node:test';
import assert from 'node:assert/strict';
import {chooseHost, hosts} from '../../../packages/installer/bin/hosts.mjs';

test('deferred clients cannot install into another client through inherited hints', () => {
  for (const [id, app] of [['kimi','Kimi'], ['kimi','Kimi Work'], ['qwen', 'QwenWorkCN'], ['doubao', 'DoubaoWork']]) {
    assert.ok(!hosts.includes(id));
    assert.throws(() => chooseHost(id, {}, []), /does not support/);
    assert.throws(() => chooseHost(undefined, {CODEX_THREAD_ID: 'test'}, [
      '/usr/bin/node', '/Applications/' + app + '.app/Contents/MacOS/' + app,
      '/Applications/Codex.app/Contents/MacOS/Codex'
    ]), /does not support/);
    assert.throws(() => chooseHost(undefined, {CURSOR_AGENT: '1', TERM_PROGRAM: app}, []), /does not support/);
  }
});
