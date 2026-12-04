import test from 'node:test';
import assert from 'node:assert/strict';
import { chooseHost } from '../bin/hosts.mjs';

test('explicit target, then closest identified parent, then unambiguous environment', () => {
  assert.equal(chooseHost('dsh', {CODEX_THREAD_ID: '1'}, ['/Applications/Cursor.app/Contents/MacOS/Cursor']), 'dsh');
  assert.equal(chooseHost(null, {CODEX_THREAD_ID: '1'}, ['/Applications/Cursor.app/Contents/Helpers/helper']), 'cursor');
  assert.equal(chooseHost(null, {CODEX_THREAD_ID: '1'}, []), 'codex');
  assert.throws(() => chooseHost(null, {CODEX_THREAD_ID: '1', CURSOR_AGENT:'1'}, []));
  assert.throws(() => chooseHost(null, {}, ['/usr/bin/node']));
  assert.throws(() => chooseHost('not-a-host', {}, []));
});

test('recognizes detached WorkBuddy chat shells without misidentifying CodeBuddy', () => {
  for (const env of [{WORKBUDDY_CONFIG_DIR:'/profile'}, {WORKBUDDY_RESOURCES_PATH:'/Applications/WorkBuddy.app/Contents/Resources'}, {CODEBUDDY_CONFIG_DIR:'/user/.workbuddy'}]) {
    assert.equal(chooseHost(undefined, env, ['/bin/zsh']), 'workbuddy');
  }
  assert.throws(() => chooseHost(undefined, {CODEBUDDY_CONFIG_DIR:'/user/.codebuddy'}, []), /Select the current client/);
  assert.throws(() => chooseHost(undefined, {WORKBUDDY_CONFIG_DIR:'/profile', CODEX_THREAD_ID:'1'}, []), /Select the current client/);
});

test('recognizes Grok Build even when its bundled executable is named Cursor', () => {
  assert.equal(chooseHost(undefined,{},['/Users/test/Applications/Grok Build.app/Contents/MacOS/Cursor']), 'grok');
});
