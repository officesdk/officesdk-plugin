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
