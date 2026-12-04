import test from 'node:test';
import assert from 'node:assert/strict';
import { focusComposer } from '../src/client/style-picker.mjs';

test('focus: the keyboard goes to the nearest composer editor going up, root first, then Lexical', () => {
  const calls = [];
  const editor = { focus: () => calls.push('root'), __lexicalEditor: { focus: () => calls.push('lexical') } };
  const pane = { querySelector: selector => (selector.includes('lexical') ? editor : null) };
  const from = { parentElement: { querySelector: () => null, parentElement: pane } };
  assert.equal(focusComposer(from), true);
  assert.deepEqual(calls, ['root', 'lexical']);
  assert.equal(focusComposer({ parentElement: null }), false);
});
