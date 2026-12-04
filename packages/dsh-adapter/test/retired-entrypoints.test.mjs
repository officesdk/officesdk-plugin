import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import ShimoPreview from '../src/host/index.mjs';
import { MODULES } from '../src/client/toolbar.mjs';

test('the document editor does not expose the retired account and inspiration interfaces', () => {
  const entry = readFileSync(new URL('../src/client/plugin.mjs', import.meta.url), 'utf8');
  assert.doesNotMatch(entry, /registerInspirationLibrary|registerStylePicker\(|createAccountSource/);
  assert.ok(!MODULES.includes('account'));
  for (const method of ['rememberStyle', 'selectTemplate', 'templatePick']) {
    assert.equal(typeof ShimoPreview.prototype[method], 'undefined', method);
  }
});
