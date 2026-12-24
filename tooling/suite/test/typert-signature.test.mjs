import test from 'node:test';
import assert from 'node:assert/strict';
import { remoteSignatureProblems } from '../bundle-adapter.mjs';

test('Typert catches a misplaced cancellation signal even when the bundle preserves all names', () => {
  const service = parameters => `const METHODS = ['open'];
class ShimoPreview extends Service {
  async open(${parameters}) {}
}`;
  for (const params of ['path, author, signal', 'path, signal', 'path']) {
    const input = service(params);
    assert.deepEqual(remoteSignatureProblems(input, input), []);
  }
  const broken = service('path, signal, author');
  assert.match(remoteSignatureProblems(broken, broken).join(' '), /open.*signal.*final parameter/);
});
