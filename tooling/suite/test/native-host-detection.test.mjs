import test from 'node:test';
import assert from 'node:assert/strict';
import {chooseHost} from '../../../packages/installer/bin/hosts.mjs';

test('recognizes personal clients by name and by the closest native bundle', () => {
  for (const [host, app] of [['kimi','Kimi'],['kimi','Kimi Work'],['qwen','QwenWorkCN'],['doubao','DoubaoWork']]) {
    assert.equal(chooseHost(host, {}, []),host);
    assert.equal(chooseHost(undefined,{CODEX_THREAD_ID:'parent'},['/Applications/'+app+'.app/Contents/MacOS/'+app]),host);
  }
});
