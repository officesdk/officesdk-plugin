import test from 'node:test';
import assert from 'node:assert/strict';
import {writeFile,readFile} from 'node:fs/promises';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {setup,owner} from './helpers.mjs';
import {verifySaved} from '../src/saved-package.mjs';

for(const [ext,kind] of Object.entries({docx:'document',xlsx:'sheet',pptx:'presentation'})){
  test('read back '+kind+' with the real ZIP directory and reject mismatched or truncated files',async t=>{
    const {workspace}=setup(t);
    const file=fileURLToPath(new URL('../../../test/fixtures/sample.'+ext,import.meta.url));
    assert.ok((await verifySaved(file,kind)).bytes>0);
    await assert.rejects(verifySaved(file,kind==='sheet'?'presentation':'sheet'));
    const bad=join(workspace,'short.'+ext);
    await writeFile(bad,(await readFile(file)).subarray(0,-20));
    await assert.rejects(verifySaved(bad,kind));
  });
}
test('a positive Kit response does not clear unsaved changes on failed disk readback',async t=>{
  const {docs,scope,kit}=setup(t);
  kit.verifySaved=verifySaved;
  const view=await docs.open(scope,'deck.pptx',owner());
  await docs.change(view.id,owner(),{seq:0,format:'mop-v1',body:'change'});
  await assert.rejects(docs.save(view.id,owner()),{code:'unavailable'});
  assert.equal(docs.view(view.id,owner()).unknown,true);
  assert.equal(docs.view(view.id,owner()).unsaved,true);
  assert.equal((await docs.close(view.id,owner())).saved,false);
});
