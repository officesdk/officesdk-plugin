import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import {tmpdir} from 'node:os';
import path from 'node:path';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {writePersonalSkills} from '../native-skills.mjs';
import {createWordWithReceipt} from '../../../adapters/native/hermes/runtime/initial-word.mjs';
import {officialDocument} from '../../../packages/dsh-adapter/src/host/official-document.mjs';

test('a ready official document reaches the native creator once and is never reinserted', async () => {
  const calls = [];
  const execute = async input => {
    calls.push(input);
    assert.ok(officialDocument(input.gongwen).length > 100);
    return {initialContentReady:true};
  };
  const args = {path:'notice.docx',template:'gongwen',content:'',gongwen:{format:'ordinary',title:'会议安排',markdown:'请按时参加。'}};
  const result = await createWordWithReceipt(args,execute,{}, {ready:()=>assert.fail('unexpected staged edit')});
  assert.equal(result.initialContentReady,true);
  assert.equal(calls.length,1);
  assert.equal('content' in calls[0],false);
  await assert.rejects(createWordWithReceipt({...args,content:'重复输入'},execute), /gongwen.markdown/);
  assert.equal(calls.length,1);
});

test('personal host skills include the Word and Excel rules only in the relevant entries', async t => {
  const root = await fs.mkdtemp(path.join(tmpdir(),'personal-skills-'));
  t.after(()=>fs.rm(root,{recursive:true,force:true}));
  const script = path.join(root,'build-imports.py');
  await fs.copyFile(fileURLToPath(new URL('../../../adapters/native/personal/build-imports.py',import.meta.url)),script);
  await writePersonalSkills(root);
  execFileSync('python3',['-IB','-c',`
import runpy,sys
from pathlib import Path
skill=runpy.run_path(sys.argv[1])['skill']
for host in ['kimi','qwen','doubao']:
    parent=Path(sys.argv[1]).parent / host
    skill(parent,host,'.officesdk/versions/test','1.0.10')
    for file in parent.glob('skills/*/SKILL.md'):
        body=file.read_text(encoding='utf-8')
        name=file.parent.name
        assert ('Word 原件续改与结构检查' in body)==(name in ('officesdk','officesdk-word'))
        assert ('Excel 原件续改与公式核对' in body)==(name in ('officesdk','officesdk-excel'))
        assert 'office_workflow' not in body and 'sbp-side' not in body
`,script]);
});
