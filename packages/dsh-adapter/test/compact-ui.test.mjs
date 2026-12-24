import {test} from 'node:test';
import assert from 'node:assert/strict';
import {compactLabels,graphiteIcon,saveNumberedCopy} from '../src/client/compact-ui.mjs';

test('Numbered copies keep the file format and never overwrite concurrent exports',async()=>{
  const attempts=[];
  const result=await saveNumberedCopy('报告.v1','.docx',async(name,overwrite)=>{
    attempts.push([name,overwrite]);
    if(attempts.length===1)throw Object.assign(new Error('exists'),{code:'officesdk/exists'});
    return {path:name};
  });
  assert.deepEqual(attempts,[['报告.v1 (2).docx',false],['报告.v1 (3).docx',false]]);
  assert.equal(result.path,attempts[1][0]);
});

test('Numbering stops immediately on errors other than name collisions',async()=>{
  let tries=0;
  const error=Object.assign(new Error('busy'),{code:'officesdk/target-busy'});
  await assert.rejects(saveNumberedCopy('预算','.xlsx',async()=>{tries++;throw error;}),e=>e===error);
  assert.equal(tries,1);
});

test('DSH graphite artwork and bilingual labels stay local to the previewed components',()=>{
  const svg=atob(graphiteIcon.split(',')[1]);
  assert.match(svg,/fill="#41464B"/);
  assert.doesNotMatch(svg,/fill="#000"/);
  assert.equal(compactLabels(()=> 'en').both,'Keep both');
  assert.equal(compactLabels(()=> 'zh').both,'同时存在');
});
