import {test} from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,writeFile,rm,readdir} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {columnLetters as letters} from '../../../packages/core/src/agent/xlsx.mjs';
import {verifyGeneratedSheet,visibleFormulaCells} from '../../../adapters/native/workbuddy/src/workbook-cache.mjs';
const book = {sheets:[{name:'库存',cells:{range:{row:1,column:25},rows:[[
  {text:'0',formula:'=C2-D2'}, {text:'17',formula:'=B1'}, {text:'普通文本'}, {text:'',formula:'=IF(A3="","",A3)'}
]]}},{name:'空页'}]};
test('WorkBuddy preview uses sheet offsets and keeps zero, not deliberately blank results',()=>{
  assert.deepEqual(visibleFormulaCells(book,letters),[['库存','Z2'],['库存','AA2']]);
});
test('WorkBuddy does not export a sheet without visible formula results',async()=>{
  await verifyGeneratedSheet({letters,inspect:async()=>({sheets:[]}),snapshot:assert.fail,recalculate:assert.fail});
});
for(const [label,mode] of [['ready',0],['late',1],['missing',5],['invalid snapshot',-1]]){
  test('WorkBuddy first save cleans temporary exports and bounds retries: '+label,async()=>{
    const dir=await mkdtemp(join(tmpdir(),'wb-first-save-'));
    let recalcs=0, snapshots=0, flushes=0;
    try {
      const go=()=>verifyGeneratedSheet({
        letters,inspect:async()=>book,wait:async()=>{},flush:async()=>{flushes++},
        recalculate:async()=>{recalcs++},
        snapshot:async()=>{const file=join(dir,String(++snapshots));await writeFile(file,'probe');return {file}},
        missing:async(file,checks)=>{
          assert.deepEqual(checks,[['库存','Z2'],['库存','AA2']]);
          if(mode<0)throw Error('bad zip');
          return recalcs<mode;
        }
      });
      if(mode>2)await assert.rejects(go,/重试保存/);
      else if(mode<0)await assert.rejects(go,/bad zip/);
      else await go();
      assert.equal(recalcs,Math.min(2,Math.max(0,mode)));
      assert.equal(snapshots,1+recalcs);
      assert.equal(flushes,snapshots);
      assert.deepEqual(await readdir(dir),[]);
    }finally{await rm(dir,{recursive:true,force:true})}
  });
}
test('a hidden sheet must calculate before an initially blank result is accepted',async()=>{
  const fake=cell=>({sheets:[{name:'库存',cells:{range:{row:0,column:0},rows:[[cell]]}}]});
  for(const pending of [true,false]) {
    let retries=0;
    const run=()=>verifyGeneratedSheet({
      letters,inspect:async()=>fake({formula:'=A1-B1',text:'',calculationPending:pending}),
      recalculate:async()=>{retries++},wait:async()=>{},snapshot:assert.fail
    });
    if(pending)await assert.rejects(run,/重试保存/);
    else await run();
    assert.equal(retries,pending?2:1);
  }
});
