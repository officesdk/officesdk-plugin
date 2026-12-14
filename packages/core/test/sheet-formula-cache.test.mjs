import assert from 'node:assert/strict';
import test from 'node:test';
import {withFormulaCache} from '../src/browser/sheet-formula-cache.mjs';

class Delta {
  constructor(operations) { this.operations=operations; }
  toJSON() { return structuredClone(this.operations); }
}
function delta(cells) {
  return new Delta([{data:{table:{cols:[{data:{delta:cells.map(attributes=>({attributes}))}}]}}}]);
}
function attributes(update) {
  return update.toJSON()[0].data.table.cols[0].data.delta.map(cell=>cell.attributes);
}
test('formula cache preserves zero, false, empty text, and Excel error values',()=>{
  const update=delta([{ev:0},{ev:false},{ev:''},{et:'error',ev:{_calcError:'#DIV/0!'}},{et:'error',ev:'{"_calcError":"#N/A"}'}]);
  const result=attributes(withFormulaCache(update));
  assert.deepEqual(result.map(a=>a.cellValue),[0,false,'','#DIV/0!','#N/A']);
  assert.ok(attributes(update).every(a=>!Object.hasOwn(a,'cellValue')));
});
test('explicit cell values and formula invalidations keep their precedence',()=>{
  for(const attrs of [{ev:30,cellValue:0},{ev:30,cellValue:null},{ev:5,formula:null},{ev:null},{ev:{unsupported:true}},{ev:'bad',et:'error'}]){
    const update=delta([attrs]);
    assert.equal(withFormulaCache(update),update);
  }
  assert.equal(withFormulaCache(null),null);
});
test('a calculated blank clears a previous cached number without overriding explicit edits',()=>{
  const reset={ev:null,ef:null,et:null};
  const result=attributes(withFormulaCache(delta([reset,{...reset,cellValue:0},{...reset,formula:null},{ev:null,ef:null}])));
  assert.deepEqual(result.map(a=>a.cellValue),[null,0,undefined,undefined]);
});
