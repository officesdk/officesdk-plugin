import test from 'node:test';
import assert from 'node:assert/strict';
import {syncWorkspace,sumInputs} from '../src/host/workspace-sync.mjs';
import {prepareEdits,resolveFacts} from '../../core/src/agent/workspace-facts.mjs';

const req={action:'sync',folder:'采购',workbook:'cost.xlsx',notes:'plan.docx',newDocument:'memo.docx',
  presentation:'draft.pptx',unit:'元',oldTotalText:'旧金额',oldNoteText:'旧安排',slide:2};
function files() {
  const cells=['地区','费用','南',0.2,'北',0.1].map((value,i)=>{
    const address='AB'[i%2]+(1+Math.floor(i/2));
    return {location:{sheet:'成本',address},label:'成本!'+address,ref:'r'+i,text:String(value),
      ...(typeof value==='number'?{number:value}:{})};
  });
  return [
    {sheets:[{name:'成本'}],role:'source',fileId:'a',records:cells},
    {role:'source',fileId:'b',records:[{label:'¶2',text:'明天付款',ref:'paragraph'}]},
    {role:'target',fileId:'c',records:['旧金额','旧安排'].map((text,i)=>({text,location:{page:2,shapeId:i+5},ref:'shape'+i}))},
    {role:'target',fileId:'d',suite:'document',data:{paragraphs:[{text:''}]},records:[{text:'',location:{paragraph:0},ref:'blank'}]}
  ];
}

function fixture() {
  const rows=files(),calls=[];
  const summary=file=>({...file,records:file.records.length});
  const run=async args=>{
    calls.push(args);
    if (args.action==='select') return {workspaceId:'w',files:rows.slice(0,3).map(summary)};
    assert.equal(args.workspaceId,'w');
    if (args.action==='search') return {hits:rows.find(r=>r.fileId===args.fileId).records};
    if (['calculate','plan'].includes(args.action)) {
      const facts=resolveFacts(rows,args.facts);
      if (args.targets) {
        const doc=prepareEdits({...rows[3],writable:true},args.targets[1].edits,facts);
        assert.deepEqual(doc.ops.map(op=>op.text),['0.3 元','明天付款']);
      }
      return {facts:[...facts.values()],planId:'prepared',targets:args.targets};
    }
    if (args.action==='apply') return {status:'stopped',error:'USER_DECLINED',targets:[{status:'saved'},{status:'not-saved'}]};
    assert.equal(args.action,'close');
  };
  const create=async (id,path)=>{
    assert.equal(id,'w');assert.equal(path,'采购/memo.docx');
    calls.push({action:'create'});
    return summary(rows[3]);
  };
  return {rows,calls,sync:overrides=>syncWorkspace({...req,...overrides},run,create)};
}
test('sync uses live refs for both files, preserves source permissions, closes after a declined second target',async()=>{
  const {calls,sync}=fixture();
  const result=await sync();
  assert.deepEqual(calls[0].files,[{path:'采购/cost.xlsx',role:'source'},{path:'采购/plan.docx',role:'source'},
    {path:'采购/draft.pptx',role:'target'}]);
  const plan=calls.find(c=>c.action==='plan');
  assert.deepEqual(plan.targets[0].edits,[{at:'shape0',text:'{{total}} 元'},{at:'shape1',text:'{{note}}'}]);
  assert.equal(calls.at(-2).planId,'prepared');
  assert.equal(calls.at(-1).action,'close');
  assert.equal(result.error,'USER_DECLINED');
  assert.match(result.summary,/只读来源（未写入） 采购\/cost.xlsx · 成本!B2:B3/);
  assert.match(result.summary,/已保存目标 采购\/draft.pptx/);
  assert.match(result.summary,/已新建，未保存，请核对草稿 · 采购\/memo.docx/);
  assert.equal(result.targets[1].created,true);
  assert.equal(result.targets[1].status,'not-saved');
  assert.deepEqual(result.targets[1].output,[]);
  assert.equal(result.targets[0].status,'saved');
  assert.deepEqual(result.sources.map(s=>[s.location,s.value]),[['成本!B2:B3','0.3'],['¶2','明天付款']]);
});
test('sync never uses a guessed value, a conflicting folder or the wrong placeholder',async()=>{
  for (const bad of [{oldTotalText:'{{number}}'},{oldTotalText:'旧安排'},{slide:0},{unit:'3 USD'},
    {newDocument:'其他/memo.docx'},{folder:'../private'},{workbook:'doc.txt'}]){
    const {sync,calls}=fixture();
    await assert.rejects(sync(bad));
    assert.equal(calls.length,0);
  }
  for (const index of [1,2]){
    const {rows,calls,sync}=fixture();
    rows[index].records.push(rows[index].records[0]);
    await assert.rejects(sync(),/SINGLE_NOTE|UNIQUE_PLACEHOLDER/);
    assert.equal(calls.at(-1).action,'close');
    assert(!calls.some(c=>['create','apply'].includes(c.action)));
  }
});
test('sync refuses multiple sheets, formulas, incomplete ranges, totals, mixed numbers and blank rows',()=>{
  const [book]=files(),cells=book.records;
  const set=(index,values)=>cells.map((c,i)=>i===index?{...c,...values}:c);
  assert.throws(()=>sumInputs({...book,clipped:true},cells));
  assert.throws(()=>sumInputs({...book,sheets:[{},{}]},cells));
  for (const rows of [set(0,{number:12}),set(2,{text:'总计'}),set(5,{formula:'=B2'}),set(5,{text:'',number:undefined}),
    set(5,{error:true}),set(3,{text:'20%'}),set(1,{text:''})]) assert.throws(()=>sumInputs(book,rows));
});
