import {withHost} from './host.mjs';
import fs from 'node:fs/promises';
import assert from 'node:assert/strict';
import path from 'node:path';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';

const here=fileURLToPath(new URL('./',import.meta.url));
const root=path.resolve('artifacts');
const dir=await fs.mkdtemp(path.join(root,'workspace-example-'));
console.log('Workspace example:',dir);
const python=process.argv[2] || process.env.OFFICE_EXAMPLE_PYTHON || 'python3';
const fixture=(mode)=>execFileSync(python,[path.join(here,'fixtures.py'),dir,mode],{stdio:'inherit'});
const digest=async name=>createHash('sha256').update(await fs.readFile(path.resolve(dir,name))).digest('hex');
fixture('create');
const sourceHash=await digest('Sales.xlsx'),minutesHash=await digest('Minutes.docx'),pptHash=await digest('Review.pptx');
await withHost(dir,async({client,mount,tool,workspace,failSave})=>{
  const {tools}=await client.listTools();
  for (const name of ['officesdk_open','officesdk_workspace','officesdk_deliver_files'])
    assert(tools.some(t=>t.name===name));
  await assert.rejects(tool('officesdk_open',{path:'../outside.docx',workspace:true}),/工作区以外/);
  const sales=await mount({path:'Sales.xlsx'});
  await assert.rejects(tool('officesdk_open',{path:'./Sales.xlsx',workspace:true}),/USE_SELECTED_WORKSPACE_VIEW/);
  const minutes=await mount({path:'Minutes.docx'});
  const deck=await mount({path:'Review.pptx'});
  const word=await mount({path:'Recap.docx',create:true,template:'blank',intent:'Sales review'});
  const workRoot=(await fs.readdir(dir)).find(f=>f.startsWith('officesdk-codex-'));
  const roots=(await fs.readdir(path.join(dir,workRoot),{recursive:true})).filter(f=>f.endsWith(path.sep+'work'));
  assert.equal(roots.length,1,'one Kit work root per chat');
  console.log('Verified a single Kit for four editors');
  const views=await workspace({action:'list'});
  assert.equal(views.views.length,4);
  const read=v=>tool('officesdk_read',{viewId:v.viewId});
  const update=async(v,text)=>tool('officesdk_edit',{viewId:v.viewId,readToken:(await read(v)).readToken,ops:[{op:'setText',paragraph:0,text}]});
  await update(minutes,'Renew the pilot in June.');
  const files=[sales,minutes,deck,word].map(({viewId},i)=>({viewId,role:i<2?'source':'target'}));
  const selected=await workspace({action:'select',files});
  const {workspaceId}=selected;
  const request=(action,args={})=>workspace({workspaceId,action,...args});
  assert.equal(selected.files[1].unsaved,true);
  const [s,m,p,w]=selected.files;
  await assert.rejects(tool('officesdk_workspace',{action:'status',workspaceId},'different-chat'),/NOT_IN_THIS_CHAT/);
  await assert.rejects(tool('officesdk_save',{viewId:s.viewId}),/PLAN_REQUIRED/);
  await assert.rejects(tool('officesdk_edit',{viewId:s.viewId,ops:[{op:'setValues',sheet:'Sales',range:'B2',values:[[0]]}]}),/PLAN_REQUIRED/);
  const hits=async(file,query='')=>(await request('search',{fileId:file.fileId,query})).hits;
  const cells=await hits(s,'Sales!B');
  const [note]=await hits(m,'June');
  const slide=await hits(p);
  const [paragraph]=await hits(w);
  console.log('Live records',JSON.stringify({cells:cells.map(i=>[i.label,i.number]),note:note?.text,slide:slide.map(i=>i.text),word:paragraph?.text}));
  assert.equal(note.text,'Renew the pilot in June.');
  const revenue={key:'total',method:'sum',refs:cells.filter(i=>i.number!==undefined).map(i=>i.ref)};
  const facts=[revenue,{key:'action',method:'value',refs:[note.ref]}];
  const targets=[
    {fileId:p.fileId,edits:[{at:slide.find(i=>i.text==='Pending').ref,text:'Revenue: {{total}} USD'},
      {at:slide.find(i=>i.text==='Action').ref,text:'{{action}}'}]},
    {fileId:w.fileId,edits:[{at:paragraph.ref,text:'Sales review'+' — {{total}} USD'},
      {at:'append',text:'{{action}}'}]}
  ];
  await assert.rejects(request('plan',{facts:[{...revenue,method:'value'}],targets}),/SOURCE_CONFLICT/);
  await assert.rejects(request('plan',{facts,targets:[{...targets[0],fileId:s.fileId}]}),/TARGET_NOT_AUTHORIZED/);
  const proposal=await request('plan',{facts,targets});
  assert.equal(proposal.facts[0].value,'2000');
  await assert.rejects(request('apply',{planId:proposal.planId,confirmed:false}),/CONFIRMED_PLAN/);
  const report=await request('apply',{planId:proposal.planId,confirmed:true});
  console.log(JSON.stringify(report,null,2));
  await fs.writeFile(path.join(dir,'evidence.json'),JSON.stringify({selected,proposal,report},null,2));
  assert.equal(report.status,'saved');
  assert.equal(await digest('Sales.xlsx'),sourceHash);
  assert.equal(await digest('Minutes.docx'),minutesHash);
  assert.equal(await digest(report.targets[0].original.path),pptHash);
  const paths=report.targets.map(f=>f.path);
  const delivery=await tool('officesdk_deliver_files',{paths});
  assert.deepEqual(delivery.deliveryFiles.map(x=>x.path),paths);
  assert.equal((await request('status')).report.completed.length,2);
  await request('close');
  for (const {page,name} of [word,deck]) await page.screenshot({path:path.join(dir,name+'.png')});
  fixture('verify');
  console.log('Verified saved originals, read-only sources and delivery');
  await fs.mkdir(path.join(dir,'test'));
  await fs.copyFile(paths[0],path.join(dir,'test','Review.pptx'));
  await fs.copyFile(paths[1],path.join(dir,'test','Recap.docx'));
  const second=await mount({path:'test/Review.pptx'});
  const last=await mount({path:'test/Recap.docx'});
  const testFiles=[files[0],{viewId:second.viewId,role:'target'},{viewId:last.viewId,role:'target'}];
  await fs.copyFile(sales.path,path.join(dir,'test','Sales.xlsx'));
  const ledger=await mount({path:'test/Sales.xlsx'});
  const bounded=await workspace({action:'select',files:[
    {...files[0],area:{sheet:'Sales',range:'B2:B3'}},...testFiles.slice(1),
    {viewId:ledger.viewId,role:'target',area:{sheet:'Sales',range:'C2'}}
  ]});
  const bound=(action,args={})=>workspace({workspaceId:bounded.workspaceId,action,...args});
  const [source,presentation,document,sheet]=bounded.files;
  const sum={key:'sum',method:'sum',areaFileId:source.fileId};
  const computed=await bound('calculate',{facts:[sum]});
  assert.equal(computed.facts[0].value,'2000');
  assert.equal(computed.facts[0].inputs[0].count,2);
  const destination=async(file,query)=>(await bound('search',{fileId:file.fileId,query})).hits[0].ref;
  const batch=await bound('plan',{facts:[sum],targets:[
    {fileId:presentation.fileId,edits:[{at:await destination(presentation,'Revenue:'),text:'Total: {{sum}} USD'}]},
    {fileId:document.fileId,edits:[{at:await destination(document,'Sales review'),text:'Total: {{sum}} USD'}]},
    {fileId:sheet.fileId,edits:[{at:await destination(sheet,'Sales!C2'),text:'{{sum}}'}]}
  ]});
  const saved=await bound('apply',{planId:batch.planId,confirmed:true});
  await fs.writeFile(path.join(dir,'excel-only.json'),JSON.stringify({bounded,batch,saved},null,2));
  assert.equal(saved.status,'saved',saved.error);
  await bound('close');
  fixture('verify-excel');
  console.log('Verified Excel-only to Word, PPT and another workbook with an explicit range');
  await update(last,'User draft');
  const next=await workspace({action:'select',files:[...testFiles,files[2]]});
  const [excel,output,dirty,other]=next.files;
  assert.notEqual(other.fileId,output.fileId);
  assert.equal(other.fileId,p.fileId);
  assert.equal(excel.fileId,s.fileId);
  assert.equal(dirty.unsaved,true);
  const again=(action,args={})=>workspace({workspaceId:next.workspaceId,action,...args});
  const at=async(f,query)=>(await again('search',{fileId:f.fileId,query})).hits[0].ref;
  const onlyExcel=await again('plan',{facts:[revenue],targets:[
    {fileId:output.fileId,edits:[{at:await at(output,'Total:'),text:'Net sales: {{total}} USD'}]},
    {fileId:dirty.fileId,edits:[{at:await at(dirty,'User draft'),text:'Net sales: {{total}} USD'}]}
  ]});
  failSave(last.viewId);
  const failed=await again('apply',{confirmed:true,planId:onlyExcel.planId});
  console.log('Failure report',failed.status,failed.error,failed.completed.length,failed.unfinished.length);
  await fs.writeFile(path.join(dir,'failure.json'),JSON.stringify(failed,null,2));
  assert.deepEqual(failed.completed,[output.fileId]);
  assert.deepEqual(failed.unfinished,[dirty.fileId]);
  assert.match(failed.error,/SIMULATED_SAVE_FAILURE/);
  assert.equal(await digest('Review.pptx'),report.targets[0].diskHash);
  assert.equal(await digest('test/Recap.docx'),saved.targets[1].diskHash);
  assert.equal(await digest(failed.targets[1].original.path),saved.targets[1].diskHash);
  assert.equal(await digest(failed.targets[1].draft.path),failed.targets[1].draft.sha256);
  await assert.rejects(tool('officesdk_deliver_files',{paths:[last.path]}),/UNVERIFIED/);
  await again('close');
  fixture('verify-failure');
  const stale=await workspace({action:'select',files:testFiles.slice(0,2)});
  const check=(action,args={})=>workspace({workspaceId:stale.workspaceId,action,...args});
  const [dest]=(await check('search',{fileId:stale.files[1].fileId,query:'Net sales:'})).hits;
  const edit=await check('plan',{facts:[revenue],targets:[{fileId:dest.fileId,edits:[{at:dest.ref,text:'Stale {{total}}'}]}]});
  const previous=await digest(second.path);
  await fs.utimes(second.path,new Date(),new Date(Date.now()-30000));
  const stopped=await check('apply',{planId:edit.planId,confirmed:true});
  assert.match(stopped.error,/DISK_CHANGED/);
  assert.equal(await digest(second.path),previous);
  await check('close');
  await fs.writeFile(path.join(dir,'stale.json'),JSON.stringify(stopped,null,2));
  console.log('Verified disk version drift stops the plan');
  console.log('Verified separate same-name paths and recovery of original and live draft');
});
