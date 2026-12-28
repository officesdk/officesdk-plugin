// Only installed into the throwaway DSH web profile by the local regression runner.
import fs from 'node:fs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
const T=process.env.DSH_HOME, root=T+'/home/Documents/deepseek-harness/default-workspace';
assert(/\/\.dsh-officesdk-test\/local-staging\/office-workspace-040\/env-[a-zA-Z0-9]+$/.test(T));
export const name='local-acceptance',inject=['tools','shimoPreview','sessions'];
export function apply(ctx){
  const svc=ctx.shimoPreview;
  const log=(...data)=>fs.appendFileSync(T+'/probe-results',data.join(' ')+'\n');
  ctx.effect(()=>{
    let busy=false;
    log('started');
    const timer=setInterval(async()=>{
      if (busy||!fs.existsSync(T+'/probe-input'))return;
      busy=true;
      try{
        const run=fs.readFileSync(T+'/probe-input','utf8').trim();fs.renameSync(T+'/probe-input',T+'/probe-processed');
        assert.match(run,/^[a-z0-9-]+$/);
        const view=[...svc.kitDocs.views.values()].find(v=>v.path.endsWith('测试计划.docx'));
        const sid=view?.scope.sessionId;
        assert.equal(view?.scope.workspaceRoot,root,'workspace');
        const session=ctx.sessions.get(sid);
        assert(session && sid && view.scope.roots);
        const agent={session};
        const names=['document','spreadsheet','presentation'].flatMap(p=>['create','read','edit','save'].map(t=>p+'_'+t)).concat('office_workspace');
        for(const n of names)assert(ctx.tools.get(n),n);
        log('PASS registry',names.length,'DSH 0.4 local session');
        const signal=AbortSignal.timeout(205000);
        let seq=0;
        async function call(name,args){
          const entry=ctx.tools.get(name);
          const exec={agent,signal,callId:'local-test-'+run+'-'+ ++seq};
          log('begin',name,args.action||args.path);
          const ret=await entry.execute(JSON.parse(JSON.stringify(args)),exec);
          log('result',args.action||name,ret?.error??ret?.status??'ok');
          return ret;
        }
        const file=n=>run+'/'+n;
        const digest=n=>createHash('sha256').update(fs.readFileSync(root+'/'+file(n))).digest('hex');
        const save=(n,r)=>fs.writeFileSync(T+'/e2e/'+run+'/'+n+'.json',JSON.stringify(r,null,2));
        const w=(action,params={})=>call('office_workspace',{action,...params});
        const original=digest('Sales.xlsx');
        const word=await call('document_create',{path:file('Recap.docx'),template:'blank'});
        assert(word.created);
        const minutes=file('Live.docx');
        const initial=await call('document_create',{path:minutes,template:'blank'});
        const before=digest('Live.docx');
        const changed=await call('document_edit',{path:minutes,summary:'模拟用户未保存的最新纪要',readToken:initial.document.readToken,
          operations:[{op:'setText',paragraph:0,text:'Renew the pilot in June.'}]});
        assert.equal(changed.applied,1);
        const files=[{path:file('Sales.xlsx'),role:'source',area:{sheet:'Sales',range:'B2:B3'}},
          {path:minutes,role:'source'},{path:file('Review.pptx'),role:'target'},{path:file('Recap.docx'),role:'target'}];
        await assert.rejects(w('select',{files:[files[0],{...files[0],path:root+'/'+files[0].path,role:'target'}]}),/DUPLICATE_FILE/);
        const selected=await w('select',{files});
        save('manifest',selected);
        const [s,m,p,d]=selected.files;
        assert.equal(m.unsaved,true);
        const req=(action,params={})=>w(action,{workspaceId:selected.workspaceId,...params});
        const search=async f=>(await req('search',{fileId:f.fileId})).hits;
        const [a,b]=await search(s), [note]=await search(m), deck=await search(p), [blank]=await search(d);
        assert.equal(note.text,'Renew the pilot in June.');
        assert.equal(a.number,1250.25);assert.equal(b.number,749.75);
        const total={key:'sales',method:'sum',areaFileId:s.fileId};
        const facts=[total,{key:'next',method:'value',refs:[note.ref]}];
        const conflict=await req('calculate',{facts:[{key:'conflict',method:'value',refs:[a.ref,b.ref]}]});
        assert.equal(conflict.conflicts.length,2);
        await assert.rejects(call('document_save',{path:minutes}),/WORKSPACE_PROTECTED/);
        await assert.rejects(call('spreadsheet_edit',{path:files[0].path,summary:'must refuse',operations:[{op:'setValues',range:'B2',values:[[999]]}]}),/WORKSPACE_PROTECTED/);
        const targets=[
          {fileId:p.fileId,edits:[{at:deck.find(r=>r.text==='Pending').ref,text:'Revenue: {{sales}} USD'},
            {at:deck.find(r=>r.text==='Action').ref,text:'{{next}}'}]},
          {fileId:d.fileId,edits:[{at:blank.ref,text:'Sales review — {{sales}} USD'},{at:'append',text:'{{next}}'}]}
        ];
        await assert.rejects(req('plan',{facts,targets:[{...targets[0],fileId:s.fileId}]}),/TARGET_NOT_AUTHORIZED/);
        const plan=await req('plan',{facts,targets});
        assert.equal(plan.facts[0].value,'2000');save('plan',plan);
        log('PASS live Word, Excel source, conflict and read-only protections');
        const report=await req('apply',{confirmed:true,planId:plan.planId});
        save('report',report);assert.equal(report.status,'saved',report.error);
        assert.equal(report.completed.length,2);
        assert.equal(digest('Sales.xlsx'),original);assert.equal(digest('Live.docx'),before);
        assert.equal((await req('status')).report.status,'saved');
        await req('close');
        log('PASS Excel + unsaved Word to PPT and Word; source hashes unchanged');
        // Same basenames but distinct paths, with a third (Excel) target.
        const base=root+'/'+run;
        fs.mkdirSync(base+'/test');
        for (const name of ['Review.pptx','Recap.docx','Sales.xlsx'])
          fs.copyFileSync(base+'/'+name,base+'/test/'+name,fs.constants.COPYFILE_EXCL);
        const other=[files[0],{path:file('test/Review.pptx'),role:'target'},
          {path:file('test/Recap.docx'),role:'target'},{path:file('test/Sales.xlsx'),role:'target',area:{sheet:'Sales',range:'C2'}}];
        const excel=await w('select',{files:other});
        const [source,ppt,doc,sheet]=excel.files;
        assert.notEqual(source.fileId,sheet.fileId);
        const bound=(action,p={})=>w(action,{workspaceId:excel.workspaceId,...p});
        const ref=async (f,query)=>(await bound('search',{fileId:f.fileId,query})).hits[0].ref;
        const excelPlan=await bound('plan',{facts:[total],targets:[
          {fileId:ppt.fileId,edits:[{at:await ref(ppt,'Revenue'),text:'Total: {{sales}} USD'}]},
          {fileId:doc.fileId,edits:[{at:await ref(doc,'Sales review'),text:'Total: {{sales}} USD'}]},
          {fileId:sheet.fileId,edits:[{at:await ref(sheet,'C2'),text:'{{sales}}'}]}
        ]});
        const done=await bound('apply',{planId:excelPlan.planId,confirmed:true});
        save('excel',{excel,excelPlan,done});
        assert.equal(done.completed.length,3,done.error);assert.equal(digest('Sales.xlsx'),original);
        const proof=base+'/excel-only';
        fs.mkdirSync(proof);
        for(const name of ['Review.pptx','Recap.docx','Sales.xlsx'])fs.copyFileSync(base+'/test/'+name,proof+'/'+name,fs.constants.COPYFILE_EXCL);
        await bound('close');
        log('PASS same basenames, Excel to PPT, Word and Excel');
        // Simulate an unsaved draft without using a second model. The user's decline must keep the draft intact.
        const draftPath=file('Draft.docx');
        const draftSeed=await call('document_create',{path:draftPath,template:'blank'});
        const draftHash=digest('Draft.docx');
        await call('document_edit',{path:draftPath,summary:'已有草稿',readToken:draftSeed.document.readToken,
          operations:[{op:'setText',paragraph:0,text:'User draft'}]});
        const more=await w('select',{files:[files[0],other[1],{path:draftPath,role:'target'}]});
        const work=(action,p={})=>w(action,{workspaceId:more.workspaceId,...p});
        const last=more.files[2];
        assert(last.unsaved);
        const targetRef=async (f,query)=>(await work('search',{fileId:f.fileId,query})).hits[0].ref;
        const partial=await work('plan',{facts:[total],targets:[
          {fileId:ppt.fileId,edits:[{at:await targetRef(ppt,'Total'),text:'Net sales: {{sales}} USD'}]},
          {fileId:last.fileId,edits:[{at:await targetRef(last,'User draft'),text:'Decline: {{sales}} USD'}]}
        ]});
        log('DECLINE_NEXT');
        const failed=await work('apply',{confirmed:true,planId:partial.planId});
        save('failure',failed);assert.equal(failed.status,'stopped');assert.match(failed.error,/USER_DECLINED/);
        assert.deepEqual(failed.completed,[ppt.fileId]);assert.deepEqual(failed.unfinished,[last.fileId]);
        assert.equal(digest('Draft.docx'),draftHash);
        assert.equal(failed.targets[1].original.sha256,draftHash);assert.ok(failed.targets[1].draft.path);
        await work('close');
        log('PASS user declined second file, recovery and partial report');
        // Replace only the dedicated synthetic copy with another valid document.
        const stale=await w('select',{files:[files[0],other[2]]});
        const check=(action,p={})=>w(action,{workspaceId:stale.workspaceId,...p});
        const hit=(await check('search',{fileId:doc.fileId,query:'Total'})).hits[0];
        const old=await check('plan',{facts:[total],targets:[{fileId:doc.fileId,edits:[{at:hit.ref,text:'Old: {{sales}}'}]}]});
        fs.copyFileSync(base+'/Minutes.docx',base+'/test/Recap.docx');
        const stopped=await check('apply',{planId:old.planId,confirmed:true});
        save('stale',stopped);assert.equal(stopped.status,'stopped');assert.equal(stopped.completed.length,0);
        assert.equal(digest('test/Recap.docx'),digest('Minutes.docx'));assert.equal(digest('Live.docx'),before);
        await check('close');log('PASS external change blocked',stopped.error);
        log('FINISHED');
      }catch(e){log('FAILED',e.name,e.code,String(e.message).slice(0,220),e.stack?.split('\n')[1]?.slice(0,154));}finally{busy=false;}
    },200);
    return ()=>clearInterval(timer);
  });
}
