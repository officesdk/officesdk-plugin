import nodePath from 'node:path';
import {createHash,randomUUID} from 'node:crypto';
import {access,constants,lstat,mkdtemp,open,readFile,writeFile} from 'node:fs/promises';
import {docxReadToken} from './docx.mjs';
import {inspectRecords,resolveFacts,prepareEdits,verifyEdits} from './workspace-facts.mjs';

const hash=value=>createHash('sha256').update(value).digest('hex');
const fingerprint=value=>hash(JSON.stringify(value));
const identity=file=>'f'+hash(file).slice(0,20);
const bad=(code,file)=>Error(code+' '+file.name+' ['+file.fileId+']');
const summary=f=>({
  fileId:f.fileId,viewId:f.viewId,path:f.path,name:f.name,suite:f.suite,role:f.role,
  permissions:{read:true,write:f.writable},version:f.version,diskHash:f.diskHash,contentHash:f.contentHash,
  unsaved:f.unsaved,revision:f.revision,readToken:f.readToken,clipped:f.clipped,records:f.records.length,
  sheets:f.data.sheets?.map(s=>({name:s.name,range:s.cells?.range,used:s.cells?.used})),
  area:f.area,slideSize:f.data.slideSize
});
const sameVersion=(a,b)=>a.version===b.version && a.inode===b.inode && a.diskHash===b.diskHash && a.contentHash===b.contentHash &&
  a.revision===b.revision && a.accepted===b.accepted && a.sequence===b.sequence && a.unsaved===b.unsaved;

async function disk(engine,file) {
  if (await engine.checked(file.path)!==file.path) throw bad('PATH_CHANGED',file);
  const h=await open(file.path,constants.O_RDONLY|(constants.O_NOFOLLOW||0));
  try {
    const info=await h.stat();
    if (!info.isFile() || info.nlink!==1 || info.size>64*1024*1024) throw bad('UNSAFE_OR_OVERSIZED_FILE',file);
    const bytes=await h.readFile();
    const after=await h.stat();
    if (bytes.length!==info.size || info.ctimeMs!==after.ctimeMs || info.size!==after.size)
      throw bad('DISK_CHANGED',file);
    return {bytes,diskHash:hash(bytes),inode:info.dev+':'+info.ino};
  } finally {await h.close()}
}

async function canWrite(file,s) {
  if (file.role!=='target') return;
  const view=s.docs.view(s.id,s.peer);
  if (!s.writable || !view.writer || view.stale || view.fault || view.unknown ||
      !((await lstat(file.path)).mode & 0o222)) throw bad('TARGET_NOT_WRITABLE',file);
  try {
    await access(file.path,constants.W_OK);
    await access(nodePath.dirname(file.path),constants.W_OK);
  } catch {throw bad('TARGET_NOT_WRITABLE',file)}
}

export function officeWorkspace(engine,owner,originalIdentity) {
  const tasks=new Map();
  const owned=(id,thread)=>{
    if (!thread || owner(id)!==thread) throw Error('VIEW_NOT_IN_THIS_CHAT');
    return engine.get(id);
  };
  function unique(s) {
    if (s.hostFile) throw Error('LOCAL_PROJECT_VIEW_REQUIRED');
    if (engine.views().some(v=>v!==s && originalIdentity(v)===s.file)) throw Error('DUPLICATE_OPEN_PATH '+s.name);
  }
  async function capture(file,task,signal) {
    signal?.throwIfAborted();
    const s=owned(file.viewId,task.thread);
    unique(s);
    if (s.workspace!==task || s.file!==file.path) throw bad('VIEW_CHANGED',file);
    await engine.authorize?.(s,file,signal);
    await canWrite(file,s);
    const {data,revision}=await engine.command(s.id,'read',{workspace:true,area:file.area},signal);
    if (!data || !Number.isInteger(revision)) throw bad('WORKSPACE_EDITOR_REQUIRED',file);
    await s.docs.whenIdle(s.id);
    const {diskHash,inode}=await disk(engine,file);
    const {version}=await s.docs.checkDisk(s.id,s.peer,signal).catch(()=>{throw bad('DISK_CHANGED',file)});
    const view=s.docs.view(s.id,s.peer);
    if (view.fault || view.unknown || view.diskChanged || view.stale || view.writing) throw bad('VIEW_CHANGED',file);
    const {records,clipped}=inspectRecords(file.suite,data);
    if (file.area && !data.sheets.some(s=>s.name===file.area.sheet && s.cells?.range))
      throw bad('INVALID_WORKSPACE_RANGE',file);
    const contentHash=fingerprint([records,data.tables,data.sheets?.map(s=>s.name),data.slideSize]);
    for (const r of records) r.ref='r'+fingerprint([file.fileId,contentHash,r.location]).slice(0,24);
    return {...file,data,revision,contentHash,diskHash,inode,version,accepted:view.accepted,sequence:view.nextSeq,
      unsaved:Boolean(view.unsaved),readToken:file.suite==='document'?docxReadToken(data):undefined,records,clipped};
  }
  async function unchanged(file,task,signal) {
    const now=await capture(file,task,signal);
    if (!sameVersion(file,now)) throw bad(file.role==='source'?'SOURCE_CHANGED':'TARGET_CHANGED',file);
    return now;
  }
  function release(task) {
    for (const s of engine.views()) if(s.workspace===task) {
      if (task.files.some(f=>f.viewId===s.id && f.role==='source') && s.docs.views.get(s.id)?.unsaved)
        s.workspaceSourceDraft=true;
      engine.release?.(s);
      delete s.workspace;
    }
    tasks.delete(task.thread);
  }
  async function select(task,items,signal) {
    if (!Array.isArray(items) || items.length>12 || items.some(f=>!['source','target'].includes(f?.role)) ||
        !items.some(f=>f.role==='source')) throw Error('EXPLICIT_SOURCES_REQUIRED');
    return attach(task,items,signal);
  }
  async function attach(task,items,signal) {
    const first=task.files.length;
    const ids=new Set(task.files.map(f=>f.path));
    for (const {viewId,role,area} of items) {
      const s=owned(viewId,task.thread);
      unique(s);
      if (area && s.suite!=='sheet') throw Error('EXCEL_AREA_REQUIRED');
      if (s.workspace || ids.has(s.file)) throw Error('DUPLICATE_OR_BUSY_VIEW '+s.name);
      ids.add(s.file);
      engine.reserve?.(s);
      s.workspace=task;
      task.files.push({fileId:identity(s.file),viewId,role,area,name:s.name,suite:s.suite,path:s.file,writable:role==='target'});
    }
    const inodes=new Set(task.files.slice(0,first).map(f=>f.inode));
    for (let i=first;i<task.files.length;i++) {
      const file=task.files[i];
      const entry=await capture(file,task,signal);
      if (inodes.has(entry.inode)) throw bad('DUPLICATE_FILE',entry);
      inodes.add(entry.inode);
      task.files[i]=entry;
    }
    return {workspaceId:task.id,files:task.files.map(summary)};
  }
  function search(task,{fileId,query='',offset=0,limit=20}) {
    if (!Number.isSafeInteger(limit) || limit<1 || limit>50 || !Number.isSafeInteger(offset) ||
        offset<0 || typeof query!=='string' || query.length>512) throw Error('INVALID_SEARCH');
    const files=task.files.filter(f=>!fileId || f.fileId===fileId);
    if (!files.length) throw Error('FILE_NOT_SELECTED');
    const hits=[];
    let total=0;
    for (const f of files) for (const r of f.records) {
      if (query && ![r.label,r.text,r.formula].some(t=>t?.toLowerCase().includes(query.toLowerCase()))) continue;
      if (total++<offset || hits.length>=limit) continue;
      hits.push({...r,fileId:f.fileId,contentHash:f.contentHash,text:r.text?.slice(0,2000),
        truncated:(r.text?.length??0)>2000});
    }
    return {hits,total,clipped:files.filter(f=>f.clipped).map(f=>f.fileId)};
  }
  async function plan(task,args,signal,derived) {
    task.plan=undefined;
    if (!args.facts?.length || (args.action==='plan' && !args.targets?.length)) throw Error('FACTS_AND_TARGETS_REQUIRED');
    if (args.facts.length>100 || args.facts.some(f=>!/^[A-Za-z][A-Za-z0-9_-]{0,63}$/.test(f?.key ?? '')) ||
        (args.action==='plan' && (args.targets.length>12 || args.targets.some(t=>!t.edits?.length || t.edits.length>100 ||
          t.edits.some(e=>typeof e.text!=='string' || e.text.length>4000))))) throw Error('INVALID_PLAN');
    for (const file of task.files) await unchanged(file,task,signal);
    // Only a host-side compiler can pass derived values. JSON tool arguments
    // cannot supply this Map. Reconfirm every cited source against this snapshot.
    const facts=derived??resolveFacts(task.files,args.facts);
    if(derived){
      // A previous output selected as the new authority becomes read-only for this plan.
      const destinations=new Set(args.targets.map(t=>t.fileId));
      for(const f of task.files)if(f.role==='target' && !destinations.has(f.fileId)){
        f.role='source';f.writable=false;
      }
      const refs=new Set(task.files.filter(f=>f.role==='source').flatMap(f=>f.records.map(r=>r.ref)));
      if(!(derived instanceof Map) || derived.size!==args.facts.length || args.action!=='plan')throw Error('INVALID_LINK_FACTS');
      for(const {key} of args.facts){
        const fact=derived.get(key);
        // A user-confirmed uncertainty marker is a fixed annotation on the
        // original item. Never cite an unrelated cell as proof for it.
        if(fact?.method==='mark'){
          if(fact.value!=='原判断待核实。' || fact.inputs.length ||
            !args.targets.some(t=>t.edits.some(e=>e.at===fact.at && e.text==='{{'+key+'}}')))
            throw Error('INVALID_LINK_MARK');
          continue;
        }
        if(!fact || typeof fact.value!=='string' || !fact.value.trim() || fact.value.length>2000 ||
          !fact.inputs?.length || fact.inputs.some(i=>!refs.has(i.ref)))throw Error('INVALID_LINK_EVIDENCE');
      }
    }
    if (args.action==='calculate') return {facts:[...facts.values()]};
    const ids=new Set();
    const targets=args.targets.map(({fileId,edits})=>{
      if (ids.has(fileId)) throw Error('DUPLICATE_TARGET');
      ids.add(fileId);
      return prepareEdits(task.files.find(f=>f.fileId===fileId),edits,facts);
    });
    const planId=randomUUID();
    task.plan={planId,targets};
    return {planId,facts:[...facts.values()],targets:targets.map(({file,preview})=>({
      fileId:file.fileId,path:file.path,unsaved:file.unsaved,edits:preview
    }))};
  }

  async function backup(file,s,report,signal) {
    const {bytes,diskHash}=await disk(engine,file);
    if (file.diskHash!==diskHash) throw bad('DISK_CHANGED',file);
    const privateRoot=await engine.recoveryRoot?.(file);
    const folder=await mkdtemp(nodePath.join(privateRoot??nodePath.dirname(file.path),
      privateRoot?'sync-':'.officesdk-recovery-'));
    // The Kit's private scratch directory disappears on shutdown. Keep recovery outside it.
    async function store(name,bytes) {
      const dest=nodePath.join(folder,privateRoot?name+'.bak':name);
      await writeFile(dest,bytes,{flag:'wx',mode:0o600,flush:true});
      const sha256=hash(bytes);
      if (hash(await readFile(dest))!==sha256) throw bad('BACKUP_FAILED',file);
      return {path:dest,sha256};
    }
    report.original=await store('original'+nodePath.extname(file.name),bytes);
    if (file.unsaved) {
      const exported=await s.docs.export(s.id,s.peer,{target:'download',signal});
      report.draft=await store('draft'+nodePath.extname(file.name),await readFile(exported.file));
    }
  }
  async function apply(task,args,signal) {
    const p=task.plan;
    if (!p || p.planId!==args.planId || args.confirmed!==true) throw Error('VALID_CONFIRMED_PLAN_REQUIRED');
    task.plan=undefined;
    const report=task.report={status:'running',targets:p.targets.map(({file})=>({
      fileId:file.fileId,path:file.path,status:'pending'
    }))};
    const sources=task.files.filter(f=>f.role==='source');
    const committed=[];
    const checkpoint=()=>engine.checkpoint?.(task,report);
    let current;
    try {
      // Reserve all backups before editing any destination. A full disk on file two must not
      // leave file one updated. On interruption a private journal identifies only verified writes.
      for (const f of task.files) await unchanged(f,task,signal);
      for(const [i,{file}] of p.targets.entries()){
        signal?.throwIfAborted();
        await backup(file,owned(file.viewId,task.thread),report.targets[i],signal);
      }
      await checkpoint();
      for (const [i,{file,ops}] of p.targets.entries()) {
        current=report.targets[i];
        const s=owned(file.viewId,task.thread);
        for (const f of [...sources,...committed]) await unchanged(f,task,signal);
        await unchanged(file,task,signal);
        current.status='editing';
        await checkpoint();
        signal?.throwIfAborted();
        s.workspaceDraft=true;
        await engine.command(s.id,'edit',{ops,readToken:file.readToken,guard:{revision:file.revision}},signal,task);
        const edited=await capture(file,task,signal);
        if (edited.diskHash!==file.diskHash || edited.version!==file.version) throw bad('DISK_CHANGED',file);
        verifyEdits(file,edited,ops);
        for (const f of [...sources,...committed]) await unchanged(f,task,signal);
        await unchanged(edited,task,signal);
        const permit=randomUUID();
        current.status='saving';
        await checkpoint();
        s.workspaceSave={permit,accepted:edited.accepted,sequence:edited.sequence,check:async()=>{
          signal?.throwIfAborted();
          if ((await disk(engine,file)).diskHash!==file.diskHash) throw bad('DISK_CHANGED',file);
          await engine.authorize?.(s,file,signal);
          await canWrite(file,s);
          for (const src of [...sources,...committed]) {
            const session=owned(src.viewId,task.thread);
            await engine.authorize?.(session,src,signal);
            const live=session.docs.view(src.viewId,session.peer);
            if (live.nextSeq!==src.sequence || live.accepted!==src.accepted || live.unsaved!==src.unsaved ||
                live.diskChanged || live.stale || live.unknown || live.fault || live.writing)
              throw bad(src.role==='source'?'SOURCE_CHANGED':'TARGET_CHANGED',src);
            await session.docs.checkDisk(src.viewId,session.peer,signal);
            const diskNow=await disk(engine,src);
            if (diskNow.diskHash!==src.diskHash || diskNow.inode!==src.inode)throw bad('DISK_CHANGED',src);
          }
        }};
        let receipt;
        try {
          receipt=await engine.command(s.id,'save',{guard:{revision:edited.revision,permit}},signal,task);
        } finally {delete s.workspaceSave}
        if (receipt?.saved!==file.path) throw bad('NO_SAVE_RECEIPT',file);
        current.status='saved-unverified';
        const saved=await capture(file,task,signal);
        if (saved.unsaved || saved.accepted!==edited.accepted || saved.sequence!==edited.sequence ||
            (receipt.version!==undefined && receipt.version!==saved.version)) throw bad('NEW_UNSAVED_EDITS',file);
        verifyEdits(file,saved,ops);
        if (saved.diskHash===file.diskHash && saved.contentHash!==file.contentHash) throw bad('DISK_NOT_UPDATED',file);
        delete s.workspaceDraft;
        Object.assign(current,{status:'saved',version:saved.version,diskHash:saved.diskHash,contentHash:saved.contentHash});
        committed.push(saved);
        await checkpoint();
        current=undefined;
      }
      for(const f of [...sources,...committed])await unchanged(f,task,signal);
      report.status='saved';
      await checkpoint();
    } catch (e) {
      report.status='stopped';
      report.error=e.message;
      if (current) {
        current.error=e.message;
        current.failedAt=current.status;
        if (!['saved','saved-unverified'].includes(current.status)) current.status=current.status==='saving'?'save-uncertain':'not-saved';
      }
      try{await checkpoint();}catch{report.recoveryUnavailable=true;}
    }
    report.completed=report.targets.filter(t=>t.status==='saved').map(t=>t.fileId);
    report.unfinished=report.targets.filter(t=>t.status!=='saved').map(t=>t.fileId);
    return report;
  }

  async function execute(args,thread,signal,derived) {
    if (!thread) throw Error('CHAT_ID_REQUIRED');
    let task=tasks.get(thread);
    if (args.action==='list') return {workspaceId:task?.id,views:engine.views().filter(s=>owner(s.id)===thread && !s.hostFile)
      .map(s=>({path:s.file,name:s.name,viewId:s.id,suite:s.suite,ready:s.ready}))};
    if (task?.busy) throw Error('WORKSPACE_BUSY');
    if (args.action==='select') {
      if (task) throw Error('CLOSE_PREVIOUS_WORKSPACE_FIRST');
      task={id:randomUUID(),thread,files:[],busy:true};
      tasks.set(thread,task);
      try {return await select(task,args.files,signal)}
      catch(e){release(task);throw e}
      finally {task.busy=false}
    }
    if (!task || task.id!==args.workspaceId) throw Error('WORKSPACE_NOT_IN_THIS_CHAT');
    task.busy=true;
    try {
      if (args.action==='close') {
        release(task);
        return {closed:true,report:task.report};
      }
      if (args.action==='status') return {workspaceId:task.id,files:task.files.map(summary),report:task.report};
      if (task.report) throw Error('TASK_FINISHED_RESELECT_LIVE_VIEWS');
      if (args.action==='search') {
        for (const f of task.files) if (!args.fileId || args.fileId===f.fileId) await unchanged(f,task,signal);
        return search(task,args);
      }
      if (['calculate','plan'].includes(args.action)) return await plan(task,args,signal,derived);
      if (args.action==='apply') return await apply(task,args,signal);
      throw Error('UNKNOWN_ACTION');
    } finally {task.busy=false}
  }
  // Internal host hook only. Preserve the original snapshots while pinning a newly created blank.
  execute.attachTarget=async(thread,workspaceId,viewId,signal)=>{
    const task=tasks.get(thread);
    if (!task || task.id!==workspaceId || task.busy || task.plan || task.report || task.files.length>=12)
      throw Error('CANNOT_ADD_TARGET');
    task.busy=true;
    try {
      const result=await attach(task,[{role:'target',viewId}],signal);
      task.files.at(-1).createdInBatch=true;
      return result;
    } catch(e) { release(task); throw e }
    finally { task.busy=false }
  };
  execute.current=thread=>tasks.get(thread)?.id;
  return execute;
}
