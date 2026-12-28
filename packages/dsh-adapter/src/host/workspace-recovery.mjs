import {basename,dirname,extname,join,relative,resolve,sep} from 'node:path';
import {constants} from 'node:fs';
import {lstat,mkdir,open,realpath} from 'node:fs/promises';
import {digest,valid} from './workspace-links.mjs';

const requireState=(ok,reason='RECOVERY_STATE_CHANGED')=>{if(!ok)throw Error(reason)};
const activeStates=new Set(['running','stopped','restoring']);
const uncertain=new Set(['saving','save-uncertain','saved-unverified']);
const hashOk=value=>typeof value==='string' && /^[a-f0-9]{64}$/.test(value);
const ready=row=>row.status==='saved' && !row.created && !row.draft && hashOk(row.after) &&
  row.before!==row.after && row.version!=null;
const stopped=summary=>({status:'stopped',summary});
const portable=p=>p.split(sep).join('/');

// Private, local to this DSH installation. Never let a client or an agent supply a backup path.
export async function recoveryRoot(dataRoot,file){
  let dir=await realpath(dataRoot);
  for(const name of ['office-recovery',digest(file.path)]){
    dir=resolve(dir,name);
    try{await mkdir(dir,{mode:0o700})}catch(error){if(error.code!=='EEXIST')throw error}
    const info=await lstat(dir);
    requireState(info.isDirectory() && await realpath(dir)===dir &&
      (process.platform==='win32' || !(info.mode&0o077)),'PRIVATE_RECOVERY_UNAVAILABLE');
  }
  return dir;
}

async function checkedRead(path,limit=64*1024*1024){
  requireState(await realpath(path)===path);
  const fd=await open(path,constants.O_RDONLY|(constants.O_NOFOLLOW||0));
  try{
    const st=await fd.stat();
    requireState(st.isFile() && st.nlink===1 && st.size>0 && st.size<=limit);
    const data=await fd.readFile();
    const after=await fd.stat();
    requireState(after.ctimeMs===st.ctimeMs && data.length===st.size && after.size===st.size);
    return data;
  }finally{await fd.close();}
}

function cleanTab(service,scope,path){
  const views=[...(service.kitDocs?.views.values()??[])].filter(v=>!v.closed && v.realPath===path);
  const v=views[0];
  if(!v)return;
  requireState(views.length===1 && v.scope.sessionId===scope.sessionId && v.writer &&
    !v.unsaved && !v.stale && !v.unknown && !v.fault && !v.diskChanged && !v.writing && !v.aiActive &&
    !v.closing && !v.workspaceReservation && v.nextSeq===v.accepted,'RECOVERY_VIEW_CHANGED');
  return v;
}

const stateLine=row=>({
  pending:'未写入',editing:'编辑中断，请核对草稿',saving:'保存结果待核对','save-uncertain':'保存结果待核对',
  'saved-unverified':'已收到保存回执，内容待核对','not-saved':'未保存，请核对草稿',saved:'已保存',
  restored:'已恢复',unchanged:'已是原内容',conflict:'文件或权限已变化，未覆盖'
})[row.status]??'请核对';
// Creating the file and saving its contents are separate host operations.
// Even a pending target can already exist as a new blank document.
export function outcomeLine(row,name) {
  if(row.created && row.status==='pending')return '已新建，尚未写入正文，请核对空白文件 · '+name;
  return (row.created?'已新建，':'')+stateLine(row)+' · '+name;
}

function restoredResult(files,pendingViews=[],resumed=false){
  const restored=files.filter(row=>row.status==='restored').map(row=>row.path);
  const kept=files.filter(row=>row.status!=='restored').map(row=>({
    path:row.path,status:row.status,created:!!row.created
  }));
  const partial=kept.length>0;
  return {status:'restored',restored,pendingViews,partial,kept,
    summary:(partial?'仅恢复并核对了以下原件。':'已恢复并核对以下原件。')+'\n'+restored.join('、')+
      (resumed?'\n本次未继续写入。':'')+
      (pendingViews.length?'\n请重新打开尚未刷新的页签 '+pendingViews.join('、')+'。':'')+
      (partial?'\n以下文件没有回退，请核对。\n'+kept.map(row=>outcomeLine(row,row.path)).join('\n'):'')};
}

// Only the last batch for this workspace is eligible for a conversational recovery.
// Checkpoints contain versions and digests, never prompt text, document text or a write grant.
export async function workspaceRecovery(service,atomic,scope,current,signal){
  const root=await realpath(scope.workspaceRoot);
  requireState(root===scope.workspaceRoot);
  const dir=await recoveryRoot(service.dataRoot,{path:'workspace\0'+root});
  const manifest=join(dir,'last-sync.json');
  const key=digest(root);
  const sid=scope.sessionId;
  const validate=entry=>{
    requireState(entry?.schema===1 && entry.key===key && typeof entry.id==='string' &&
      typeof entry.revision==='number' && ['running','stopped','saved','restoring','restored','kept'].includes(entry.state) &&
      Array.isArray(entry.files) && entry.files.length && entry.files.length<=6 &&
      new Set(entry.files.map(row=>row.path)).size===entry.files.length);
    for(const row of entry.files){
      requireState(valid(row.path) && !/[\u0000-\u001f\u007f]/.test(row.path) && /\.(?:docx|pptx)$/i.test(row.path) &&
        portable(relative(root,resolve(root,row.path)))===row.path &&
        /^sync-[A-Za-z0-9_-]{6}$/.test(row.folder) && hashOk(row.before) &&
        (row.status!=='saved' || hashOk(row.after)));
    }
    return entry;
  };
  async function read(){
    try{await lstat(manifest);}catch(e){if(e.code==='ENOENT')return;throw e;}
    return validate(JSON.parse((await checkedRead(manifest,128*1024)).toString('utf8')));
  }
  let last=await read();
  const same=entry=>entry?.id===last?.id && entry?.revision===last?.revision;
  async function commit(entry){
    const next=validate({...entry,revision:(last?.revision??0)+1});
    await atomic.withFileLock(manifest,async()=>{
      requireState(same(await read()),'CONCURRENT_SYNC');
      await atomic.writeFileAtomic(manifest,JSON.stringify(next),{mode:0o600});
      last=next;
    });
  }
  async function live(){
    signal?.throwIfAborted();
    requireState(current() && (await service.scopeOf(sid)).workspaceRoot===root,'SYNC_TURN_EXPIRED');
    requireState(same(await read()),'CONCURRENT_SYNC');
  }
  async function checkpoint(task,report){
    if(!report.targets.every(row=>row.original))return;
    if(last?.id!==task.id){
      await live();
      requireState(!activeStates.has(last?.state),'RECOVERY_PENDING');
    }
    const files=report.targets.map(row=>{
      const f=task.files.find(file=>file.fileId===row.fileId);
      return {path:portable(relative(root,row.path)),folder:basename(dirname(row.original.path)),
        before:row.original.sha256,after:row.diskHash,version:row.version,status:row.status,
        created:!!f?.createdInBatch,draft:!!row.draft};
    });
    const changed=files.some(row=>row.status==='saved'||uncertain.has(row.status));
    const state=report.status==='stopped' && !changed?'kept':report.status;
    await commit({schema:1,key,id:task.id,state,files});
  }

  async function prepare(row){
    await live();
    const path=resolve(root,row.path);
    const folder=await recoveryRoot(service.dataRoot,{path});
    const backup=join(folder,row.folder,'original'+extname(path)+'.bak');
    const data=await checkedRead(backup);
    requireState(digest(data)===row.before);
    const view=cleanTab(service,scope,path),seq=view?.nextSeq;
    const verify=async()=>{
      await live();
      const st=await service.suite.source.stat(scope,row.path,signal);
      requireState(st.absolutePath===path && st.version===row.version &&
        (await service.writer.accessFor(scope,path))==='allowed' &&
        digest(await checkedRead(path))===row.after,'RECOVERY_FILE_CHANGED');
      requireState(cleanTab(service,scope,path)===view && view?.nextSeq===seq);
    };
    await verify();
    const probe=view && await service.agents.request(sid,{kind:'generation-check',path:row.path,
      viewId:view.id,version:row.version},signal);
    await verify();
    return async()=>{
      const written=await service.writer.replace(scope,row.path,data,{
        expectedVersion:row.version,
        beforeWrite:async target=>{requireState(target===path);await verify();}
      },signal);
      requireState(written?.version!=null && written.absolutePath===path && digest(await checkedRead(path))===row.before);
      let visible=true;
      if(view){
        const adopted=await service.agents.request(sid,{kind:'generation-refresh',path:row.path,viewId:view.id,
          version:written.version,editRevision:probe.editRevision,recovery:true},signal).catch(()=>undefined);
        visible=adopted?.version===written.version;
      }
      requireState(digest(await checkedRead(path))===row.before);
      return visible;
    };
  }
  async function resolvePrior(choose,explicit=false){
    if(!last || ['restored','kept'].includes(last.state)){
      if(explicit)return stopped('当前工作区没有可恢复的同步。');
      return;
    }
    if(!explicit && !activeStates.has(last.state))return;
    await live();
    if(last.state==='restoring'){
      // A process can stop after atomic replace but before the journal receipt.
      // Reconcile the original digest only. Never infer ownership of other changes.
      const files=await Promise.all(last.files.map(async row=>{
        if(!ready(row))return row;
        const data=await checkedRead(resolve(root,row.path)).catch(()=>null);
        return data && digest(data)===row.before?{...row,status:'restored'}:row;
      }));
      const done=files.filter(row=>row.status==='restored').map(row=>row.path);
      if(done.length && !files.some(ready)){
        await commit({...last,state:'restored',files});
        return restoredResult(files,[],true);
      }
      if(done.length)await commit({...last,files});
    }
    const candidates=last.files.filter(ready);
    const names=candidates.map(f=>f.path).join('、');
    const details=last.files.map(row=>outcomeLine(row,row.path)).join('\n');
    const heading=last.state==='saved'?'上次同步已完成。':'有一次同步未完成。';
    const question=heading+'\n'+details+(candidates.length?
      '\n只可恢复写入后没有再改过的原件。要恢复 '+names+' 吗？':
      '\n没有可安全自动恢复的原件。请核对未确认的保存结果和草稿。');
    const options=[
      ...(candidates.length?[{label:'恢复到同步前',description:'恢复 '+names+'，保留新建文件和其他人的修改。'}]:[]),
      {label:'保留现状',description:'结束本次处理，不写入任何文件。'},
      {label:'暂不处理',description:'保持恢复记录，不继续同步。'}
    ];
    const index=await choose?.(question,options,'处理上次同步');
    await live();
    if(index===undefined)return {status:'choose',summary:question,options};
    if(index===(candidates.length?1:0)){
      await commit({...last,state:'kept'});
      return stopped('已保留当前文件和草稿，本次未继续同步。'+(explicit?'\n'+details:''));
    }
    if(!candidates.length || index!==0)return stopped('暂未恢复或继续同步，文件保持原状。');
    const plan=[];
    // Prepare the entire recovery before touching the first original.
    for(const row of candidates){
      try{plan.push([row,await prepare(row)]);}
      catch(e){
        signal?.throwIfAborted();
        return stopped('「'+row.path+'」的版本、权限、草稿或备份已变化。本次未恢复任何文件。');
      }
    }
    await commit({...last,state:'restoring'});
    const restored=[],pendingViews=[];
    for(const [row,restore] of plan){
      try{
        if(!await restore())pendingViews.push(row.path);
        await commit({...last,files:last.files.map(f=>f.path===row.path?{...f,status:'restored'}:f)});
        restored.push(row.path);
      }catch(e){
        signal?.throwIfAborted();
        return {...stopped('恢复已停止。'+(restored.length?'已恢复 '+restored.join('、')+'。':'')+
          '请核对「'+row.path+'」的实际保存状态，后续文件没有继续写入。'),restored};
      }
    }
    await commit({...last,state:'restored'});
    return restoredResult(last.files,pendingViews);
  }
  return {checkpoint,resolvePrior,pending:()=>activeStates.has(last?.state)};
}
