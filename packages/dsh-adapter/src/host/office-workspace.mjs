import {basename,dirname,resolve,relative,sep,isAbsolute} from 'node:path';
import {realpath} from 'node:fs/promises';
import {officeWorkspace} from '../../../core/src/agent/office-workspace.mjs';
import {syncDirection} from './workspace-direction.mjs';
import {syncInsights} from './workspace-insights.mjs';
import {workspaceLinks,resolveNames} from './workspace-links.mjs';
import {syncInputs,syncWorkspace} from './workspace-sync.mjs';
import {parseRange} from '../../../core/src/agent/xlsx.mjs';

const supported = file => /\.(docx|xlsx|pptx)$/i.test(file);
const inside = (root,file) => {
  const rel=relative(root,file);
  return rel && rel!=='..' && !rel.startsWith('..'+sep) && !isAbsolute(rel);
};

import {recoveryRoot,workspaceRecovery} from './workspace-recovery.mjs';
export {recoveryRoot};

// A manifest is local to one DSH service. Views belong to the real client, never to a supplied session id.
export function createOfficeWorkspace(service,atomic) {
  const sessions=new WeakMap();
  const selecting=new Set(),grants=new Map();
  const owner=id=>service.kitDocs?.views.get(id)?.scope.sessionId;
  function wrap(view) {
    if (!view || view.closed || view.qaPreview || !view.realPath) throw Error('VIEW_CHANGED');
    if (!sessions.has(view)) sessions.set(view,{
      id:view.id, docs:service.kitDocs, peer:view.peer, file:view.realPath,
      name:basename(view.realPath), suite:view.suite, writable:Boolean(view.writer),
      hostFile:!supported(view.realPath) || view.principal!=='owner', ready:true
    });
    return sessions.get(view);
  }
  const engine={
    get:id=>wrap(service.kitDocs?.views.get(id)),
    views:()=>Array.from(service.kitDocs?.views.values()??[]).filter(v=>!v.closed && !v.qaPreview && v.realPath).map(wrap),
    checked:realpath,
    checkpoint:(task,report)=>grants.get(task.id)?.recovery?.checkpoint(task,report),
    recoveryRoot:service.dataRoot?file=>recoveryRoot(service.dataRoot,file):undefined,
    reserve(s) {
      if (s.reservation && s.docs.views.get(s.id)?.workspaceReservation===s.reservation) return;
      const v=s.docs.view(s.id,s.peer);
      if (v.workspaceReservation || v.aiActive || v.writing || v.closing) throw Error('WORKSPACE_BUSY');
      v.workspaceReservation=s.reservation=Symbol('workspace');
    },
    release(s) {
      const view=s.docs.views.get(s.id);
      if (!view || !s.reservation || view.workspaceReservation!==s.reservation) return;
      service.agents.notify(view.scope.sessionId,{kind:'workspace-release',workspaceView:view.id,keepDraft:view.unsaved});
      if (view.unsaved) view.saveFailed=true; // no implicit retry on tab close
      delete view.workspaceReservation;
      delete s.reservation;
      delete s.workspaceDraft;
      delete s.workspaceSourceDraft;
    },
    async authorize(s,file,signal) {
      const v=s.docs.view(s.id,s.peer);
      const scope=await service.scopeOf(v.scope.sessionId);
      if (v.workspaceReservation!==s.reservation || v.realPath!==file.path || !inside(scope.workspaceRoot,v.realPath) ||
          await realpath(resolve(scope.workspaceRoot,v.path))!==v.realPath) throw Error('PATH_CHANGED '+file.name);
      await service.suite.authorize(v.peer,scope,signal??v.peer.signal,'open',v.path,0);
      if (file.role==='target' && await service.writer.accessFor(scope,v.realPath)!=='allowed')
        throw Error('TARGET_NOT_WRITABLE '+file.name);
    },
    async command(id,op,args,signal,task) {
      const s=this.get(id);
      const view=s.docs.view(id,s.peer);
      const sid=owner(id), path=view.path;
      if (op==='read') return service.agents.request(sid,{kind:'workspace-read',path,workspaceView:id,area:args.area},signal);
      if (!task || s.workspace!==task || !task.files.some(f=>f.viewId===id && f.role==='target') ||
          !s.reservation || view.workspaceReservation!==s.reservation) throw Error('TARGET_NOT_AUTHORIZED');
      const guard={id,revision:args.guard.revision,reservation:s.reservation};
      const grant=grants.get(task.id);
      if(grant && !grant.current())throw Error('SYNC_TURN_EXPIRED');
      if (op==='edit') {
        if(grant) {
          if(view.unsaved || view.stale || !grant.targets.delete(s.file))throw Error('TARGET_CHANGED '+s.name);
          guard.direct=true;
          guard.refresh=grant.refresh;
          guard.linked=grant.linked;
        }
        const result=await service.aiEdit(sid,{path,ops:args.ops,readToken:args.readToken,requireReview:true,
          summary:'Office Workspace · '+(grant?'同步并保存 ':'确认后校验并保存 ')+s.name},signal,guard);
        if(grant){
          if(result.workspaceApproval!=='user_request')throw Error('DIRECT_APPLY_UNVERIFIED');
          grant.applied++;
        }
        if (result.declined) throw Error('USER_DECLINED '+s.name);
        if (result.pendingReview || result.applied!==args.ops.length) throw Error('EDIT_INCOMPLETE '+s.name);
        return result;
      }
      const save=s.workspaceSave;
      if (op!=='save' || !save || save.permit!==args.guard.permit || view.nextSeq!==save.sequence ||
          view.accepted!==save.accepted) throw Error('TARGET_CHANGED '+s.name);
      const check=async()=>{
        if(grant && !grant.current())throw Error('SYNC_TURN_EXPIRED');
        await save.check();
      };
      const result=await service.aiSave(sid,path,{signal,workspaceSave:{...guard,sequence:save.sequence,check}});
      if (!result.saved) throw Error('NO_SAVE_RECEIPT '+s.name);
      return {saved:result.path,version:result.version};
    }
  };
  const execute=officeWorkspace(engine,owner,s=>s.file);
  const syncing=new Set(),writingRoots=new Set();
  return async function run(sid,args,signal,current,options={}) {
    if (!sid) throw Error('CHAT_ID_REQUIRED');
    if (syncing.has(sid)) throw Error('WORKSPACE_BUSY');
    const refresh=args.action==='refresh';
    const analyze=args.action==='relate';
    if (!refresh && !analyze && args.action!=='sync') return perform(sid,args,signal);
    if(analyze && (!current?.()||!options.analysis||!options.infer||!atomic))throw Error('SYNC_REQUEST_REQUIRED');
    if (refresh && (!current?.() || !options.refresh)) throw Error('SYNC_REQUEST_REQUIRED');
    syncing.add(sid);
    let grant,wsid,scope,recovery,lockedRoot,linked=false;
    const step=async (params,derived)=>{
      if(params.action==='close')return perform(sid,params,signal);
      if(current && !current())throw Error('SYNC_TURN_EXPIRED');
      if(current && params.action==='apply'){
        const snapshot=await perform(sid,{action:'status',workspaceId:params.workspaceId},signal);
        if(snapshot.files.some(f=>f.unsaved))throw Error('UNSAVED_SYNC_INPUT');
        const targets=snapshot.files.filter(f=>f.role==='target').map(f=>f.path);
        if(!targets.length||targets.length>(linked?6:2))throw Error('INVALID_SYNC_PLAN');
        wsid=snapshot.workspaceId;
        grant={current,refresh,linked,recovery,targets:new Set(targets),applied:0};
        grants.set(wsid,grant);
      }
      if(current && params.action==='select') {
        if(scope && scope.workspaceRoot!==(await service.scopeOf(sid)).workspaceRoot)throw Error('SYNC_TURN_EXPIRED');
        signal?.throwIfAborted();
        const result=await perform(sid,params,signal);
        if(result.files.some(f=>f.unsaved)){
          await perform(sid,{action:'close',workspaceId:result.workspaceId},signal);
          throw Error('UNSAVED_SYNC_INPUT 请先处理尚未保存的编辑。');
        }
        return result;
      }
      return perform(sid,params,signal,derived);
    };
    try {
      let links,link,recipe,observed,matched;
      if(current && atomic){
        scope=await service.scopeOf(sid);
        if(writingRoots.has(scope.workspaceRoot))return {status:'stopped',summary:'这个工作区正在同步，请等当前任务结束。'};
        lockedRoot=scope.workspaceRoot;
        writingRoots.add(lockedRoot);
        if(service.dataRoot){
          try {
            recovery=await workspaceRecovery(service,atomic,scope,current,signal);
            const prior=await recovery.resolvePrior(options.choose,!!options.refresh?.recover);
            if(prior)return prior;
          }catch(error){
            signal?.throwIfAborted();
            return {status:'stopped',summary:'上次同步的恢复记录无法核实，已停止后续写入。'};
          }
        }
        if(options.refresh?.recover)return {status:'stopped',summary:'没有可以恢复的同步记录。'};
        if(refresh || !options.once){
          try{links=await workspaceLinks(service,atomic,scope,sid)}
          catch{if(refresh)return {status:'stopped',summary:'无法读取当前工作区的关联，未写入文件。'}}
        }
        const answer=analyze?{item:args}:refresh ? await links.select(options.refresh,options.choose) :
          await resolveNames(service,scope,syncInputs(args),signal,options.choose);
        if(!answer.item)return answer;
        if(refresh)link=answer.item;
        else {args={...answer.item};delete args.folder}
        if(!current() || scope.workspaceRoot!==(await service.scopeOf(sid)).workspaceRoot)throw Error('SYNC_TURN_EXPIRED');
      }
      if(refresh && !link)throw Error('NO_SYNC_LINK');
      linked=analyze || !!link;
      const remember=(r,seen,aligned=false)=>{recipe=r;observed=seen;matched=aligned};
      const context={...options,run:step,link,remember,service,scope,root:scope?.workspaceRoot,signal,current};
      const outcome=analyze||link?.kind==='insight'?await syncInsights(context):
        link?await syncDirection(context):await syncWorkspace(args,step,async(workspaceId,path)=>{
        if(current && !current())throw Error('SYNC_TURN_EXPIRED');
        const scope=await service.scopeOf(sid);
        const file=resolve(scope.workspaceRoot,path);
        if (!inside(scope.workspaceRoot,file) || await realpath(dirname(file))!==dirname(file))
          throw Error('LOCAL_WORKSPACE_REQUIRED');
        if (await service.writer.accessFor(scope,file)!=='allowed') throw Error('TARGET_NOT_WRITABLE '+path);
        if (!await service.vacantPresentationTarget(sid,path,signal)) throw Error('NEW_TARGET_EXISTS '+path);
        if(current && !current())throw Error('SYNC_TURN_EXPIRED');
        await service.aiCreateDocument(sid,{path,template:'blank'},{signal});
        try {
          const {viewId}=await service.agents.request(sid,{kind:'workspace-open',path:file},signal);
          if (owner(viewId)!==sid || engine.get(viewId).file!==file) throw Error('VIEW_CHANGED '+path);
          return (await execute.attachTarget(sid,workspaceId,viewId,signal)).files.at(-1);
        } catch(error) {
          throw Object.assign(new Error(error.message),{created:path});
        }
      },{remember:links?remember:undefined});
      if(outcome.status==='stopped' && recovery?.pending()){
        // A lost or cancelled turn leaves the journal for the next explicit user instruction.
        if(!signal?.aborted && current?.() && options.choose){
          try{
            const resolved=await recovery.resolvePrior(options.choose);
            if(resolved?.status==='restored')return resolved;
            if(resolved?.summary)outcome.summary=[outcome.summary,resolved.summary].filter(Boolean).join('\n');
          }catch{ /* A closed question is never permission to write. */ }
        }
        if(recovery.pending())outcome.summary=[outcome.summary,'可以说“处理上次未完成的同步”查看恢复选项。'].filter(Boolean).join('\n');
      }
      if(outcome.status==='unchanged' && matched && links && !options.once){
        try{
          if(!current() || signal?.aborted || scope.workspaceRoot!==(await service.scopeOf(sid)).workspaceRoot)
            throw Error('SYNC_LINK_UNAVAILABLE');
          await links.save(recipe,[],current,observed,true);
          outcome.association='remembered';
        }catch{
          outcome.association='not_saved';
          outcome.summary+=' 未能记住本次关联。';
        }
      }
      if(grant && outcome.status==='saved' && !grant.targets.size && grant.applied===outcome.targets.length){
        const saved={...outcome,approval:'user_request',directlyApplied:grant.applied};
        if(atomic && recipe && !options.once)Object.defineProperty(saved,'finishLink',{value:async targets=>{
          if(!recipe||!links || !current() || signal?.aborted ||
              scope.workspaceRoot!==(await service.scopeOf(sid)).workspaceRoot)throw Error('SYNC_LINK_UNAVAILABLE');
          await links.save(recipe,targets,current,observed);
        }});
        return saved;
      }
      return outcome;
    } finally { grants.delete(wsid);syncing.delete(sid);if(lockedRoot)writingRoots.delete(lockedRoot) }
  };
  async function perform(sid,args,signal,derived) {
    if (!sid) throw Error('CHAT_ID_REQUIRED');
    if (selecting.has(sid)) throw Error('WORKSPACE_BUSY');
    if (args.action!=='select') return execute(args,sid,signal,derived);
    if (execute.current(sid)) throw Error('CLOSE_PREVIOUS_WORKSPACE_FIRST');
    const items=args.files;
    if (!Array.isArray(items) || items.length>12 || !items.some(f=>f?.role==='source')) throw Error('EXPLICIT_SOURCES_REQUIRED');
    const reserved=new Set();
    selecting.add(sid);
    try {
      const scope=await service.scopeOf(sid);
      const paths=new Set(), files=[];
      for (const {path,role,area} of items) {
        if (!['source','target'].includes(role) || typeof path!=='string' || !supported(path) || path.includes('\0'))
          throw Error('EXPLICIT_LOCAL_OFFICE_FILE_REQUIRED');
        if (area && (!/\.xlsx$/i.test(path) || !area.sheet || !parseRange(area.range))) throw Error('INVALID_WORKSPACE_RANGE');
        const file=resolve(scope.workspaceRoot,path);
        if (!inside(scope.workspaceRoot,file)) throw Error('LOCAL_WORKSPACE_REQUIRED');
        if (paths.has(file)) throw Error('DUPLICATE_FILE '+path);
        paths.add(file);
        // DSH 0.4 resolves the Session location before any filesystem read.
        const stat=await service.suite.source.stat(scope,path,signal);
        if (stat.absolutePath!==file || await realpath(file)!==file) throw Error('AMBIGUOUS_FILE_PATH '+path);
        if (role==='target' && await service.writer.accessFor(scope,file)!=='allowed') throw Error('TARGET_NOT_WRITABLE '+path);
        files.push({path:file,role,area});
      }
      // The DSH sidebar saves the previous tab on leave. Pin every already-open file
      // before revealing the first new tab, even if the current tab is last in files.
      for (const s of engine.views()) {
        if (owner(s.id)!==sid || s.hostFile || !paths.has(s.file)) continue;
        engine.reserve(s);
        reserved.add(s);
      }
      for (const file of files) {
        const {viewId}=await service.agents.request(sid,{kind:'workspace-open',path:file.path,
          holdViews:[...reserved].map(s=>s.id)},signal);
        if (owner(viewId)!==sid || engine.get(viewId).file!==file.path) throw Error('VIEW_CHANGED '+file.path);
        const s=engine.get(viewId);
        engine.reserve(s);
        reserved.add(s);
        file.viewId=viewId;
      }
      return await execute({...args,files},sid,signal);
    } finally {
      for (const s of reserved) if (!s.workspace) engine.release(s);
      selecting.delete(sid);
    }
  }
}
