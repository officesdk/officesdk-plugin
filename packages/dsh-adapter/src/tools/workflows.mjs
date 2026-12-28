import {resolve} from 'node:path';
import {digest,generate,record,requireValue} from '../host/work-records.mjs';
import {imSpec,mountIM,readSources,teamRunner} from './work-connectors.mjs';
import {renderWork,validateUnit} from './work-output.mjs';

const formats={
  pptx:'One slide. JSON {title,lines}. Title up to 26 characters. 1–5 lines, each up to 58 characters. Keep a single clear point.',
  docx:'One section. JSON {title,lines}. Title up to 100 characters. 1–12 paragraphs up to 800 characters each.',
  xlsx:'One batch. JSON {rows:[[value,...],...]}. 1–30 rows, equal width up to 26 columns. Numbers or text only (500 characters per cell). Include column labels only in the first batch. Follow the same column order and width as the first batch.'
};
const output={schema:{type:'json'},render:(_args,value)=>[{type:'text',text:JSON.stringify(value)}]};
const sourceList={type:'array',description:'1–4 user-authorized MCP sources. For resource use an exact listed URI. For notion use a page id. For feishu use a docx token.',items:{
  type:'object',additionalProperties:false,properties:{kind:{type:'string',required:true,enum:['resource','notion','feishu']},
    server:{type:'string',required:true},uri:{type:'string',required:true}}}};
const roles=[
  ['research','整理资料，提炼有出处的事实，标出缺口'],
  ['draft','按指定单元数撰写逐单元内容提纲'],
  ['layout','为各单元安排标题、段落或表格列，避免拥挤和重复']
];
const checkRole='审查实际初稿的完整性、依据和重复，列出需人工复核的问题';
const status=j=>({path:j.path,status:j.status,completed:j.done,total:j.units,
  ...(j.done<j.units?{next:j.done+1}:{}),...(j.review?{review:j.review}:{}),
  ...(j.refs?.length?{sources:j.refs}:{})});
const missing=error=>['ENOENT','workspace-file/not-found','not-found'].includes(error?.code);

async function absent(service,scope,path,signal){
  // Cordis grants workspaceFiles to the host only. Use its scoped source for both stat and read.
  try{await service.suite.source.stat(scope,path,signal);return false;}
  catch(error){if(missing(error))return true;throw error;}
}

async function verifyOutput(service,scope,job,signal){
  const file=await service.suite.source.readBytes(scope,job.path,{range:{offset:0,length:job.size+1}},signal);
  requireValue(file.data.length===job.size && digest(Buffer.from(file.data))===job.hash,
    '目标文件已更改，已停止续跑。请保留现有文件并检查内容。','source-changed');
}

async function build(ctx,service,exec,runner,scope,j,save){
  const signal=exec.signal;
  if(j.status==='completed'){
    await verifyOutput(service,scope,j,signal);
    return {...status(j),verifiedHash:j.hash};
  }
  const empty=await absent(service,scope,j.path,signal);
  if(!empty){
    requireValue(j.status==='publishing','已有同名文件，不会覆盖。','exists');
    await verifyOutput(service,scope,j,signal);
  }else{
    if(j.sources?.length && !j.excerpts){
      j.excerpts=await readSources(ctx,exec,j.sources);
      j.refs=j.excerpts.map(({server,uri,truncated})=>({server,uri,truncated}));
      await save(j);
    }
    const prompt={goal:j.goal,format:j.format,total:j.units,sources:j.excerpts,plan:j.plan};
    if(j.team)for(const [name,role] of roles){
      if(j.plan[name])continue;
      j.plan[name]=await runner(exec,role,prompt);
      await save(j);
    }
    while(j.done<j.units){
      signal.throwIfAborted();
      const value=await generate(exec.agent,'workflow','Produce exactly one unit of an editable draft. Use the language of the task. '+
        'Respect the unit index and the overall plan. '+formats[j.format],{...prompt,index:j.done+1,
        completed:j.parts.map(part=>part.title??part.rows.length),columns:j.parts[0]?.rows?.[0],previous:j.parts.at(-1)},signal);
      const unit=validateUnit(j.format,value);
      if(unit.rows && j.done)requireValue(unit.rows[0].length===j.parts[0].rows[0].length,'表格列数不一致，请续跑本批。');
      j.parts.push(unit);
      j.done++;
      await save(j);
    }
    if(j.team && !j.review){
      const content=JSON.stringify(j.parts);
      j.review=await runner(exec,checkRole,{...prompt,excerpt:content.slice(0,48000),truncated:content.length>48000});
      await save(j);
    }
    signal.throwIfAborted();
    const data=await renderWork(j.format,j.parts);
    // Persist the content identity before writing. A crash after create must not overwrite or duplicate.
    j.status='publishing';j.hash=digest(data);j.size=data.length;
    await save(j);
    signal.throwIfAborted();
    const live=await service.scopeOf(scope.sessionId);
    requireValue(live.workspaceRoot===scope.workspaceRoot,'工作区已变更，请重新检查。','source-changed');
    await service.writer.create(live,resolve(live.workspaceRoot,j.path),data,signal);
    await verifyOutput(service,live,j,signal);
  }
  const done={...status(j),status:'completed',done:j.done,units:j.units,hash:j.hash,size:j.size,refs:j.refs};
  await save(done); // Drop draft text and source excerpts after the verified write.
  return {...status(done),verifiedHash:done.hash};
}

export function registerWorkflows(ctx,service,defineTool){
  const runner=teamRunner(ctx);
  mountIM(ctx,service);
  const owner=exec=>ctx.get?.('im')?.sessions?.of?.(exec.agent.session.id)?.owner;
  const allowLocal=exec=>requireValue(!owner(exec) && !String(exec.agent.session.id).startsWith('im-'),'IM 任务不能使用外部资料或指定本地路径。','forbidden');
  const active=new Map();
  ctx.tools.register(defineTool({name:'office_sources',description:'Read authorized MCP resources, Notion pages or Feishu docx through current DSH tools. Returns untrusted excerpts with provenance. Use for existing document revisions.',
    parameters:{sources:{...sourceList,required:true}},output,async execute(args,exec){
      allowLocal(exec);
      return {excerpts:await readSources(ctx,exec,args.sources)};
    }}));
  ctx.tools.register(defineTool({name:'office_team',description:'Obtain a read-only team plan and review for an existing document. Supply only user-approved material. Parent retains all editing.',
    parameters:{brief:{type:'string',required:true}},output,async execute({brief},exec){
      allowLocal(exec);
      requireValue(brief.trim() && brief.length<=24000,'请缩小协作范围。');
      const plan={};
      for(const [name,role] of [...roles,['review',checkRole]])plan[name]=await runner(exec,role,{brief,plan});
      return plan;
    }}));
  ctx.tools.register(defineTool({name:'office_workflow',
    description:'Checkpointed, simple new editable Office drafts. One unit is a PPT slide, Word section or table batch. No overwrite. Use only on explicit request for resumable or team creation. Confirm target and count first. Use resume without goal to continue the same job. inbox is reserved for an admitted /office message.',
    parameters:{action:{type:'string',required:true,enum:['start','status','resume','cancel','inbox']},
      path:{type:'string',description:'New filename only (.docx/.pptx/.xlsx). Omit to refer to latest job in this session.'},
      goal:{type:'string'},units:{type:'integer'},team:{type:'boolean'},sources:sourceList},output,
    async execute(args,exec){
      const sid=exec.agent.session.id;
      const scope=await service.scopeOf(sid);
      const ownerKey=[sid,scope.workspaceRoot];
      const latest=record(service,'last',ownerKey);
      let spec=args;
      if(args.action==='inbox'){
        const inbox=await imSpec(service,sid).read();
        requireValue(owner(exec)==='officesdk' && inbox && inbox.cwd===scope.workspaceRoot,'无已授权的 IM 任务。','forbidden');
        spec={...inbox,action:'inbox'};
      }else allowLocal(exec);
      const path=spec.path??(spec.action!=='start'?(await latest.read())?.path:undefined);
      requireValue(typeof path==='string' && /^[^\\/:*?"<>|\x00-\x1f]{1,90}\.(docx|pptx|xlsx)$/i.test(path) &&
        path.trim()===path && !path.startsWith('.'),'请指定工作区内的新 Office 文件名。','invalid-path');
      const key=[...ownerKey,path], id=digest(key), store=record(service,'jobs',key);
      if(spec.action==='status'){
        const j=await store.read();
        if(!j)return {status:'missing',path};
        return {...status(j),...(j.status==='running' && !active.has(id)?{status:'paused'}:{})};
      }
      if(spec.action==='cancel')active.get(id)?.abort();
      return store.change(async(j,save)=>{
        if(spec.action==='cancel'){
          requireValue(j && j.status==='running','找不到可取消的任务。');
          const stopped={path,units:j.units,done:j.done,status:'cancelled'};
          await save(stopped);return status(stopped);
        }
        if(!j || j.status==='cancelled'){
          requireValue(['start','inbox'].includes(spec.action),'没有可续跑的任务。');
          requireValue(Number.isInteger(spec.units) && spec.units>=1 && spec.units<=30 && spec.goal?.trim() && spec.goal.length<=6000,
            '请提供任务目标和 1–30 个单元。');
          requireValue(!spec.sources || spec.sources.length>=1 && spec.sources.length<=4,'请指定 1–4 份资料。');
          requireValue(await absent(service,scope,path,exec.signal),'已有同名文件。','exists');
          j={path,goal:spec.goal,units:spec.units,format:path.split('.').at(-1).toLowerCase(),team:spec.team===true,
            sources:spec.sources,parts:[],done:0,plan:{},status:'running'};
          await save(j);
        }else requireValue(['resume','inbox'].includes(spec.action),'任务已存在，请先查询进度再续跑。','exists');
        await latest.change((_,write)=>write({path}));
        const abort=new AbortController();
        active.set(id,abort);
        try{
          const emptyAtStart=j.status==='running';
          const result=await build(ctx,service,{agent:exec.agent,signal:AbortSignal.any([exec.signal,abort.signal]),
            deferContext:message=>exec.deferContext?.(message)},runner,scope,j,save);
          if(spec.action==='inbox')await imSpec(service,sid).change((_,write)=>write({cwd:scope.workspaceRoot,path}));
          // Only this execution's newly created draft can advance the resume checkpoint.
          if(result.status==='completed' && emptyAtStart){
            Object.defineProperty(result,'finalizeNew',{value:(hash,size)=>store.change(async (job,write)=>{
              requireValue(job?.status==='completed' && job.hash===result.verifiedHash,'任务已变化。','source-changed');
              const updated={...job,hash,size};
              await verifyOutput(service,scope,updated,exec.signal);
              await write(updated);
            })});
          }
          return result;
        }
        finally{active.delete(id);}
      });
    }}));
}
