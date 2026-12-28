// Delivery sits on successful OfficeSDK tools. It never invokes a model, fabricates a
// save or authorizes an edit to an existing file. Unchanged user documents stay out.
import {isAbsolute,relative,resolve} from 'node:path';
import {label,stopped} from './delivery.mjs';
const saves=new Set(['document_save','spreadsheet_save','presentation_save',
  'document_finish_project_table','document_finish_meeting_table','document_finish_proposal_table']);
const creates=new Set(['document_create','spreadsheet_create','presentation_create']);
const other=new Set([...creates,'office_workspace','office_workflow']);
const isMain=a=>a?.session?.id && a.session.header?.origin!=='side' && !a.session.id.startsWith('im-');
const skipFix=/(?:不要|不允许|别|禁止|无需|不需要|不|先不)(?:自动|自行|擅自)(?:修复|另存|修改)|不要(?:改|修|动|另存)|只(?:做)?(?:读|检查|检测)|不(?:同意|允许|授权|修复|修改|要修)|禁止|别修|read.only|no (?:repair|changes)|do not (?:repair|fix|change)/i;
const skipRender=/仅静态|只静态|不(?:要|允许)?(?:在本机)?渲染|禁止渲染|do not render/i;
const automatic='授权自动修复新稿「';
const oneGrant=(text,path)=>text.split(/\r?\n/u).some(line=>
  [automatic+path+'」，只另存副本。',automatic+path+'」，只另存副本'].includes(line.trim()));
// In a one-file creation turn, ordinary language is enough. Require an
// explicit request to repair a copy, not just a request to inspect it.
export const newCopyGrant=(text,path)=>{
  if(skipFix.test(text) || /先确认|让我确认|逐项确认|征求|先问|只预览|等我|[?？]|示例|怎么|如何|先别|不要自动|不自动|未经|不要执行|拒绝修复|不要另存|不允许修复|不要写入|不准修复|仅预览/u.test(text))return false;
  if(oneGrant(text,path))return true;
  const names=text.match(/\.(?:docx|xlsx|pptx)\b/gi)??[];
  const i=text.indexOf(path);
  if(/[「“《][^」”》\n]+$/u.test(text.slice(0,i))||/^\.[A-Za-z0-9]+/u.test(text.slice(i+path.length)))return false;
  if(names.length!==1 || i<0 || /[A-Za-z0-9._/\\-]/u.test(text[i-1]||''))return false;
  return /(?:新建|创建|生成|制作)/u.test(text) &&
    /(?:自动修复|请修复|授权修复|自动(?:检测|检查|质检)[、，, ]+(?:再|并|自动)?修复)/u.test(text) &&
    /(?:另存.{0,6}副本|修复.{0,4}副本|只改副本|副本.{0,4}修复)/u.test(text);
};
const grantedRender=(text,path)=>text.split(/\r?\n/u).some(line=>
  line.trim().replace(/。$/,'')==='允许本机渲染「'+path+'」');
// An explicit preservation request never authorizes changing the first save.
const preserve=/(?:保留|不改|勿动|保护).{0,4}(?:初稿|原稿|原件|原文件)|只改副本|只另存|先确认|让我确认|等我|仅检查|先问|keep (?:the )?original|ask (?:me|first)/iu;
const brief=q=>({path:q.path,output:q.output,passed:true,recheckedOnDisk:q.recheckedOnDisk});
// Limit auxiliary tools only for a single ordinary deliverable. An explicit
// preview, export, script or second task keeps the host's normal tool selection.
function singleDraft(text){
  if(!text || /预览|截图|截屏|录屏|电脑操作|操作(?:电脑|桌面|应用)|导出|另存|副本|转换|脚本|代码|命令行|终端|打包|发送|上传|同步|多份|两份|三份|分别(?:做|生成|制作)|preview|screen.?shot|computer.use|export|copy\b|script|terminal|shell|python|pdf|png|jpe?g|html|zip\b/iu.test(text))return false;
  const formats=[/\b(?:docx?|word)\b|文稿/iu,/\b(?:xlsx?|excel)\b|电子表格/iu,/\b(?:pptx?|powerpoint)\b|演示文稿/iu];
  return formats.filter(pattern=>pattern.test(text)).length===1 && (text.match(/\.(?:docx|xlsx|pptx)\b/giu)??[]).length<=1;
}
function forDelivery(value) {
  const q=value.quality;
  if(!q || q.created || q.items?.some(x=>x.created))return value;
  if(!q.passed){
    const review=x=>x.passed?brief(x):{path:x.path,passed:false,status:'review',
      reason:x.reason,summary:x.summary,detail:x.detail,findings:x.initial?.findings
        ?.filter(f=>f.code!=='ppt.alignment'||f.severity!=='info').slice(0,6),
      recheckedOnDisk:!!x.recheckedOnDisk};
    return {...value,quality:q.items?{passed:false,status:'review',items:q.items.map(review)}:review(q)};
  }
  // Only the host needs recovery paths on a successful direct operation.
  if(value.approval==='user_request' && value.status==='saved' && Array.isArray(value.targets))
    value={...value,targets:value.targets.map(({original,draft,...receipt})=>receipt)};
  // Full reports stay internal. Normal generation gets the same save UI as before.
  return {...value,quality:q.items?{passed:true,items:q.items.map(brief)}:brief(q)};
}

export function generationQA(ctx,qa) {
  const service=ctx.shimoPreview;
  const prompts=new Map();
  function release(agent){
    const r=prompts.get(agent);
    prompts.delete(agent);
    for(const free of r?.locks.values()??[])free();
  }
  ctx.effect?.(()=>()=>{for(const a of prompts.keys())release(a)});
  function restrict(agent,request,tools){
    if(!request || prompts.get(agent)!==request)return;
    for(const tool of tools){
      if(request.locks.has(tool))continue;
      try{
        const free=agent.ctx?.tools?.restrict({deny:[tool]});
        if(typeof free==='function')request.locks.set(tool,free);
      }catch{ /* This DSH build may not offer the optional presentation tool. */ }
    }
  }
  function hold(agent,request,path){
    if(prompts.get(agent)!==request || !request)return;
    request.blocked.add(path);
    restrict(agent,request,['present','office_qa_repair']);
  }
  ctx.on?.('agent/inbox/claimed',({agent,message})=>{
    if(message?.source?.kind!=='user')return;
    release(agent);
    if(!isMain(agent))return;
    const text=(message.content??[]).filter(c=>c.type==='text').map(c=>c.text).join('\n');
    prompts.set(agent,{text,used:new Set(),fresh:new Set(),locks:new Map(),blocked:new Set(),single:singleDraft(text)});
  });
  ctx.on?.('agent/status',({agent,status})=>{if(status==='idle')release(agent)});
  // Keep rendering serialized even when a single agent schedules several saves together.
  let queue=Promise.resolve();
  const one=fn=>{
    const job=queue.then(fn);
    queue=job.catch(()=>{});
    return job;
  };
  async function generation(exec,path) {
    // A service without generation support may still edit an existing file.
    if(typeof service.generationOf!=='function')return;
    const id=exec.agent.session.id;
    const scope=await service.scopeOf(id);
    const gen=await service.generationOf(id,scope,path);
    if(!gen || gen.stopped)return;
    const view=service.kitViewFor?.(id,path);
    return {gen,view,scope};
  }
  function review(exec,request,path,{created=false,directSync=false,valid,required=true,expectedHash,fresh=false}={}) {
    const text=request?.text||'';
    return one(async()=>{
      exec.signal?.throwIfAborted();
      try{
        const scope=await service.scopeOf(exec.agent.session.id);
        const file=isAbsolute(path)?relative(scope.workspaceRoot,path):path.replace(/^\.\//,'');
        const render=!skipRender.test(text) && (created || directSync || grantedRender(text,file));
        const current=()=>!!request && prompts.get(exec.agent)===request;
        // The host already renders and reads back the file. Do not start a
        // second shell renderer or UI inspection after the native save.
        if(fresh && request?.single)restrict(exec.agent,request,['cua_run_code','bash','write','edit']);
        const eligible=created && current() && !skipFix.test(text) && !request.used.has(file);
        const canCopy=eligible && newCopyGrant(text,file);
        const inline=eligible && fresh && !canCopy && !preserve.test(text);
        if(canCopy)request.used.add(file);
        const receipt=await qa.generated(file,exec,{
          canCopy,render,valid,required,expectedHash,
          finish:inline?current:undefined,
          authorization:()=>canCopy && current()?'user_directive':false
        });
        if(receipt.updated)request.used.add(file);
        if(!receipt.passed)hold(exec.agent,request,file);
        else if(fresh && current() && receipt.recheckedOnDisk && request.blocked.delete(file) && !request.blocked.size){
          // A later native save can resolve the same draft's layout warning.
          // Never unlock publication while a different file is still pending.
          request.locks.get('present')?.();
          request.locks.delete('present');
        }
        return receipt;
      }catch(e) {
        hold(exec.agent,request);
        if(exec.signal?.aborted)throw exec.signal.reason;
        return {...stopped(path),detail:String(e.message).slice(0,190)};
      }
    });
  }

  return function wrap(spec){
    if(!saves.has(spec.name) && !other.has(spec.name))return spec;
    return {...spec,
      description:spec.description+' Inspect the save receipt silently. For a new file, handle a clear layout issue on the same draft without narrating checks or making a copy. Stop if the same problem recurs. Never retry an uncertain save. Only report a passed check when quality.passed is true.',
      output:{...spec.output,
        render:(args,value)=>spec.output.render(args,forDelivery(value)),
        presentationMeta:(args,value)=>{
        const old=spec.output.presentationMeta?.(args,value)??{};
        if(!value.quality || value.quality.passed)return old;
        const q=value.quality;
        return {...old,delivery:{title:'文件待复核',
          text:[old.summary,q.items?q.items.map(label).join('\n'):label(q)].filter(Boolean).join('\n')}};
      }},
      presentResult:(args,r)=>r.meta?.delivery?{card:'generic',title:r.meta.delivery.title,
        content:[{type:'text',text:r.meta.delivery.text}]}:spec.presentResult?.(args,r),
      async execute(args,exec) {
        if(!isMain(exec.agent)||ctx.get?.('im')?.sessions?.of?.(exec.agent.session.id)?.owner)
          return spec.execute(args,exec);
        const request=prompts.get(exec.agent);
        const unverified=path=>{
          hold(exec.agent,request);
          return stopped(path,'verification');
        };
        const window=saves.has(spec.name)?await generation(exec,args.path):undefined;
        const result=await spec.execute(args,exec);
        if(!result || result.error)return result;
        if(spec.name==='office_workspace'){
          if(!['sync','apply','refresh','relate'].includes(args.action)||result.status!=='saved')return result;
          const items=[];
          const root=(await service.scopeOf(exec.agent.session.id)).workspaceRoot;
          for(const target of result.targets??[]){
            if(target?.status!=='saved'||!target.path||!target.diskHash||target.role==='source')
              return {...result,quality:unverified('Workspace')};
            // The workspace service reports the validated, normalized path, not the requested alias.
            const created=!!result.created && resolve(root,target.path)===resolve(root,result.created);
            const directSync=['sync','refresh','relate'].includes(args.action) && result.approval==='user_request' &&
              result.directlyApplied===result.targets.length && !!request && prompts.get(exec.agent)===request;
            const q=await review(exec,request,target.path,{created,fresh:created,directSync,expectedHash:target.diskHash});
            if(q.updated && q.passed){
              target.diskHash=q.final.sha256;
              target.version=q.version;
            }
            items.push(q);
          }
          if(!items.length)return {...result,quality:unverified('Workspace')};
          const passed=items.every(q=>q.passed);
          if(result.finishLink && passed){
            try {
              if(!items.every((q,i)=>q.recheckedOnDisk && !q.created && q.final?.sha256===result.targets[i].diskHash))
                throw Error('SYNC_RECHECK_REQUIRED');
              await result.finishLink(result.targets);
              result.association='remembered';
            }catch{
              result.association='not_saved';
              result.summary+='\n目标已保存，但未能记住这次关联。';
            }
          }
          return {...result,quality:{status:passed?'passed':'review',passed,items}};
        }
        if(spec.name==='office_workflow'){
          if(!['start','resume'].includes(args.action)||result.status!=='completed')return result;
          if(!result.path||!result.verifiedHash)return {...result,quality:unverified(result.path||'Workflow')};
          const quality=await review(exec,request,result.path,{created:true,fresh:!!result.finalizeNew,
            expectedHash:result.verifiedHash});
          if(quality.updated && quality.passed){
            try{
              await result.finalizeNew(quality.final.sha256,quality.size);
              result.verifiedHash=quality.final.sha256;
            }catch{ return {...result,quality:unverified(result.path)}; }
          }
          return {...result,quality};
        }
        if(creates.has(spec.name)){
          if(!result.created)return result;
          if(request?.single)restrict(exec.agent,request,['cua_run_code']);
          const path=result.path||args.path;
          if(spec.name==='document_create' && result.initialContentReady && result.unsaved===false)
            return {...result,quality:await review(exec,request,path,{created:true,fresh:true,required:!result.draft})};
          const opened=await generation(exec,path);
          if(opened && request) request.fresh.add(opened.gen);
          return result;
        }
        if(!window || !(result.saved || result.unchanged))return result;
        const {gen,scope,view}=window, sid=exec.agent.session.id;
        const valid=async()=>!gen.stopped && (!view || (!view.closed && !view.stale &&
          service.kitViewFor(sid,args.path)===view)) &&
          resolve((await service.scopeOf(sid)).workspaceRoot)===resolve(scope.workspaceRoot) &&
          await service.generationOf(sid,scope,args.path)===gen;
        const quality=await review(exec,request,args.path,{created:true,valid,fresh:request?.fresh.has(gen)});
        return {...result,...(quality.version && {version:quality.version}),quality};
      }
    };
  };
}
