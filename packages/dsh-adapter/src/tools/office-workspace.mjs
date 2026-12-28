import {defineTool as nativeTool} from '@deepseek-ai/dsh-tools';

import {verifySyncRequest,syncMode,initialSync} from './workspace-turn.mjs';
import {inferLinks} from './workspace-inference.mjs';
import {syncInputs} from '../host/workspace-sync.mjs';

// DSH validates the raw return before rendering. Optional fields in snapshots and
// reports are frequently undefined. Strip those fields at this transport boundary.
function jsonResult(value) {
  return JSON.parse(JSON.stringify(value,(_key,v)=>{
    if (typeof v==='number' && !Number.isFinite(v)) throw Error('INVALID_WORKSPACE_NUMBER');
    return v;
  }));
}

// The selected index comes only from DSH's native question, never a model field.
export async function askChoice(ctx,exec,current,question,options,header='选择文件'){
  const questions=ctx.get?.('userQuestions');
  if(!questions?.ask)return;
  for(let start=0;start<options.length;start+=3){
    if(!current())throw Error('SYNC_TURN_EXPIRED');
    const page=options.slice(start,start+3);
    const next='查看下一组';
    if(start+3<options.length)page.push({label:next,description:'还有 '+(options.length-start-3)+' 个选项'});
    const result=await questions.ask({agent:exec.agent,signal:exec.signal,questions:[
      {id:'syncFiles',header,question,options:page}
    ]});
    exec.signal?.throwIfAborted();
    const answer=result?.answers?.find(a=>a.id==='syncFiles');
    if(!current() || answer?.custom || answer?.selected?.length!==1)return null;
    const label=answer.selected[0],idx=page.findIndex(o=>o.label===label);
    if(idx<0)return null;
    if(label!==next)return start+idx;
  }
  return null;
}

const string={type:'string'};
const required={...string,required:true};
const record=properties=>({type:'object',additionalProperties:false,properties});
const array=items=>({type:'array',items});
const point={type:'number',required:true};
export function registerOfficeWorkspace(ctx,service,turn,defineTool=nativeTool) {
  ctx.tools.register(defineTool({
    name: 'office_workspace',
    description:'用户说“同步更新一下”“撤销上次同步”或从当前文件同步至其他关联文档时只调用 refresh，不传路径。多指标、趋势、结论、跨段落或文件夹内多文档分析更新用 relate，不传其他参数。由工具检查用户意图和证据，并在疑义处提问。首次同名文件只传原文件名，内置选择框由用户决定，不能代选。Use sync for a column sum from workbook (.xlsx) and optional notes (.docx), replacing exact oldTotalText and oldNoteText in presentation (.pptx) and/or writing newDocument (.docx). For files in one folder set folder once and provide basenames. When the user explicitly names the files and asks to save, sync applies the exact replacements automatically, backs up each target and verifies it. Never use sync for preview-only requests. Do not ask for a second confirmation unless requested. For advanced tasks use office-workspace to combine only user-selected local DOCX, XLSX and PPTX files in this Session. Select explicit paths with source (read-only) or target roles. Search live records for refs. Calculate, or plan edits using {{key}} for source facts. Apply the confirmed plan once with per-file approval and verification. On change or refusal report status. Close to release views.',
    parameters:{
      action:{...required,enum:['sync','refresh','relate','list','select','search','calculate','plan','apply','status','close']},
      folder:{...string,description:'用户给出的文件夹名。所有文件在这个目录下时必填。'},
      workbook:{...string,description:'Excel 来源文件名'},
      notes:{...string,description:'Word 纪要来源文件名'},
      presentation:{...string,description:'现有 PPT 文件名'},
      newDocument:{...string,description:'用户要求新建的 Word 文件名，需与 PPT 同步时必填。'},
      oldTotalText:{...string,description:'PPT 上被金额替换的旧文本，逐字复制用户原话。'},
      oldNoteText:{...string,description:'PPT 上被行动项替换的旧文本，逐字复制用户原话。'},
      slide:{type:'integer'},unit:string,
      workspaceId:string, fileId:string, query:string, offset:{type:'integer'}, limit:{type:'integer'},
      files:array(record({path:required,role:{...required,enum:['source','target']},area:record({sheet:required,range:required})})),
      facts:array(record({key:required,method:{...required,enum:['value','sum','difference','min','max']},refs:array(string),areaFileId:string})),
      targets:array(record({fileId:required,edits:{...array(record({at:required,text:required,cite:array(string),
        box:record({left:point,top:point,width:point,height:point})})),required:true}})),
      planId:string,confirmed:{type:'boolean'}
    },
    presentCall:args=>({card:'generic',kind:['apply','sync','refresh','relate'].includes(args.action)?'edit':'read',title:({sync:'同步文档',relate:'核对来源并同步文档',refresh:'更新关联文档'})[args.action]??'Office Workspace · '+args.action}),
    output:{
      schema:{type:'json'},
      render:(_args,value)=>[{type:'text',text:JSON.stringify(value,(key,item)=>
        (key==='original' || key==='draft') && item?.path && item?.sha256?undefined:item)}],
      presentationMeta:(args,value)=>['sync','refresh','relate'].includes(args.action) && value.summary
        ? {summary:value.summary,status:value.status,...(value.partial && {partial:true})} : {}
    },
    presentResult:(_args,result)=>result.meta?.summary ? {
      card:'generic',title:({saved:'已同步保存',restored:result.meta.partial?'部分原件已恢复，其他文件请核对':'已恢复并核对',
        unchanged:'内容已是最新',choose:'请选择文件'})[result.meta.status]||'同步已停止',
      content:[{type:'text',text:result.meta.summary}]
    } : undefined,
    async execute(args,exec) {
      const scope=turn?.(exec.agent);
      const prompt=turn?.request?.(exec.agent);
      if(prompt?.analysis || prompt?.refresh){
        const action=prompt.analysis?'relate':'refresh';
        if(!['sync','refresh','relate'].includes(args.action))throw Error('USE_LINKED_SYNC 请只调用 '+action+'，不传材料或计划。');
        args={action};
      }
      if(prompt && args.action==='sync')args=initialSync(prompt.text,args);
      if(prompt?.refresh && args.action!=='refresh')throw Error('USE_REFRESH 仅调用 refresh，不重新指定文件。');
      if (scope && !scope.refresh && !scope.analysis) {
        if (scope.used) throw Error('ALREADY_ATTEMPTED 请按先前的结果报告，不要重复执行。');
        if (args.action!=='sync') throw Error('USE_SYNC 直接调用 office_workspace，action=sync，传用户点名的文件名和占位旧词。');
        // The direct flow below validates normalized paths and inferred slots with syncMode.
        if(!scope.direct)verifySyncRequest(scope.text,args);
        if(!prompt)scope.used=true;
      }
      // Authorization is obtained outside the model-visible schema and expires on idle.
      let request;
      const options={};
      if(['refresh','sync','relate'].includes(args.action)){
        if(prompt?.used)throw Error('ALREADY_ATTEMPTED 不要重复执行。');
        if((args.action==='refresh' && !prompt?.refresh)||(args.action==='relate'&&!prompt?.analysis))throw Error('SYNC_REQUEST_REQUIRED');
        if(prompt){
          const mode=prompt.refresh||prompt.analysis?'user_request':syncMode(prompt.text,syncInputs(args));
          prompt.used=true;
          if(mode==='user_request' && exec.agent?.session?.id &&
            !ctx.get?.('im')?.sessions?.of?.(exec.agent.session.id)?.owner){
            request=prompt.current;
            options.choose=(q,choices,header)=>askChoice(ctx,exec,request,q,choices,header);
            options.infer=(kind,input)=>inferLinks(exec.agent,kind,input,exec.signal,request);
            options.analysis=prompt.analysis;
            options.refresh=prompt.refresh;
            options.once=/不(?:要|用|必)?(?:记住|记录|建立关联|保存关联)|仅本次|只同步这一次/u.test(prompt.text);
          }
        }
        if(['refresh','relate'].includes(args.action) && !request)throw Error('SYNC_REQUEST_REQUIRED');
      }
      try {
        const raw=await service.officeWorkspace(exec.agent?.session?.id,args,exec.signal,request,options);
        const result=jsonResult(raw);
        if(raw.finishLink)Object.defineProperty(result,'finishLink',{value:raw.finishLink});
        return result;
      }
      catch (error) {
        if (error.conflicts) return jsonResult({error:error.message,conflicts:error.conflicts});
        throw error;
      }
    }
  }));
}
