// Policy for documents created in the current local OfficeSDK generation window.
// Only a verified candidate may leave temporary storage. The host owns the target.
import {createHash} from 'node:crypto';
import {extname} from 'node:path';
import {project} from './report.mjs';
export const MAX_PASSES=3;
export const PER_PASS=10;
const safe = new Set(['row-minimum','numeric-cache','move-inside','normal-style','grow-textbox','fit-default-padding']);
const sum = report => report.summary.errors + report.summary.warnings + report.summary.info;
// A slight alignment difference is advisory. Keep it in the audit and match it
// again on disk, but never move objects or delay delivery just to remove it.
const actionable = report => report.findings.filter(item=>!(
  report.format==='pptx' && report.render?.engine==='OfficeSDK' &&
  item.code==='ppt.alignment' && item.severity==='info' && !item.repair));
const sha = data => createHash('sha256').update(data).digest('hex');
const same = (a,b) => JSON.stringify(a)===JSON.stringify(b);
const fingerprint = r => [r.sha256,r.format,r.status,r.summary,r.findings,r.limitations,r.coverage,
  r.render.status,r.render.engine,r.render.pages,r.render.blankPages,r.render.sheetPreviews,r.render.frameSha256];
const goodRender = r => r.render?.status==='rendered' && Number.isInteger(r.render.pages) &&
  r.render.pages>0 && /^[\da-f]{64}$/.test((r.render.engine==='OfficeSDK' ? r.render.frameSha256 : r.render.pdfSha256)||'');
const policyIssue = r => {
  if (!goodRender(r)) return 'render_incomplete';
  if (!['issues','no_findings','partial'].includes(r.status) || r.summary.truncated || sum(r)!==r.findings.length) return 'incomplete';
  if (r.limitations.length || r.status==='partial') return 'coverage_gap';
  if (!r.coverage?.parts || (r.render.blankPages?.length ?? 0)>0) return 'empty_or_unreadable';
  if (r.format==='xlsx') {
    const c=r.coverage.excel;
    if (!c?.sheets || c.nonempty===0 || c.failed || c.notComputed || c.formulas!==c.recalculated)
      return 'formulas_unverified';
  } else if (r.format==='pptx') {
    const c=r.coverage.powerpoint;
    if (!c || c.slides!==r.render.pages || !c.inspected || c.skipped) return 'coverage_gap';
  } else if (r.format!=='docx' || !r.coverage.word) return 'coverage_gap';
  if (r.summary.errors || actionable(r).some(f=>!safe.has(f.repair))) return 'manual_review';
  if (!r.findings.length && r.status!=='no_findings') return 'incomplete';
};
const concise = r => ({
  sha256:r.sha256, status:r.status, summary:r.summary, render:r.render, coverage:r.coverage,
  limitations:r.limitations, findings:project(r).findings.slice(0,30).map(({code,title,severity,basis,location,evidence,suggestion,repair})=>
    ({code,title,severity,basis,location,evidence,suggestion,...(repair && {repair})})),
  total:sum(r)
});
const messages={
  passed:'已通过生成质检', repaired:'已完成调整并复检', coverage_gap:'检查覆盖不足', render_incomplete:'渲染未完成',
  incomplete:'检测不完整', empty_or_unreadable:'存在空页或缺少可核验内容', formulas_unverified:'公式未完全验算',
  manual_review:'仍需人工复核', consent:'需要授权或选择了只读', stopped:'检测中断', no_progress:'修复未收敛',
  limit:'达到修复上限', changed:'文档版本已变化', verification:'磁盘复检不一致', cancelled:'已停止',
  untrusted:'仅完成静态检查，待授权渲染', conflict:'同名副本已存在或没有写入权限', pending:'仍有待填字段'
};
export function stopped(path,reason='stopped'){
  return {status:'review',path,reason,summary:messages[reason]||messages.stopped,passed:false};
}
export function label(q) {
  return [q.output || q.path,q.summary, q.initial ? [q.initial.total,...q.passes.map(f=>f.after)].join(' → ')+' 条' : '',
    q.recheckedOnDisk?'已从磁盘复检':'',q.passes?.length?q.passes.length+' 轮修复':''].filter(Boolean).join(' · ');
}

// The inspection, consent and exclusive create callbacks are owned by the adapter.
// A model cannot submit a draft buffer, repair list or a guessed success flag here.
export async function inspectGenerated({src,render=true,run,signal,current,authorize,publish,readBack,remember,required=true,inPlace=false}) {
  const ext=extname(src.file), output=inPlace?src.file:src.file.slice(0,-ext.length)+'-质检版'+ext;
  const passes=[];
  const result={path:src.file,status:'review',passed:false,passes,readback:false,recheckedOnDisk:false};
  const halt=(reason,detail)=>({...result,reason,summary:messages[reason]||messages.stopped,
    ...(detail?{detail:String(detail).slice(0,210)}:{})});
  try {
    signal?.throwIfAborted();
    let work=src, report=(await run(src,render,null,signal)).report;
    if(report.sha256!==src.sha256) return halt('changed');
    result.initial=concise(report);
    await current();
    if(!render) return halt('untrusted');
    if(!required) return halt('pending');
    let permitted=null;
    const seen=new Set([src.sha256]);
    for (;;) {
      signal?.throwIfAborted();
      const issue=policyIssue(report);
      if(issue) return halt(issue);
      const pending=actionable(report);
      if(!pending.length)break;
      if(passes.length===MAX_PASSES || pending.length>PER_PASS*MAX_PASSES) return halt('limit');
      if(!permitted){
        const consent=await authorize(pending,output);
        if(!consent)return halt('consent');
        result.authorization=consent===true?'dialog':consent;
        permitted=new Map(pending.map(f=>[f.id,JSON.stringify(f)]));
      }
      // The next pass cannot expand consent to a different location, type or value.
      if(pending.some(f=>permitted.get(f.id)!==JSON.stringify(f)))return halt('changed');
      // A style-only change is checked against the prior rendered pixels. Recalculation
      // can legitimately change the image and must run in a separate pass.
      const style=pending.filter(f=>f.repair==='normal-style');
      const moves=pending.filter(f=>f.repair==='move-inside');
      // Resolve canvas geometry before increasing text height. Check for collisions
      // after each independent change and never expand the approved scope.
      const batch=style.length?style:moves.length?moves:pending;
      const chosen=batch.slice(0,PER_PASS), ids=chosen.map(f=>f.id);
      await current();
      const tmp='round-'+(passes.length+1)+'-candidate'+ext;
      const {report:repair,data}=await run(work,true,{path:tmp,ids},signal);
      signal?.throwIfAborted();
      const next=repair.after;
      if(repair.status!=='copy_verified' || !same(fingerprint(repair.before),fingerprint(report)) ||
        !same(ids,repair.fixed) || !data || sha(data)!==next.sha256 || !goodRender(next))return halt('verification');
      if(seen.has(next.sha256) || sum(next)>=sum(report) || next.findings.some(f=>ids.includes(f.id) ||
        !report.findings.some(old=>old.id===f.id)))return halt('no_progress');
      seen.add(next.sha256);
      passes.push({round:passes.length+1, before:sum(report),after:sum(next),sha256:next.sha256,
        fixed:chosen.map(({code,repair,location})=>({code,repair,location})),changedParts:repair.changedParts,
        render:next.render});
      work={...src,file:tmp,data,sha256:next.sha256};
      report=next;
      await current();
    }
    await current();
    if(passes.length){
      signal?.throwIfAborted();
      const written=await publish(output,work.data);
      if(inPlace) {
        result.updated=true;
        result.size=work.data.length;
        if(written?.version)result.version=written.version;
      }else result.created=output;
    }
    const actual=await readBack(result.created||src.file);
    if(actual.sha256!==work.sha256)return halt('changed');
    result.readback=true;
    const {report:disk}=await run(actual,true,null,signal);
    result.final=concise(disk);
    await current();
    const last=await readBack(actual.file);
    if(last.sha256!==actual.sha256)return halt('changed');
    result.recheckedOnDisk=true;
    if(policyIssue(disk)||actionable(disk).length||!same(fingerprint(report),fingerprint(disk)))return halt('verification');
    signal?.throwIfAborted();
    remember(actual);
    const reason=passes.length?'repaired':'passed';
    return {...result,output:actual.file,status:'passed',reason,summary:messages[reason],passed:true};
  } catch(err){
    if(signal?.aborted)throw signal.reason;
    return halt(err.code==='EEXIST'||/已存在|无权另存/.test(err.message)?'conflict':
      /变化|发生变更|未保存|不同步|已停止|版本与/.test(err.message)?'changed':'stopped',err.message);
  }
}
