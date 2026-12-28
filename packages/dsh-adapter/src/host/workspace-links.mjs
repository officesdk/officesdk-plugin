import {createHash,randomUUID} from 'node:crypto';
import {readFile,mkdir,realpath} from 'node:fs/promises';
import {basename,dirname,join,resolve} from 'node:path';
import {workspaceLocation} from './workspace-scope.mjs';

export const digest=value=>createHash('sha256').update(value).digest('hex');
const fields=['workbook','notes','presentation','newDocument'];
export const linkOutputs=r=>r.kind==='insight'?r.destinations:[r.presentation,r.newDocument].filter(Boolean);
export const linkSources=r=>r.kind==='insight'?r.sources:[r.workbook,r.notes].filter(Boolean);
const paths=r=>[...linkSources(r),...linkOutputs(r)];
export const valid=p=>typeof p==='string' && !/[\\\x00-\x1f]/.test(p) && !p.split('/').some(s=>!s||s==='.'||s==='..');
const identity=r=>digest(JSON.stringify(r.kind==='insight'?[r.kind,[...r.sources].sort(),[...r.destinations].sort()]:fields.map(k=>r[k]??null)));
const directory=p=>dirname(p)==='.'?'工作区根目录':dirname(p);
function option(r) {
  const sources=linkSources(r),targets=linkOutputs(r);
  const same=new Set(paths(r).map(dirname)).size===1;
  const show=files=>files.map(f=>same?basename(f):f).join('、');
  const action=r.fresh ? [r.presentation && '更新 '+show([r.presentation]),'新建 '+show([r.newDocument])].filter(Boolean).join('，') :
    '更新 '+show(targets);
  return {label:same?directory(sources[0]):targets[0],description:'读取 '+show(sources)+' → '+action};
}
const stop=summary=>({status:'stopped',summary});
export async function pick(items,describe,question,choose) {
  if(items.length===1)return {item:items[0]};
  const options=items.map(describe);
  const labels=new Set(options.map(o=>o.label));
  if(labels.size!==options.length)options.forEach((o,i)=>{o.label+='（'+(i+1)+'）'});
  const index=await choose?.(question,options);
  if(Number.isInteger(index) && items[index])return {item:items[index]};
  if(index===null)return stop('已取消选择，没有写入任何文件。');
  return {status:'choose',summary:question+' 请指定完整路径，当前没有写入文件。',options};
}

// Resolve only names in the signed-off request, never suggestions from the model.
// The native search runs within the same Session's local workspace.
export async function resolveNames(service,scope,args,signal,choose) {
  const existing=fields.slice(0,3).filter(k=>args[k]);
  if(!scope.roots || !service.ctx?.workspaceFiles?.search || existing.every(k=>args[k].includes('/')))return {item:args};
  const matches={};
  for(const k of existing){
    const name=args[k];
    if(name.includes('/')){matches[k]=[name];continue}
    const list=await service.ctx.workspaceFiles.search(scope,workspaceLocation(scope,'.'),
      {query:name,excludedPaths:[],includeHidden:false,respectGitignore:true},signal);
    if(list.incomplete||list.truncated)return stop('搜索结果不完整，请指定「'+name+'」的文件夹。');
    matches[k]=[...new Set(list.matches.filter(m=>m.type==='file' && valid(m.path) &&
      basename(m.path)===name).map(m=>m.path))].sort();
    if(!matches[k].length)return stop('找不到「'+name+'」，请指定文件夹。');
  }
  const dirs=new Set(matches.workbook.map(dirname));
  const groups=[...dirs].filter(d=>existing.every(k=>matches[k].some(p=>dirname(p)===d)));
  const ambiguous=existing.some(k=>matches[k].length>1);
  const inDir=d=>{
    const r={...args};
    for(const k of fields)if(r[k]&&!r[k].includes('/'))r[k]=join(d,r[k]);
    return r;
  };
  if(groups.length && existing.every(k=>matches[k].length===groups.length)){
    const choices=groups.map(inDir);
    // An implicit change of destination for a newly created file needs a decision.
    if(ambiguous)return pick(choices,r=>option({...r,fresh:!!r.newDocument}),'要同步哪组文件？',choose);
    if(!args.newDocument || args.newDocument.includes('/') || groups[0]==='.')return {item:choices[0]};
  }
  const result={...args};
  for(const k of existing){
    const answer=await pick(matches[k],path=>({label:directory(path),description:path}),
      '选择'+(k==='presentation'?'要更新的文件':'只读来源')+'「'+args[k]+'」',choose);
    if(!answer.item)return answer;
    result[k]=answer.item;
  }
  if(args.newDocument && !args.newDocument.includes('/')){
    const choices=[...new Set([dirname(result.presentation||result.workbook),'.'])];
    const answer=await pick(choices,d=>({label:directory(join(d,args.newDocument)),description:join(d,args.newDocument)}),
      '将「'+args.newDocument+'」新建在哪里？',choose);
    if(!answer.item)return answer;
    result.newDocument=join(answer.item,args.newDocument);
  }
  return {item:result};
}

// Keep a private recipe, never source values, document text, a grant or live view IDs.
export async function workspaceLinks(service,atomic,scope,sid) {
  const root=await realpath(scope.workspaceRoot);
  const registry=service.ctx?.get?.('workspaceRegistry');
  const workspace=registry?.list?.().find(w=>w.sessionIds?.includes(sid))?.id;
  const key=digest(JSON.stringify([root,workspace??'']));
  const file=join(service.dataRoot,'office-links',key+'.json');
  const session=digest(sid);
  async function read(){
    let raw;
    try{raw=await readFile(file,'utf8')}catch(error){if(error.code==='ENOENT')return [];throw error}
    const {version,links}=JSON.parse(raw);
    if(version!==1||!Array.isArray(links)||links.some(l=>!linkSources(l).length||!linkOutputs(l).length||!paths(l).every(valid)||l.id!==identity(l)||
      !l.revision||!l.outputs?.length||!l.bindings?.length||!l.layout))throw Error('INVALID_SYNC_LINKS');
    return links;
  }
  const initial=await read();
  return {
    async select({selector,active},choose){
      const candidates=selector?initial.filter(r=>paths(r).some(p=>[p,dirname(p),basename(p)].includes(selector))):initial;
      if(!candidates.length)return stop(selector?'没有匹配的关联，请指定来源和目标。':'当前工作区还没有成功同步的关联，请先指定来源和目标。');
      if(!selector && active){
        const matching=candidates.filter(l=>paths(l).some(p=>p===active||resolve(root,p)===resolve(root,active)));
        if(matching.length)return pick(matching,option,'当前文件属于多组材料，要更新哪一组？',choose);
        if(candidates.length===1){
          const options=[option(candidates[0]),{label:'暂不修改',description:'保留当前文件和已关联文件。'}];
          const question='当前文件没有关联，要同步下面这组文件吗？';
          const answer=await choose?.(question,options,'选择文件');
          if(answer===0)return {item:candidates[0]};
          if(answer===undefined)return {status:'choose',summary:question,options};
          return stop('本次未确认文件组，没有写入任何文件。');
        }
        return pick(candidates,option,'当前文件没有关联，要同步哪组文件？',choose);
      }
      const local=candidates.filter(r=>r.session===session);
      return pick(!selector && local.length===1?local:candidates,option,'这次要更新哪组文件？',choose);
    },
    async save(recipe,targets,current,observed=new Map(),matched=false){
      const id=identity(recipe);
      const names=linkOutputs(recipe);
      const outputs=names.map(p=>{
        const target=targets.find(t=>t.path===resolve(root,p));
        if(!target && /^[a-f0-9]{64}$/.test(observed.get(p)))return observed.get(p);
        if(!target || target.status!=='saved'||!/^[a-f0-9]{64}$/.test(target.diskHash))throw Error('SYNC_NOT_VERIFIED');
        return target.diskHash;
      });
      const verifiedMatch=matched && !targets.length && paths(recipe).every(p=>/^[a-f0-9]{64}$/.test(observed.get(p)));
      if(!paths(recipe).every(valid)||(!targets.length&&!verifiedMatch)||new Set(targets.map(t=>t.path)).size!==targets.length||
        targets.some(t=>!names.some(n=>t.path===resolve(root,n))))throw Error('INVALID_SYNC_LINK');
      const entry={...recipe,id,revision:randomUUID(),session,outputs};
      await mkdir(dirname(file),{recursive:true,mode:0o700});
      await atomic.withFileLock(file,async()=>{
        const links=await read();
        const revision=items=>items.find(l=>l.id===id)?.revision;
        if(revision(initial)!==revision(links)||!current())throw Error('SYNC_LINK_CHANGED');
        await atomic.writeFileAtomic(file,JSON.stringify({version:1,links:[entry,...links.filter(l=>l.id!==id)]}),{mode:0o600});
      });
    }
  };
}
