import {basename,dirname,join,resolve} from 'node:path';
import {realpath} from 'node:fs/promises';
import {valid} from './workspace-links.mjs';
import {workspaceLocation} from './workspace-scope.mjs';
import {decide,stopped} from './workspace-batch.mjs';

const office=p=>valid(p)&&!p.split('/').some(s=>s.startsWith('.')||s.startsWith('~$'))&&/\.(?:xlsx|docx|pptx)$/i.test(p);
const type=p=>p.split('.').at(-1).toLowerCase();

// Bound discovery to names or one directory explicitly provided in the current
// user turn. Directory listings never grant cross-directory or recursive access.
export async function materialNames({scope,analysis,service,signal,choose}){
  const {folder,named}=analysis;
  const fs=service.ctx.workspaceFiles;
  if(folder && (!valid(folder)||folder.split('/').some(s=>s.startsWith('.'))||
    await realpath(resolve(scope.workspaceRoot,folder))!==resolve(scope.workspaceRoot,folder)))throw Error('请选择项目内的实际文件夹。');
  if(named.some(p=>!office(p) || (folder&&p.includes('/')&&dirname(p)!==folder)))throw Error('材料必须位于本次指定的工作区目录。');
  if(folder && named.length<2){
    const page=await fs.list(scope,workspaceLocation(scope,folder),signal);
    if(page.truncated || page.incomplete)throw Error('文件夹未完整列出，请指定材料。');
    const listed=page.entries.filter(e=>e.type==='file'&&office(e.name)&&!e.name.includes('/')).map(e=>join(folder,e.name)).sort();
    if(named.some(p=>!listed.includes(p.includes('/')?p:join(folder,p))))throw Error('找不到点名的文件，请确认所在文件夹。');
    return listed;
  }
  const selected=[];
  for(const p of named){
    if(p.includes('/')||folder){selected.push(p.includes('/')?p:join(folder,p));continue}
    const result=await fs.search(scope,workspaceLocation(scope,'.'),{query:p,excludedPaths:[],includeHidden:false,respectGitignore:true},signal);
    if(result.incomplete||result.truncated)throw Error('有文件未完整列出，请指定所在文件夹。');
    const available=result.matches.filter(m=>m.type==='file' && office(m.path)&&basename(m.path)===p).map(m=>m.path);
    if(!available.length)throw Error('找不到指定文件「'+p+'」。');
    const j=available.length===1?0:await decide(choose,'要使用哪一份「'+p+'」？',
      available.map((path,i)=>({label:(i+1)+' · '+dirname(path),description:path})),'选择文件');
    selected.push(available[j]);
  }
  return selected;
}

export async function findMaterials(context){
  const {analysis,choose,infer,current}=context;
  const paths=await materialNames(context);
  if(paths.length<2||paths.length>12||new Set(paths).size!==paths.length)
    return stopped('请选择 2 到 12 份不同的相关材料。');
  const documents=paths.map((path,i)=>({id:'D'+(i+1),path}));
  const proposal=await infer('roles',{instruction:analysis.instruction,documents});
  const lookup=id=>documents.find(d=>d.id===id)?.path;
  const {sources,destinations}=proposal;
  const all=[...sources,...destinations];
  if(destinations.length>6 || new Set(all).size!==all.length || all.some(id=>!lookup(id)) ||
    destinations.some(id=>type(lookup(id))==='xlsx'))
    return stopped('无法核对建议的来源和目标，请指定要读取和更新的文件。');
  if(!sources.length || !destinations.length){
    const available=paths.filter(p=>type(p)!=='xlsx');
    if(!available.length)return stopped('没有可对应的报告或演示文稿，未改动明细。');
    const from=paths.filter(p=>available.some(d=>d!==p));
    const askFile=async(question,candidates)=>candidates.length===1?candidates[0]:candidates[await decide(choose,
      question,candidates.map((path,i)=>({label:(i+1)+' · '+basename(path),description:path})),'选择文件')];
    const src=await askFile('还不能确定来源，这次以哪份为准？',from);
    const dst=await askFile('按「'+basename(src)+'」更新哪份文件？',available.filter(p=>p!==src));
    const ok=await decide(choose,'请确认这次同步的方向',[
      {label:'按这个方向同步',description:'读取 '+src+' → 更新 '+dst},
      {label:'暂不修改',description:'保留原件。'}]);
    if(ok!==0)return stopped('未确认同步方向，没有改动文件。');
    if(!current())throw Error('SYNC_TURN_EXPIRED');
    return {sources:[src],destinations:[dst],confirmed:true};
  }
  let confirmed=false;
  const choices=async(id,others,source)=>{
    const candidates=[id,...new Set(others.filter(o=>o!==id&&lookup(o)&&!all.includes(o)&&type(lookup(o))===type(lookup(id))))];
    if(candidates.length===1)return id;
    const index=await decide(choose,source?'发现多个来源，按哪份数据更新？':'有多份可能的目标，要更新哪一份？',
      candidates.map((key,i)=>({label:(i+1)+' · '+basename(lookup(key)),description:lookup(key)})),'选择文件');
    return candidates[index];
  };
  for(const group of [sources,destinations]){
    for(let j=0;j<group.length;j++){
      const id=group[j],path=lookup(id),source=group===sources;
      const alternatives=proposal.alternatives?.find?.(a=>a.chosen===id)?.others;
      const same=documents.filter(d=>!all.includes(d.id)&&type(d.path)===type(path));
      const extra=same.filter(d=>type(path)==='xlsx' || type(path)==='pptx' ||
        (source?/纪要|安排|任务|行动|记录|计划/:/报告|分析|总结|复盘|周报|月报/).test(basename(d.path)));
      const possible=[...(Array.isArray(alternatives)?alternatives:[]),...extra.map(d=>d.id)];
      group[j]=await choices(id,possible,source);
      if(possible.length)confirmed=true;
    }
  }
  const from=sources.map(lookup),to=destinations.map(lookup);
  if(new Set([...from,...to]).size!==all.length)return stopped('来源与目标有重复，本次没有修改文件。');
  const desc='读取 '+from.join('、')+' → 更新 '+to.join('、');
  const named=p=>analysis.named.includes(p)||analysis.named.includes(basename(p));
  const multiple=group=>group.some(p=>!named(p)&&group.filter(f=>type(f)===type(p)).length>1);
  // An inferred role cannot silently reverse the user's own “按 A 更新 B”.
  // Check only adjacent role markers, never language inside the file.
  const stated=p=>{
    const path=analysis.instruction.includes(p)?p:basename(p);
    const i=analysis.instruction.indexOf(path);
    if(i<0)return;
    const left=analysis.instruction.slice(0,i).replace(/[「“《"\s]+$/u,'');
    const right=analysis.instruction.slice(i+path.length).replace(/^[」”》"\s]+/u,'');
    if(/^(?:为准|作为来源|作为依据|作(?:为)?数据源|里的(?:数据|原话|行动))/u.test(right) ||
       /(?:根据|使用|对照|参考|依据|按照|以|按|从|用)$/u.test(left))return 'source';
    if(/(?:更新|更新到|写回|同步至|改写|重写|覆盖|同步到|替换|写入)(?:一下)?$/u.test(left))return 'target';
  };
  const unclear=analysis.confirmDirection || proposal.intent!=='clear' ||
    to.some(p=>stated(p)==='source') || from.some(p=>stated(p)==='target') ||
    analysis.named.some(name=>![...from,...to].some(p=>p===name||basename(p)===name)) ||
    ((multiple(to)||multiple(from))&&!/都要|所有|全部|各份|每份|全部门店|两份|三份|所有相关/u.test(analysis.instruction)) ||
    to.some(p=>/(?:原始|明细|数据源|原件|底稿|归档|模板|只读|备份|历史)/u.test(basename(p))) ||
    to.some(p=>!analysis.named.includes(p)&&!analysis.named.includes(basename(p))&&
      !(type(p)==='pptx'?/PPT|演示|幻灯|汇报|看板/iu:/Word|文档|报告|复盘|简报|周报|月报|总结|分析/iu).test(analysis.instruction)) ||
    !/(?:按|用|参考|根据|以|依据|结合|从|改到|更新到|同步到)/u.test(analysis.instruction);
  if(unclear){
    const decision=await decide(choose,'请确认这次同步的方向',[
      {label:'按这个方向同步',description:desc},
      {label:'暂不修改',description:'保留现状，重新指定来源或目标。'}]);
    if(decision!==0)return stopped('未确认同步方向，没有改动文件。');
    confirmed=true;
  }
  if(!current())throw Error('SYNC_TURN_EXPIRED');
  return {sources:from,destinations:to,confirmed};
}
