import {outcomeLine} from './workspace-recovery.mjs';
import {digest} from './workspace-links.mjs';

// A batch can only replace existing text at fixed live references. The model
// never receives these references, the write permit or the native callbacks.
export function stopped(summary,extra={}) {return {status:'stopped',summary,...extra}}
export async function decide(choose,question,options,header='确认同步方向'){
  const index=await choose?.(question,options,header);
  if(!Number.isInteger(index)||!options[index])throw Object.assign(Error('SYNC_DECISION_REQUIRED'),{
    decision:index===null?stopped('已取消本次同步，没有写入任何文件。'):
      {status:'choose',summary:question+' 本次没有写入文件。',options}
  });
  return index;
}
// DSH can replace a read-mode lease while restoring the tabs of a new
// conversation. Only initial, read-only acquisition can be repeated. No
// inference, decision, plan, save or interrupted write is ever replayed.
async function readBatch(run,files,reconnect=true){
  let selection;
  const call=(action,params={},derived)=>run({action,workspaceId:selection.workspaceId,...params},derived);
  try{
    selection=await run({action:'select',files});
    const live=[];
    for(const [i,file] of selection.files.entries()){
      if(file.clipped || file.records>2000)throw Error('请缩小数据范围，当前内容未能完整读取。');
      const rows=[];
      for(let offset=0;offset<file.records;offset+=50){
        const page=await call('search',{fileId:file.fileId,offset,limit:50});
        rows.push(...page.hits);
      }
      if(rows.length!==file.records)throw Error('来源读取不完整。');
      live.push({...file,relative:files[i].path,rows});
    }
    return {live,call};
  }catch(error){
    if(selection)await call('close');
    if(error.message!=='VIEW_CHANGED. Select the live files again.')throw error;
    if(reconnect)return readBatch(run,files,false);
    return stopped('编辑器仍在切换文档，本次尚未开始写入。请在文件加载完成后再同步。');
  }
}

export async function runBatch({run,files,choose,remember,resolvePlan}){
  const snapshot=await readBatch(run,files);
  if(snapshot.status)return snapshot;
  const {live,call}=snapshot;
  try{
    const prepared=await resolvePlan(live,choose);
    if(prepared.status)return prepared;
    const {recipe,changes,decisions=[],summary='',inference}=prepared;
    const derived=new Map(),targets=[],evidence=[];
    for(const file of live){
      const changesForFile=changes.filter(c=>c.file===file && c.text!==c.row.text);
      if(!changesForFile.length)continue;
      if(file.role!=='target')return stopped('正在查看的来源保持只读。请明确指定要改写的文件，本次未写入。');
      if(changesForFile.length>24 || !['presentation','document'].includes(file.suite))
        throw Error('已超出当前可自动更新的文本范围。');
      const edits=changesForFile.map(({row,text,refs,description,mark})=>{
        if(!file.rows.includes(row)||row.table||row.truncated||row.type==='Group'||
            typeof text!=='string'||!text.trim()||text.length>2000||(!mark&&!refs.length))
          throw Error('目标位置或来源证据无效。');
        const key='linked'+(derived.size+1);
        derived.set(key,mark?{key,value:text,method:'mark',at:row.ref,inputs:[]}:
          {key,value:text,method:'verified',inputs:refs.map(ref=>({ref}))});
        evidence.push({target:file.relative,location:row.label,source:description,after:text});
        return {at:row.ref,text:'{{'+key+'}}'};
      });
      targets.push({fileId:file.fileId,edits});
    }
    const observed=new Map(live.map(f=>[f.relative,f.diskHash]));
    if(!targets.length){
      // A user may have aligned every file by hand before selecting an authority.
      // Recheck the live revisions and disk hashes without creating a save event.
      if(recipe && prepared.rememberMatch){
        await call('search',{limit:1});
        remember(recipe,observed,true);
      }
      return {status:'unchanged',summary:summary||'关联内容已一致，无需写入。',decisions,inference};
    }
    if(derived.size>100)throw Error('请缩小本次同步的范围。');
    // All choices and all evidence must be resolved before the first mutation.
    const plan=await call('plan',{facts:Array.from(derived.keys(),key=>({key})),targets},derived);
    if(recipe)remember(recipe,observed);
    const report=await call('apply',{planId:plan.planId,confirmed:true});
    const receipts=report.targets.map((r,i)=>({...r,role:'target',readOnly:false,
      output:r.status==='saved'?plan.targets[i].edits.map(edit=>edit.text):[]}));
    const sources=live.filter(f=>!targets.some(t=>t.fileId===f.fileId)).map(f=>({path:f.relative,role:'source',readOnly:true}));
    const marked=receipts.filter(r=>r.status==='saved'&&r.output.some(t=>/待核实/u.test(t)))
      .map(r=>live.find(f=>f.fileId===r.fileId).relative);
    const perDocument=receipts.map(r=>outcomeLine(r,live.find(f=>f.fileId===r.fileId).relative)+
      (r.status==='saved'?'（'+r.output.length+' 处）':''));
    const note=marked.length?'本次仅在 '+marked.join('、')+' 中写入了“待核实”标注。':'';
    return {status:report.status,summary:[report.status==='saved'?summary:'同步未全部完成。',...perDocument,note].filter(Boolean).join('\n'),
      sources,targets:receipts,evidence,decisions,inference,error:report.error};
  }catch(e){
    if(e.decision)return e.decision;
    throw e;
  }finally{await call('close')}
}

// Ordinals are used only alongside a content digest and file version. Live
// editor IDs can change each time the same file is opened.
export function textRows(file){
  return file.rows.filter(r=>file.suite==='document'?Number.isInteger(r.location.paragraph)&&!r.table:
    r.location.shapeId!=null && r.type!=='Group' && typeof r.text==='string');
}
export function locate(file,row){
  const {page,paragraph}=row.location;
  return file.suite==='document'?{paragraph}:
    {page,index:textRows(file).filter(r=>r.location.page===page).indexOf(row)};
}
export function atLocation(file,loc){
  const rows=textRows(file);
  return file.suite==='document'?rows.find(r=>r.location.paragraph===loc.paragraph):
    rows.filter(r=>r.location.page===loc.page)[loc.index];
}
export const sameText=(row,hash)=>row && typeof row.text==='string' && !row.truncated && digest(row.text)===hash;
