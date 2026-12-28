import {basename,resolve} from 'node:path';
import {resolveFacts} from '../../../core/src/agent/workspace-facts.mjs';
import {digest,linkOutputs,linkSources} from './workspace-links.mjs';
import {sumInputs} from './workspace-sync.mjs';
import {atLocation,decide,locate,runBatch,sameText,stopped,textRows} from './workspace-batch.mjs';

const amount=/^[¥￥$]?\s*[-+]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?\s*(?:人民币|万元|亿元|元|美元|USD|CNY)?$/iu;
const cut=t=>t.length>70?t.slice(0,68)+'…':t;
function checkValue(row,i){
  if(!row?.text?.trim()||row.truncated||row.table||row.text.length>1000 ||
    (!i && !amount.test(row.text)))throw Error('无法核对关联的金额或行动项，请指定对应位置。');
  return row;
}

async function destinations(file,link,choose){
  const rows=textRows(file);
  const result=[];
  for(const [i,hash] of link.bindings.entries()){
    if(file.suite==='document'){
      const same=rows.filter(r=>sameText(r,hash));
      const row=same.length===1?same[0]:rows.find(r=>r.location.paragraph===i);
      if(result.includes(row))throw Error('无法确认原纪要的段落位置，请重新选择。');
      result.push(checkValue(row,i));
      continue;
    }
    const onPage=rows.filter(r=>r.location.page===link.slide && r.text?.trim() && !result.includes(r));
    const exact=onPage.filter(r=>sameText(r,hash));
    const saved=link.positions?.[i] && atLocation(file,link.positions[i]);
    if(exact.length===1){result.push(checkValue(exact[0],i));continue}
    if(saved && onPage.includes(saved) && (!exact.length||exact.includes(saved))){
      result.push(checkValue(saved,i));continue;
    }
    const candidates=exact.length?exact:onPage.filter(r=>(!i?amount.test(r.text):!amount.test(r.text)));
    if(!candidates.length)throw Error('原来的看板文本框已移动或不可识别，请重新指定。');
    const index=candidates.length===1?0:await decide(choose,'「'+file.name+'」第 '+link.slide+' 页哪一处是'+(i?'行动项':'金额')+'？',
      candidates.map((r,j)=>({label:'文本框 '+(j+1),description:cut(r.text)})),'选择位置');
    result.push(checkValue(candidates[index],i));
  }
  return result;
}

function sourceValues(sources,link){
  const book=sources[0],cells=sumInputs(book,book.rows);
  const first=cells[0].location.address;
  const header=book.rows.find(r=>r.location.address.replace(/\d+$/,'')===first.replace(/\d+$/,''));
  if(digest(JSON.stringify([book.sheets[0].name,first,header.text]))!==link.layout)throw Error('原数据表的列或表头已改变。');
  const defs=[{key:'total',method:'sum',refs:cells.map(r=>r.ref)}];
  if(link.notes){
    const notes=sources[1].rows.filter(r=>r.text?.trim());
    if(notes.length!==1 || notes[0].table || notes[0].truncated)throw Error('原来的行动项已不唯一，请指定段落。');
    defs.push({key:'note',method:'value',refs:[notes[0].ref]});
  }
  const facts=resolveFacts(sources.map(f=>({...f,records:f.rows})),defs);
  return defs.map(({key,refs},i)=>({text:facts.get(key).value+(!i&&link.unit?' '+link.unit.trim():''),
    refs,description:sources[i].relative+' · '+(i?'原文':cells[0].label+':'+cells.at(-1).location.address+' 合计')}));
}

// A presentation or memo may override the displayed total. Never allocate
// that total back to individual spreadsheet rows or mutate the raw notes.
export function syncDirection({run,link,refresh,choose,remember,root}){
  const original=linkSources(link),names=linkOutputs(link);
  const activeIndex=names.findIndex(p=>refresh.active && resolve(root,p)===resolve(root,refresh.active));
  const activeSource=original.findIndex(p=>refresh.active && resolve(root,p)===resolve(root,refresh.active));
  const files=[...original.map(path=>({path,role:'source'})),...names.map((path,i)=>({path,role:refresh.viewOnly&&activeIndex===i?'source':'target'}))];
  return runBatch({run,files,choose,remember,async resolvePlan(live){
    const sources=live.slice(0,original.length),dest=live.slice(original.length);
    const baseline=sourceValues(sources,link);
    const slots=[];
    for(const file of dest)slots.push(await destinations(file,link,choose));
    const overrides={...link.overrides},bindings=[...link.bindings],decisions=[],changes=[];
    const hand=dest.map((f,j)=>f.diskHash!==link.outputs[j]);
    let outward=refresh.outward?activeIndex:-1;
    const unknown=refresh.confirmDirection || (refresh.outward && activeIndex===-1 && activeSource===-1);
    if(unknown){
      const show=rows=>cut(rows.filter((_,i)=>!refresh.dataOnly||!i).map(r=>r.text).join(' · '));
      const values=rows=>JSON.stringify(rows.filter((_,i)=>!refresh.dataOnly||!i).map(r=>r.text));
      const indexes=dest.map((_,j)=>j).filter(j=>dest.length>1 && values(slots[j])!==values(baseline));
      const options=[{label:'按原始资料更新',description:show(baseline)+' · '+original.join('、')+' → '+names.join('、')},
        ...indexes.map(j=>({label:'以'+dest[j].name+'为准',description:show(slots[j])+' → '+dest.filter(d=>d!==dest[j]).map(d=>d.name).join('、')})),
        {label:'暂不修改',description:'保留各文件的现有内容。'}];
      const answer=await decide(choose,'要以哪份文件为准？',options);
      if(answer===options.length-1)return stopped('已保留当前内容，没有写入文件。');
      outward=answer?indexes[answer-1]:-1;
      decisions.push(options[answer].label);
    }
    if(refresh.outward && activeIndex!==-1 && dest.length===1)
      return stopped('这组只关联了一个汇总文件，无法用汇总值反推明细。没有改动任何文件。');
    const approved=new Set();
    for(const [i,base] of baseline.entries()){
      if(refresh.dataOnly && i || refresh.outward && activeSource!==-1 && activeSource!==i)continue;
      const incoming=dest.map((f,j)=>({text:slots[j][i].text,refs:[slots[j][i].ref],description:f.relative+' · '+slots[j][i].label,j}));
      const modified=incoming.filter(v=>digest(v.text)!==bindings[i]);
      const prior=overrides[i],sourceChanged=digest(base.text)!==(prior?.sourceHash??bindings[i]);
      let next=base;
      const ask=async candidates=>{
        const unique=candidates.filter((v,j)=>candidates.findIndex(k=>k.text===v.text)===j);
        if(unique.length===1)return unique[0];
        const index=await decide(choose,(i?'行动项':'金额')+'有不同版本，这次以哪一个为准？',
          unique.map(v=>({label:'以'+(v.j==null?basename(sources[i].relative):dest[v.j].name)+'为准',
            description:cut(v.text)+' · 只更新关联的汇总文件'})));
        decisions.push('采用'+unique[index].description);
        for(const v of modified)approved.add(v.j);
        return unique[index];
      };
      if(unknown){
        // The user has already selected the authority and seen the values.
        next=outward<0?base:incoming[outward];
        for(const v of modified)approved.add(v.j);
      }else if(outward!==-1){
        next=incoming[outward];
        const rival=modified.some(v=>v.j!==outward && v.text!==next.text);
        if(rival || (sourceChanged && next.text!==base.text && modified.length)){
          next=await ask([base,...modified,...incoming]);
        }else if(!modified.length){
          // A request to propagate a memo does not authorize a reverse refresh.
          continue;
        }
      }else if(modified.length || prior){
        if(!modified.length && !sourceChanged){
          next=incoming[prior.index];
        }else{
          // Include a previous accepted override even if it survives in only one file.
          next=await ask([base,...modified,...(prior?incoming:[])]);
        }
      }
      if(!next)throw Error('无法定位原来的版本，请重新选择。');
      if(next.j!=null && next.text!==base.text)overrides[i]={index:next.j,sourceHash:digest(base.text)};
      else delete overrides[i];
      bindings[i]=digest(next.text);
      for(const [j,file] of dest.entries()){
        const row=slots[j][i];
        if(row.text===next.text)continue;
        if(hand[j]&&!approved.has(j)){
          const index=await decide(choose,'「'+file.name+'」有手动修改，如何处理？',[
            {label:'只更新关联位置',description:cut(row.text)+' → '+cut(next.text)+'。保留其他段落和文本框。'},
            {label:'保留当前文件',description:'本次不同步，不写入任何目标。'}],'保留手改');
          if(index===1)return stopped('已保留手动修改，本次未写入。');
          approved.add(j);
        }
        changes.push({file,row,...next});
      }
    }
    if(changes.some(c=>changes.some(d=>c.refs.includes(d.row.ref) || d.file.rows.some(r=>c.refs.includes(r.ref)))))
      return stopped('两份文档各有不同的改动，无法确定统一来源。本次未写入，请指定以哪一份为准。');
    const ppt=dest.findIndex(f=>f.suite==='presentation');
    const positions=ppt<0?undefined:slots[ppt].map(row=>locate(dest[ppt],row));
    const recipe={workbook:link.workbook,notes:link.notes,newDocument:link.newDocument,presentation:link.presentation,
      slide:link.slide,unit:link.unit,layout:link.layout,bindings,positions,overrides};
    const reason=Object.keys(overrides).length?'汇总文件使用已选定的值，该值与原始资料不同，未改动明细。':'';
    const rememberMatch=bindings.some((d,i)=>d!==link.bindings[i]) ||
      JSON.stringify(overrides)!==JSON.stringify(link.overrides??{});
    return {changes,recipe,decisions,rememberMatch,
      summary:changes.length?reason:'所选关联位置已一致，未重复写入。'+reason};
  }});
}
