import {resolve} from 'node:path';
import {digest} from './workspace-links.mjs';
import {runBatch,decide,stopped,atLocation,locate,textRows,sameText} from './workspace-batch.mjs';
import {findMaterials} from './workspace-materials.mjs';
import {evidenceCatalog} from './workspace-catalog.mjs';

const causal=/由于|因为|带来|推动|受益|归功|源于|得益|导致|拉动|证明|表明.+有效|显著成效|成效显著|取得成效|奏效|贡献了|主要靠|策略.*(?:成功|有效|成效)|预计|估计|推测|可能|必然|一定会|有望|将会|归因|造成|驱动|原因是|driven by|caused|because|due to|forecast/iu;
const quantitative=/\d|增长|上升|增加|下降|减少|回落|下滑|下跌|持平|达标|未达|超过目标|最高|最低|排名|第一|领先|落后|待填|待更新|待补|同比|环比|提升|减少|上涨|增长率|达成/iu;
const standalone=/^\s*[+¥￥$-]?\s*[\d,.]+\s*(?:亿元|万元|元|美元|%|％|单|件|家|USD|CNY)?\s*$/iu;
const clip=(s,n=80)=>s.length>n?s.slice(0,n-1)+'…':s;
const end=s=>/[。！？.!?]$/u.test(s)?s:s+'。';
const trim=s=>s.replace(/[。；，;,.]+$/u,'');
const label=t=>t.file.name+' · '+t.row.label;
const labels=uses=>[...new Set(uses.map(f=>f.description))].join('；');
const flatten=uses=>[...new Set(uses.flatMap(f=>f.refs))];
const modes=new Set(['direct','uncertain','ambiguous','keep']);
const isAction=text=>/安排|备货|负责|周[一二三四五六日]|落实|截至|跟进|行动|交付|完成|培训|负责人|截止|采购|补货|计划/u.test(text);
function positions(files){
  const list=[];
  for(const file of files)for(const row of textRows(file)){
    if(!row.text?.trim() || row.table || row.truncated || row.text.length>1400)continue;
    const title=/^(?:heading|标题|title)\s*\d*$/iu.test(row.style??'');
    list.push({id:'T'+(list.length+1),file,row,title});
  }
  if(!list.length || list.length>100)throw Error('待更新的段落或文本框无法完整比对，请缩小范围。');
  return list;
}

function render(t,uses,style){
  if(style==='mark')return '原判断待核实。';
  if(style==='reason')return uses[0].label+'变动原因待核实。';
  if(style==='number'){
    if(uses.length!==1 || !uses[0].value)throw Error('无法确定该处数值口径。');
    return uses[0].value;
  }
  const snippet=uses.map(f=>trim(f.text)).join('；');
  if(style==='pending')return (snippet?end(snippet):'')+'原因待核实。';
  return t.file.suite==='document'||/[。！？]$/u.test(t.row.text)?end(snippet):snippet;
}

function matchEvidence(t,facts,uses){
  const prev=t.row.text;
  const candidates=uses.filter(f=>!f.note);
  if(!candidates.length){
    if(uses.length!==1)return false;
    const key=prev.match(/^([^：:\n]{1,18})[：:]/u)?.[1];
    const note=uses[0];
    if(note.tag && key)return note.tag===key;
    if(note.tag && prev.includes(note.tag))return true;
    return isAction(prev) && facts.filter(f=>f.note && isAction(f.text)).length===1;
  }
  if(uses.some(f=>f.note))return false;
  if(standalone.test(prev)){
    const page=textRows(t.file).filter(r=>r.location.page===t.row.location.page).map(r=>r.text).join(' ');
    const scope=[...new Set(facts.filter(f=>!f.note&&page.includes(f.label)).map(f=>f.label))];
    if(uses.length!==1 || scope.length!==1 || !uses[0].value || !page.includes(uses[0].label))return false;
    if(standalone.test(prev) && /[%％]/u.test(prev)!==/[%％]/u.test(uses[0].value))return false;
    // A page with several isolated numbers may use different bases.
    return textRows(t.file).filter(r=>r.location.page===t.row.location.page&&standalone.test(r.text)).length===1;
  }
  if(!quantitative.test(prev))return false;
  const labels=[...new Set(facts.filter(f=>!f.note).map(f=>f.label))];
  const mentioned=labels.filter(l=>prev.includes(l));
  const details=[...new Set(facts.map(f=>f.detail).filter(Boolean))];
  const local=details.filter(name=>prev.includes(name));
  if(local.length && !candidates.some(f=>local.includes(f.detail)) && !/最高|最低|排名|第一|领先|落后/u.test(prev))return false;
  const hasLabel=(f)=>prev.includes(f.label) || (!mentioned.length && f.label.length>=2 &&
    (prev.includes(f.label.replace(/(?:金额|收入|总额|额|量|数)$/u,''))&&f.label.replace(/(?:金额|收入|总额|额|量|数)$/u,'').length>=2));
  if(candidates.some(f=>!hasLabel(f) || (f.detail && !prev.includes(f.detail))))return false;
  if(mentioned.some(l=>!candidates.some(f=>f.label===l)))return false;
  if(/同比/.test(prev) && !candidates.some(f=>/同比/.test(f.text)))return false;
  if(/环比/.test(prev) && !candidates.some(f=>/环比/.test(f.text)))return false;
  if(/达成|目标/.test(prev)&&!candidates.some(f=>/目标/.test(f.text)))return false;
  if(/排名|第一|最高|最低/.test(prev)&&!candidates.some(f=>/最高|最低/.test(f.text)))return false;
  if(/最高|第一|领先/.test(prev)&&!candidates.some(f=>f.metric==='最高'))return false;
  if(/最低|垫底/.test(prev)&&!candidates.some(f=>f.metric==='最低'))return false;
  if(/增长|下降|上升|下滑|增加|减少|持平/.test(prev)&&!candidates.some(f=>/同比|环比/.test(f.text)))return false;
  if(candidates.some(f=>/最高|最低/.test(f.metric))&&!/排名|第一|最高|最低|领先|垫底/.test(prev))return false;
  if(candidates.some(f=>f.metric==='达成')&&!/达标|目标|达成|计划|完成率/.test(prev))return false;
  return true;
}

function validatedProposal(input,list,catalog){
  const ids=new Map(catalog.map(f=>[f.id,f]));
  const items=new Map();
  if(!Array.isArray(input?.items))throw Error('关联判断不完整，没有修改文件。');
  for(const spec of input.items){
    const t=list.find(t=>t.id===spec?.at);
    if(!t || !modes.has(spec.mode)||items.has(t.id))throw Error('模型返回的目标无法验证，未写入。');
    const values=spec.mode==='ambiguous'?spec.choices:spec.use??[];
    if(!Array.isArray(values)||values.length>6||new Set(values).size!==values.length||values.some(id=>!ids.has(id)))
      throw Error('模型引用了未核实的资料，未写入。');
    let uses=values.map(id=>ids.get(id));
    let mode=spec.mode;
    if(mode==='direct' && uses.length===1){
      const f=uses[0];
      const rivals=catalog.filter(c=>c.label===f.label && c.metric===f.metric && c.detail===f.detail && c.text!==f.text);
      if(rivals.length){mode='ambiguous';uses=[f,...rivals]}
    }
    if(t.title)mode='keep';
    if(mode==='direct'&&!uses.length)throw Error('缺少判断依据，未写入。');
    if(mode==='ambiguous' && uses.length<2)mode='uncertain';
    if(causal.test(t.row.text) && !t.title){
      if(mode==='ambiguous')uses=[];
      mode='uncertain';
    }
    if(mode==='keep' && !t.title && quantitative.test(t.row.text) &&
      catalog.some(f=>!f.note && t.row.text.includes(f.label)))mode='uncertain';
    items.set(t.id,{mode,uses});
  }
  // A missing row is never silently treated as evidence that the original is correct.
  for(const t of list)if(!items.has(t.id)){
    if(!t.title && (quantitative.test(t.row.text)||causal.test(t.row.text)||isAction(t.row.text)))
      throw Error('有尚未完成比对的段落或文本框，本次未写入。');
    items.set(t.id,{mode:'keep',uses:[]});
  }
  return items;
}

async function bind(context,source,target,catalog){
  const {analysis,infer,choose}=context;
  const list=positions(target);
  const input={instruction:analysis.instruction,
    facts:catalog.map(f=>({id:f.id,source:f.description,text:f.text,...(f.value&&{value:f.value})})),
    targets:list.map(t=>({id:t.id,file:t.file.relative,slot:t.row.label,text:t.row.text,...(t.title&&{title:true})}))};
  const proposal=await infer('map',input);
  const items=validatedProposal(proposal,list,catalog);
  const bindings=[],changes=[],decisions=[],cache=new Map();
  for(const t of list){
    const {file,row}=t;
    let {mode,uses}=items.get(t.id);
    if(mode==='keep')continue;
    let style=standalone.test(row.text)&&uses[0]?.value?'number':'sentence';
    if(mode==='ambiguous'){
      const key='choices'+trim(row.text)+uses.map(f=>f.id).join(',');
      if(!cache.has(key)){
        const selected=await decide(choose,'「'+clip(row.text,68)+'」应该采用哪个口径？',
          uses.map((f,i)=>({label:(i+1)+' · '+clip(f.text,46),description:clip(f.description,180)})),'选择口径');
        cache.set(key,selected);decisions.push('采用'+uses[selected].text);
      }
      uses=[uses[cache.get(key)]];
      style=standalone.test(row.text)&&uses[0].value?'number':'sentence';
    }else if(mode==='uncertain'){
      const repeated=causal.test(row.text) && uses.length===1 && !uses[0].note &&
        list.some(other=>other.file===file&&other!==t && items.get(other.id)?.mode==='direct' &&
          items.get(other.id).uses.some(f=>f.label===uses[0].label && f.detail===uses[0].detail &&
            (f.key===uses[0].key || (f.metric.includes(uses[0].metric)&&/同比|环比/u.test(uses[0].metric)))));
      const key='uncertain'+JSON.stringify([trim(row.text),repeated,uses.map(f=>f.id)]);
      if(!cache.has(key)){
        const keep={label:'暂时保留原文',description:'跳过这处判断，继续更新其他内容。'};
        const options=repeated?[
          {label:'标记原因待核实',description:render(t,uses,'reason')},keep
        ]:uses.length?[
          {label:'只保留可核实的事实',description:clip(render(t,uses,'sentence'),160)},
          {label:'标记原因待核实',description:clip(render(t,uses,'pending'),160)},
          keep
        ]:[
          {label:'标记判断待核实',description:'将这处缺少依据的判断改为“原判断待核实。”'},
          {label:'暂时保留原文',description:'不动这一处，继续更新其他内容。'}
        ];
        const choice=await decide(choose,label(t)+' 的“'+clip(row.text,100)+'”缺少直接证据，怎么处理？',options,'确认判断');
        cache.set(key,repeated?['reason','keep'][choice]:uses.length?['sentence','pending','keep'][choice]:['mark','keep'][choice]);
        decisions.push(label(t)+' · '+options[choice].label);
      }
      style=cache.get(key);
      if(style==='keep')continue;
      if(style!=='mark'&&!uses.length)throw Error('这处内容缺少来源依据，未写入。');
    }else if(!matchEvidence(t,catalog,uses)){
      const suggested=render(t,uses,style);
      const k='match'+trim(row.text)+'-'+suggested;
      if(!cache.has(k)){
        const selected=await decide(choose,label(t)+' 的“'+clip(row.text,88)+'”是否对应以下资料？',[
          {label:'采用这项更新',description:clip(suggested,140)+' · '+clip(labels(uses),80)},
          {label:'保留这一处',description:'继续处理其他明确的内容。'}],'确认对应关系');
        cache.set(k,selected);decisions.push(selected?'保留'+label(t):'确认'+label(t));
      }
      if(cache.get(k)===1)continue;
    }
    const text=render(t,uses,style),keys=uses.map(f=>f.key);
    if(style!=='mark')bindings.push({target:target.indexOf(file),where:locate(file,row),style,keys,hash:digest(text)});
    changes.push({file,row,text,refs:flatten(uses),mark:style==='mark',description:style==='mark'?'用户选择标记待核实':labels(uses)});
  }
  if(!changes.length)return stopped('没有确认可更新的关联位置，未修改原件。',{decisions});
  if(!bindings.length)return {changes,decisions,summary:'仅标注了待核实的判断。'};
  const recipe={kind:'insight',sources:source.map(f=>f.relative),destinations:target.map(f=>f.relative),
    bindings,layout:digest(JSON.stringify(catalog.filter(f=>!f.detail).map(f=>f.key).sort()))};
  return {changes,recipe,decisions,rememberMatch:true,inference:{method:'session_model',considered:list.length,linked:bindings.length,
    facts:catalog.length},summary:'已核对 '+bindings.length+' 处关联。'+(decisions.length?' 已按选择处理存疑内容。':'')};
}

// Replay stable semantic keys, never stale amounts or the previous model message.
async function refreshInsights(context,source,target,catalog){
  const {link,choose,refresh,root}=context,changes=[],decisions=[];
  const byKey=new Map(catalog.map(f=>[f.key,f]));
  const recipe={...link,bindings:link.bindings.map(b=>({...b}))};
  const located=new Set(),slots=[];
  let rememberMatch=false;
  for(const b of recipe.bindings){
    const file=target[b.target],uses=b.keys.map(k=>byKey.get(k));
    if(!file || !uses.length || uses.some(u=>!u)){
      if(refresh.outward || refresh.dataOnly)
        return stopped('原有字段已变化，无法确认要向其他文件同步的位置。请重新指定来源和目标，本次未改动原件。');
      const action=await decide(choose,'上次关联的指标、单位或行动项已变化，是否重新核对对应关系？',[
        {label:'重新核对这组文件',description:source.map(f=>f.name).join('、')+' → '+target.map(f=>f.name).join('、')},
        {label:'暂不修改',description:'保留所有文件，不使用旧的对应关系。'}
      ],'确认范围');
      if(action)return stopped('未采用旧的对应关系，没有写入文件。');
      return bind({...context,analysis:{instruction:'用户选择重新核对原有文件。将最新数据和行动安排同步到报告及演示中的对应位置。对新增、无法确认的映射和手动改写使用 uncertain。'}},source,target,catalog);
    }
    let row=atLocation(file,b.where);
    if(!sameText(row,b.hash)){
      const original=textRows(file).filter(r=>sameText(r,b.hash));
      if(original.length===1 && !located.has(original[0])){
        row=original[0];b.where=locate(file,row);rememberMatch=true;
      }
    }
    if(!row || located.has(row) || row.truncated || !row.text?.trim())
      return stopped('无法唯一定位原有段落或文本框，请重新指定要更新的位置。没有改动文件。');
    located.add(row);
    if(refresh.dataOnly && uses.some(f=>f.note))continue;
    const t={file,row,b,uses};
    t.expected=render(t,uses,b.style);
    t.hand=!sameText(row,b.hash);
    t.changed=digest(t.expected)!==(b.override??b.hash);
    slots.push(t);
  }
  const matches=f=>refresh.active && resolve(root,refresh.active)===resolve(root,f.relative);
  const fromSource=refresh.outward && source.find(matches);
  let active=refresh.outward && target.find(matches);
  const prompt=refresh.confirmDirection || (refresh.outward && !fromSource && !active);
  if(prompt){
    const options=[{label:'按原始资料更新',description:source.map(f=>f.name).join('、')+' → '+target.map(f=>f.name).join('、')},
      ...target.filter(()=>target.length>1).map(file=>{
        const examples=slots.filter(t=>t.file===file && t.hand).map(t=>t.row.text);
        const peers=target.filter(f=>f!==file).map(f=>f.name).join('、');
        return {label:'以'+file.name+'为准',description:(examples.length?clip(examples.join(' · '),100):'按对应位置')+' → '+peers};
      }),{label:'暂不修改',description:'保留各文件的现有内容。'}];
    const answer=await decide(choose,'这次以哪份资料为准？',options);
    if(answer===options.length-1)return stopped('本次没有写入文件。');
    active=answer?target[answer-1]:undefined;
    decisions.push(options[answer].label);
  }
  const groups=new Map();
  for(const t of slots){
    const key=JSON.stringify([t.b.style,t.b.keys]);
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key).push(t);
  }
  const record=(t,after,refs,description)=>{
    if(after!==t.row.text)changes.push({file:t.file,row:t.row,text:after,refs,description});
    const hash=digest(after),override=after===t.expected?undefined:digest(t.expected);
    if(hash!==t.b.hash || override!==t.b.override)rememberMatch=true;
    t.b.hash=hash;
    if(override)t.b.override=override;
    else delete t.b.override;
  };
  const omitted=[];
  for(const group of groups.values()){
    if(fromSource && !group[0].uses.some(f=>f.refs.some(ref=>fromSource.rows.some(r=>r.ref===ref))))continue;
    const current=active && group.find(t=>t.file===active);
    const uniquePeers=new Set(group.map(t=>t.file)).size===group.length && group.length>1;
    const hand=group.filter(t=>t.hand),rivals=group.filter(t=>t.row.text!==t.expected && (t.hand || t.b.override && t.changed));
    let authority;
    if(active){
      if(!current || !hand.length && !prompt)continue;
      if(!uniquePeers || ['reason','pending'].includes(current.b.style)){
        if(current.hand)omitted.push(label(current));
        continue;
      }
      const conflict=hand.some(t=>t!==current && trim(t.row.text)!==trim(current.row.text)) ||
        (current.changed && current.row.text!==current.expected);
      if(!conflict && !causal.test(current.row.text) && matchEvidence(current,catalog,current.uses))authority=current;
      else if(!rivals.includes(current))rivals.push(current);
    }
    if(!authority && rivals.length){
      const t=rivals[0];
      const candidates=uniquePeers?group.filter((v,j,a)=>v.row.text!==v.expected &&
        a.findIndex(other=>trim(other.row.text)===trim(v.row.text))===j):[];
      const options=[{label:'采用最新来源',description:clip(t.expected,160)+' · '+clip(labels(t.uses),80)},
        ...candidates.map(v=>({label:'以'+v.file.name+'为准',description:clip(v.row.text,150)+' → '+group.filter(u=>u!==v).map(u=>u.file.name).join('、')})),
        {label:'保留手改内容',description:clip(t.row.text,115)+' · 不向其他文件传播手改，继续更新其余位置。'}];
      const choice=await decide(choose,label(t)+' 的现有内容与来源不一致，这次如何同步？',options,'确认手改');
      decisions.push(options[choice].label+' · '+label(t));
      if(choice===options.length-1){
        for(const v of group)if(rivals.includes(v))record(v,v.row.text,[],null);
        if(active)continue;
        for(const v of group)if(!rivals.includes(v) && (!v.b.override||v.changed))
          record(v,v.expected,flatten(v.uses),labels(v.uses));
        continue;
      }
      if(choice)authority=candidates[choice-1];
    }
    for(const t of group){
      if(authority){
        record(t,authority.row.text,[authority.row.ref],label(authority));
      }else if(!t.b.override || t.hand || t.changed || rivals.length){
        record(t,t.expected,flatten(t.uses),labels(t.uses));
      }
    }
  }
  if(omitted.length){
    if(!changes.length)return stopped('没有找到一一对应的目标。请指定要接收这些改动的位置：'+omitted.join('、')+'。未改动文件。');
    const action=await decide(choose,'部分改动没有唯一的同步位置，是否只更新其余明确的内容？',[
      {label:'只更新明确的内容',description:'保留 '+omitted.join('、')},
      {label:'暂不修改',description:'所有文件保持原样。'}
    ],'确认范围');
    if(action)return stopped('没有写入文件。');
    decisions.push('未传播 '+omitted.join('、'));
  }
  if(changes.some(c=>changes.some(d=>d.file.rows.some(r=>c.refs.includes(r.ref)))))
    return stopped('两份文件都包含对方要用的手改内容。请分别指定以哪一份为准，本次未写入。');
  const overridden=slots.filter(t=>t.b.override);
  const summary=overridden.length?(changes.length?'':'本次没有重复写入。')+
    '按上次或本次选择保留了手改内容，原始资料中对应位置的值不同，未改动原始资料。':
    active?(changes.length?'已按选择同步汇总文档，原始明细未改动。':'当前关联位置没有需要传播的改动，原始明细未改动。'):'';
  return {changes,recipe,decisions,rememberMatch,summary,inference:{method:'verified_mapping',linked:slots.length}};
}

export async function syncInsights(context){
  try{
    const material=context.link??await findMaterials(context);
    if(material.status)return material;
    const {sources,destinations}=material;
    const files=[...sources.map(path=>({path,role:'source'})),...destinations.map(path=>({path,role:context.refresh?.viewOnly &&
      resolve(context.root,context.refresh.active)===resolve(context.root,path)?'source':'target'}))];
    return await runBatch({...context,files,async resolvePlan(live){
      const from=live.slice(0,sources.length),to=live.slice(sources.length);
      const catalog=evidenceCatalog(from);
      if(context.link)return refreshInsights(context,from,to,catalog);
      return bind(context,from,to,catalog);
    }});
  }catch(e){
    if(e.decision)return e.decision;
    throw e;
  }
}
