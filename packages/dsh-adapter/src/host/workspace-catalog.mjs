import {decimalSum} from '../../../core/src/agent/workspace-facts.mjs';
import {digest} from './workspace-links.mjs';
import {textRows} from './workspace-batch.mjs';

// Keep base-10 arithmetic through comparison and percentage rounding. A zero
// or negative baseline has no defensible ordinary percentage growth here.
function decimal(text){
  const [m,exp='0']=String(text).toLowerCase().split('e');
  const [whole,frac='']=m.split('.');
  return {n:BigInt(whole+frac),scale:frac.length-Number(exp)};
}
function fixed(n,scale){
  if(scale<0)return String(n*10n**BigInt(-scale));
  if(!scale)return String(n);
  const raw=String(n<0n?-n:n).padStart(scale+1,'0');
  return (n<0n?'-':'')+raw.slice(0,-scale)+'.'+raw.slice(-scale);
}
function align(a,b){
  const x=decimal(a),y=decimal(b),s=Math.max(x.scale,y.scale);
  return [x.n*10n**BigInt(s-x.scale),y.n*10n**BigInt(s-y.scale),s];
}
const trim=value=>value.includes('.')?value.replace(/0+$/,'').replace(/\.$/,''):value;
function percent(n,d){
  const rounded=(n*10000n+d/2n)/d;
  return !rounded && n>0n?'不足0.01%':trim(fixed(rounded,2))+'%';
}
export function compareValues(current,base,period,unit=''){
  const [a,b,scale]=align(current,base);
  if(a===b)return period+'持平';
  const magnitude=a>b?a-b:b-a;
  const difference=trim(fixed(magnitude,scale));
  return period+(a>b?'增长':'下降')+(b>0n?percent(magnitude,b):difference+unit);
}

const periods=[
  ['year',/上年同期|去年同期|上年同月|去年同月|同期实际|去年|上年|上年度/iu],
  ['prior',/上月|上期|上周|上季(?:度)?|上个月|前期|上个季度|前月|上日|昨日|前一周|previous|prior/iu],
  ['goal',/计划值|预算|目标值?|计划|指标值|target|budget/iu],
  ['current',/本月|当月|本期|当期|本周|当周|本季(?:度)?|本年(?:度)?|今年|当年|今日|本日|最新|当前|实际值?|完成值|current|actual/iu]
];
function header(raw){
  const input=String(raw??'').trim().replace(/\s+/gu,'');
  const unit=input.match(/(万元|亿元|万件|万单|千元|美元|元|件|(?<!订)单|家|人|次|笔|台|套|个|吨|万|%|％|USD|CNY)(?:[)）\]]|$)/iu)?.[1]??'';
  let name=input.replace(/[(（\[][^()（）\[\]]*[)）\]]/gu,s=>unit&&s.includes(unit)?'':s);
  if(unit && name.endsWith(unit) && name!==unit)name=name.slice(0,-unit.length);
  const [role,pattern]=periods.find(([,re])=>re.test(name))??['plain',null];
  const period=pattern?name.match(pattern)[0]:'';
  const label=(pattern?name.replace(pattern,''):name).replace(/^[·:_/：-]+|[·:_/：-]+$/gu,'');
  return {label,period,role,unit};
}
const total=/^(?:合计|小计|总计|汇总|总额|累计|总共|total|subtotal|grand\s*total)[:：]?$/iu;
const unsafe=r=>!r || r.pending || r.truncated || r.error || r.formula || !Number.isFinite(r.number) || /[%％]/.test(labelOf(r));
function consistentPeriods(columns,sheet){
  const periods=new Set(columns.map(r=>r.period).filter(Boolean).map(p=>p.match(/[月周季日年]/u)?.[0]).filter(Boolean));
  if(periods.size>1)throw Error('「'+sheet+'」的本期与上期时间范围不一致，请选择比较周期。');
}
const nonAdditive=/率|占比|均值|平均|单价|客单价|转化|比例|余额率|人均|增幅|排名|名次|日期|编号|编码|序号|代码|月份|年份|季度|工号|ID$|[％%]/iu;
const amountNames=/金额|销售|收入|营收|实收|回款|成本|费用|利润|毛利|订单|件数|销量|数量|支出|流量|访客|单量|发货|产值|成交|退货|进货|出货|营运|库存|预算|revenue|sales|profit|cost|orders|volume/iu;
const groupNames=/门店|分店|店铺|城市|区域|地区|大区|产品|类别|分类|渠道|部门|团队|分区|项目|业务线|分公司|单位|store|region|category|product/iu;
const metricNames=/指标|科目|度量|metric|kpi/iu;
const labelOf=r=>r?.text?.trim()??'';
const plain=value=>typeof value==='number'?trim(decimalSum([value])):String(value);
const refs=list=>[...new Set(list.map(r=>r.ref))];


function table(file,sheet){
  const rows=new Map();
  for(const r of file.rows.filter(r=>r.location.sheet===sheet)){
    const [,col,key]=/^([A-Z]+)([1-9]\d*)$/.exec(r.location.address);
    if(!rows.has(key))rows.set(key,new Map());
    rows.get(key).set(col,r);
  }
  const grid=[...rows.values()].filter(row=>[...row.values()].some(r=>labelOf(r)||Number.isFinite(r.number)));
  const start=grid.findIndex(row=>[...row.values()].filter(r=>labelOf(r) && !Number.isFinite(r.number)).length>=2);
  if(start<0 || start>=grid.length-1)throw Error('无法确定「'+sheet+'」的表头及数据行。');
  const heading=grid[start];
  const labels=[...heading.keys()].filter(c=>labelOf(heading.get(c)));
  const data=grid.slice(start+1);
  if(labels.length<2 || labels.some(c=>heading.get(c).truncated) || new Set(labels.map(c=>labelOf(heading.get(c)))).size!==labels.length)
    throw Error('「'+sheet+'」有重复表头，请明确数据列。');
  const keyCol=labels.find(c=>data.some(row=>labelOf(row.get(c))&&!Number.isFinite(row.get(c)?.number)));
  const groupHeader=labelOf(heading.get(keyCol));
  if(data.some(row=>[...row.values()].some(r=>total.test(labelOf(r)))))throw Error('「'+sheet+'」含小计或汇总行，未重复累计。请指定明细范围。');
  const columns=labels.filter(c=>data.some(row=>Number.isFinite(row.get(c)?.number))).map(c=>({
    c,read:header(labelOf(heading.get(c))),head:heading.get(c),list:data.map(row=>row.get(c))
  }));
  if(!columns.length || columns.some(col=>col.list.some(unsafe)))throw Error('「'+sheet+'」的数值列有空缺、公式或错误，不能可靠复算。');
  return {data,keyCol,groupHeader,columns};
}

function metricEntries(group,add){
  const {label,unit,values,scope=''}=group;
  const live=values.current??values.plain;
  if(!live || !label || !live.refs.length)return;
  const subject=scope+label,value=plain(live.number)+unit;
  const current=subject+'为'+value;
  add('now',subject,current,live.refs,{value,subject,unit});
  for(const [base,period] of [[values.prior,'环比'],[values.year,'同比']]){
    if(!base)continue;
    const direction=compareValues(live.number,base.number,period,unit);
    const inputs=[...live.refs,...base.refs];
    add(period,subject,subject+direction,inputs,{subject,unit});
    add(period+'含金额',subject,current+'，'+direction,inputs,{subject,unit});
  }
  const goal=values.goal;
  if(goal){
    const [a,b,scale]=align(live.number,goal.number);
    if(a>=0n && b>0n){
      const achieved=a>=b;
      const ratio=percent(a,b);
      const gap=trim(fixed(achieved?a-b:b-a,scale));
      const conclusion=a===b?'达到目标':achieved?'超出目标'+gap+unit:'距目标还差'+gap+unit;
      add('达成',subject,subject+'目标达成率为'+ratio+'，'+conclusion,[...live.refs,...goal.refs],{subject,value:ratio,unit:'%'});
    }
  }
}

function sheetCatalog(file,sheet,put){
  const {data,keyCol,groupHeader,columns}=table(file,sheet);
  const labels=data.map(row=>labelOf(row.get(keyCol)));
  const classified=columns.some(c=>c.read.role==='current'||c.read.role==='prior'||c.read.role==='year'||c.read.role==='goal');
  const rowLayout=keyCol && classified && (metricNames.test(groupHeader) || columns.every(c=>!c.read.label || /^(?:值|数|完成|业绩|金额|数据)$/u.test(c.read.label)) && !groupNames.test(groupHeader));
  if(rowLayout){
    if(labels.some(l=>!l) || new Set(labels).size!==labels.length)throw Error('「'+sheet+'」的指标行无法唯一定位。');
    for(const [i,name] of labels.entries()){
      const metric=header(name),values={},units=new Set([metric.unit].filter(Boolean));
      for(const {read,list} of columns){
        if(read.role==='plain' && columns.some(c=>c.read.role==='current'))continue;
        if(values[read.role])throw Error('「'+sheet+'」存在多个同周期指标，请指定表头。');
        if(read.unit)units.add(read.unit);
        values[read.role]={number:list[i].number,refs:[list[i]]};
      }
      consistentPeriods(columns.map(c=>c.read).filter(r=>['current','prior'].includes(r.role)),sheet);
      if(units.size>1 || /[%％]/.test([...units].join('')) || nonAdditive.test(metric.label))continue;
      const unit=[...units][0]??'';
      metricEntries({values,label:metric.label,unit},(mode,label,text,inputs,extra)=>
        put([sheet,'row',name,unit,columns.map(c=>c.read.period),mode],label,text,inputs,extra));
    }
    return;
  }
  const groups=new Map();
  for(const col of columns){
    const {read}=col;
    const label=read.label || (columns.length>=2 && !metricNames.test(groupHeader)?sheet:'');
    if(!label || nonAdditive.test(label+read.unit))continue;
    if(!groups.has(label))groups.set(label,{label,unit:read.unit,values:{},heads:[]});
    const group=groups.get(label);
    if(group.values[read.role] || (group.unit&&read.unit&&group.unit!==read.unit))throw Error('「'+sheet+'」同名指标或单位不唯一。');
    group.unit=group.unit||read.unit;
    group.heads.push(read);
    group.values[read.role]={number:decimalSum(col.list.map(r=>r.number)),refs:col.list,column:col.c};
  }
  for(const group of groups.values()){
    const {label,unit,values}=group;
    const live=values.current??values.plain;
    if(!live || (values.current&&values.plain))continue;
    if(data.length>1 && !amountNames.test(label) && !unit)continue;
    consistentPeriods(group.heads.filter(r=>['current','prior'].includes(r.role)),sheet);
    const basisKey=[unit,groupHeader,group.heads.map(h=>h.period).sort()];
    const putGroup=(mode,key,text,inputs,extra)=>put([sheet,'column',key,basisKey,mode],label,text,inputs,extra);
    metricEntries(group,putGroup);
    if(!keyCol||!groupNames.test(groupHeader)||labels.some(l=>!l)||new Set(labels).size!==labels.length||data.length<2)continue;
    const maximum=Math.max(...live.refs.map(r=>r.number)),minimum=Math.min(...live.refs.map(r=>r.number));
    for(const [kind,n] of [['最高',maximum],['最低',minimum]]){
      const leaders=labels.filter((l,i)=>live.refs[i].number===n);
      if(leaders.length>4)continue;
      const basis=leaders.join('、')+label+(leaders.length>1?'并列':'')+kind+'，'+(leaders.length>1?'均':'')+'为'+plain(n)+unit;
      putGroup(kind,label,basis,[...live.refs,...data.map(r=>r.get(keyCol))],{subject:label,unit});
    }
    if(data.length<=10)for(const [i,item] of labels.entries()){
      const sub=Object.fromEntries(Object.entries(values).map(([key,v])=>[key,{number:v.refs[i].number,refs:[v.refs[i],data[i].get(keyCol)]}]));
      metricEntries({label,unit,values:sub,scope:item},(mode,key,text,inputs,extra)=>
        put([sheet,'item',label,item,basisKey,mode],label,text,inputs,{...extra,detail:item}));
    }
  }
}

export function evidenceCatalog(sources){
  const facts=[];
  for(const file of sources){
    const put=(key,label,text,inputs,extra={})=>{
      if(!inputs.length || text.length>1000)return;
      const cells=inputs.map(r=>r.label);
      const description=file.relative+' · '+(cells.length>6?cells[0]+'…'+cells.at(-1)+'（'+cells.length+'处）':cells.join('、'));
      facts.push({id:'F'+(facts.length+1),key:digest(JSON.stringify([file.relative,...key])),
        label,text,refs:refs(inputs),description,metric:key.at(-1),...extra});
    };
    if(file.suite==='sheet'){
      if(file.clipped||!file.sheets?.length)throw Error('来源未完整读取。');
      for(const sheet of file.sheets)if(file.rows.some(r=>r.location.sheet===sheet.name&&labelOf(r)))sheetCatalog(file,sheet.name,put);
    }else{
      for(const [i,r] of textRows(file).entries()){
        if(!r.text?.trim()||r.truncated||r.text.length>800||r.table||/^(?:heading|标题)\s*\d*$/iu.test(r.style??''))continue;
        const prefix=r.text.match(/^([^：:\n]{1,18})[：:]/u)?.[1];
        const label=prefix||r.label;
        put(['text',r.location.paragraph??i,label,'note'],label,r.text,[r],{note:true,subject:label,tag:prefix});
      }
    }
  }
  if(!facts.length || facts.length>300 || new Set(facts.map(f=>f.key)).size!==facts.length)
    throw Error('无法唯一确认来源指标或范围，请明确表头和数据区域。');
  return facts;
}
