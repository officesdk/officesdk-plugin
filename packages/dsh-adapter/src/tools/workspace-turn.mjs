// Give a recognized sync request one native path to resolve ambiguous filenames.
// The host still checks the complete, current user message before it writes.
export function syncIntent(text) {
  if (/office[-\s]?qa\b|质检|质量检查|仅预览|先预览|不要保存|不保存|不修改|不要改动目标|do not save|preview only/i.test(text))
    return false;
  const files=text.match(/\.(?:xlsx|pptx|docx)\b/gi)??[];
  const count=ext=>files.filter(f=>f.toLowerCase()===ext).length;
  return count('.xlsx')===1 && count('.pptx')===1 && count('.docx')<=2 &&
    /合计|总额|加总|求和|汇总|sum\b|total\b/i.test(text) &&
    /替换|换成|改为|换为|填到|填入|填进|放到|写入|replace\b/i.test(text) && /保存|save\b/i.test(text);
}

// Strip only a single, exact native editor attachment. Never discard an
// instruction, selection or prohibition appearing after the user's first line.
function instructionOf(text){
  const clean=text.trim();
  const suffix=/\r?\n\r?\n> (编辑目标：|Editing target: |查看来源：|Viewing source: )([^\r\n]+\.(?:docx|pptx|xlsx))$/iu.exec(clean);
  return {text:suffix?clean.slice(0,suffix.index).trim():clean,active:suffix?.[2],viewOnly:!!suffix&&/^(?:查看来源|Viewing source)/u.test(suffix[1])};
}
export function refreshIntent(raw) {
  const {text,active,viewOnly}=instructionOf(raw);
  if(!text || text.length>320 || noWrite.test(text)||manual.test(text)||/[?？\n]/u.test(text))return;
  const prefix=text.replace(/^(?:请|麻烦)?(?:你)?(?:帮我|帮忙)?\s*/u,'').replace(/(?:吧|一下)?[。！!]?$/u,'').replace(/[,，]?\s*(?:并|然后|直接)?(?:保存原文件|保存原件|保存好|保存)$/u,'')
    .replace(/(同步|更新)下(?=其[他它]|其余|别的|相关|关联)/u,'$1一下')
    .replace(/(其[他它]|其余|别的)的(?=相关|关联|对应)/u,'$1')
    .replace('相关联的','关联的');
  if(/^(?:(?:撤回|撤销|撤消|回退|还原)(?:上次|上一次|刚才|这次)(?:的)?(?:跨文件|文档|文件)?同步(?:操作|修改)?|(?:恢复|回退|还原)到(?:上次|刚才|这次)同步前|处理上次未完成的同步)$/u.test(prefix))
    return {recover:true};
  const directed={active,outward:true,...(viewOnly&&{viewOnly:true}),dataOnly:/数据|数值|金额|数字/u.test(prefix)&&!/内容|安排|事项|行动/u.test(prefix)};
  const m=prefix.match(/^(?:把[「“]([^「」“”\n]{1,180})[」”]\s*)?(?:同步(?:更新)?|更新关联(?:文档|文件))(?:一下)?(?:\s*[「“]([^「」“”\n]{1,180})[」”])?$/u);
  if(m && !(m[1] && m[2]))return {selector:m[1]||m[2],active};
  const outward=/^(?:(?:以|按|根据)(?:这份|当前|刚改的)(?:文档|文件|内容|数据|数值|纪要)?(?:为准)?[，, ]*)?(?:(?:把|将)(?:这次的?|刚才的?|刚改的|当前的?|这份)?(?:修改|更改|数据|内容|数字|金额|改动|变化)(?:也|都)?(?:同步|更新)(?:一下)?(?:到|至|给)|(?:同步|更新)(?:一下)?(?:到|至|给)?)(?:其[他它]|其余|别的|另外的)(?:所有)?(?:相关|关联|对应|联动|配套)?(?:的)?(?:文档|文件|材料|资料|报告|看板|PPT)(?:中|里|上)?(?:的?(?:数据|内容|数字|数值|金额|修改|改动))?(?:也|都)?(?:并保存|并保存好|保存)?$/iu;
  if(outward.test(prefix))return directed;
  if(/^(?:把|将)?(?:其[他它]|其余|别的)(?:相关|关联|对应)?(?:的)?(?:文档|文件|材料)(?:的?(?:数据|内容|数字|金额))?(?:也|都)?(?:同步|更新)(?:一下)?$/u.test(prefix))return directed;
  if(/^(?:同步|更新)(?:一下)?(?:所有|这些|相关|关联|对应|配套)(?:的)?(?:文档|文件|材料)(?:的?(?:数据|内容))?$/u.test(prefix))return {active,dataOnly:directed.dataOnly};
  if(/^(?:把|将)?(?:当前|这份|这里|刚刚?|刚才)(?:的|改过的|改好的)?(?:纪要|文档|文件|报告|数据|数值|金额|数字|内容|修改|改动)(?:里|中|的)*(?:数据|金额|数字|改动|内容)?(?:也|都)?(?:同步|更新)(?:一下)?(?:给|到|至)(?:其他|其它|另外|其余)?(?:有关|关联|相关|对应|配套)(?:的)?(?:材料|文件|文档|报告|看板|PPT)(?:上|里|中|去)?$/iu.test(prefix))return directed;
  // An underspecified request can select a saved link, but cannot choose its
  // direction. It has no file discovery or generic editor privileges.
  if(/^(?:把|将)?(?:这组|其[他它]|其他几个|关联的?|相关的?|对应的?|之前的|上次的|刚才的|这几个|这几份)?(?:几份|几个|的|所有|相关|关联|其他)*(?:材料|资料|数据|文件|文档|报告|看板)(?:里|的|数据|内容|也|全部|都|一起|再|统一|重新|顺便|给我|帮我)*(?:同步|同步更新|更新同步)(?:下|一遍|一轮|好|一下)?$/u.test(prefix) ||
    /^(?:重新|再|一起|都|顺便|统一)?同步(?:更新)?(?:一下|下|一遍|一轮)?(?:这些|相关|关联|所有|之前|这组|各个|全部)?(?:的)?(?:文件|资料|材料|报告|文档)?(?:的)?(?:数据|内容|改动)?$/u.test(prefix))
    return {active,confirmDirection:true,dataOnly:directed.dataOnly};
}

// Only remove an instruction prefix at a real token boundary. A quoted
// filename is always literal, including verbs, spaces and punctuation.
function bareName(value){
  const name=value.replace(/^(?:麻烦|请)?(?:你)?(?:帮我|帮忙)?(?:再|并|以及|同时|还有)?(?:根据|按照|参照|参考|使用|结合|基于|利用|依据|来自|取自|对照|按|从|用|以|在|把|将|跟|与|和|及|到)?(?:同步更新到|同步更新|同步到|更新到|更新|同步|改写|修改|写入|填到|修订)?(?:一下)?/u,'');
  return name && !name.startsWith('.')?name:value;
}

// A model can interpret a relationship, never grant itself a new directory,
// write permission, or permission to override "show me first".
export function analysisIntent(raw){
  const {text}=instructionOf(raw);
  if(!text || noWrite.test(text)||manual.test(text)||
    /[?？]|如何|怎么|示例|假设|能不能|是否|请问|待授权|只读|先不|暂不|不要|别改|别动|不准|等我|禁止|勿|仅看|先给|先说|不写|先确认|先问|不动|不改|预览|另存|副本|创建|新建|生成一份|制作一份|再整理一份|做一份|只看|只分析|仅分析|导出|发送|上传|删除|移动|重命名|演示一下|只做|仅做|只需解释|只想|能否|可不可以|不要执行|不要操作/iu.test(text))return;
  if(!/更新|同步|刷新|改写|重写|替换|修订/u.test(text) || !/同步|保存|写回|直接更新|改好/u.test(text))return;
  if(/上传|下载|云端|共享|云盘|网盘|远程|备份|收藏|讲讲|解释|举例|仅供|同步盘|暂时不|先列|先展示|无需写入|无需保存|让我决定|等我同意/u.test(text))return;
  const hasRoles=/数据|明细|台账|业绩|统计|经营|销售|报表|Excel|\.xlsx|表格|工作簿|\.docx|会议纪要/iu.test(text) &&
    /报告|复盘|周报|月报|汇报|总结|分析|文档|简报|看板|演示|材料|Word|PPT|\.docx|\.pptx/iu.test(text);
  if(!hasRoles && !/同步/u.test(text))return;
  const quoted=[...text.matchAll(/[「“《"]([^「」“”《》"\n]+)[」”》"]/gu)];
  const named=quoted.map(m=>m[1]).filter(p=>/\.(?:xlsx|pptx|docx)$/iu.test(p));
  // Also accept bare file names where the verb provides a clear boundary.
  const residual=quoted.reduce((s,m)=>s.replace(m[0],' '),text);
  for(const m of residual.matchAll(/([^\s，。；、：,;!?！?「」“”《》]+?\.(?:docx|xlsx|pptx))(?=$|[^a-z0-9_.])/giu))named.push(bareName(m[1]));
  const folders=quoted.filter(m=>!/\.(?:xlsx|docx|pptx)$/iu.test(m[1]) &&
    /^(?:这个|的)?(?:文件夹|目录|项目|[里面中下])/u.test(text.slice(m.index+m[0].length))).map(m=>m[1]);
  if(!folders.length){
    const matches=[...residual.matchAll(/([\p{L}\d_/-]{1,100})(?:文件夹|目录)(?=里|中|内|下|的|\s|[，。,]|$)/gu)];
    for(const m of matches)folders.push(bareName(m[1]));
  }
  if(folders.length>1 || (!folders.length && named.length<2))return;
  if((text.match(fileTypes)??[]).length!==named.length)return;
  if(syncIntent(text) && !/趋势|结论|分析|原因|同比|环比|达成|多列|多页|各项|各门店|排名|业绩|变化|多个|改写|重写/u.test(text))return;
  return {instruction:text,folder:folders[0],named:[...new Set(named)],confirmDirection:!hasRoles};
}

export function initialSync(text,args) {
  // Some models append a local currency even when the user specified no unit.
  // Keep the calculated amount bare. Explicit currencies still go through syncMode.
  if(args.unit==='元' && !/元|人民币|USD|CNY|RMB|[¥￥$]|单位/iu.test(text))args={...args,unit:''};
  // Recover only explicit conventional placeholders omitted by the model.
  if(args.presentation && /[“「"']待汇总[”」"']/u.test(text) &&
     (!args.notes || /[“「"']待同步[”」"']/u.test(text))){
    args={...args,oldTotalText:args.oldTotalText||'待汇总',
      ...(args.notes&&{oldNoteText:args.oldNoteText||'待同步'})};
  }
  // Only the two conventional, unique first-page slots can be inferred.
  if(!args.presentation || !/填到|填入|写入|放到|填进/u.test(text) ||
    /第.{1,5}页|替换|换成|改为|覆盖|占位|待汇总|待同步|[“”"']/u.test(text))return args;
  return {...args,oldTotalText:'待汇总',...(args.notes && {oldNoteText:'待同步'})};
}

export function workspaceTurn(ctx) {
  const turns=new Map(),requests=new Map();
  function clear(agent) {
    requests.delete(agent);
    const scoped=turns.get(agent);
    if (!scoped) return;
    turns.delete(agent);
    scoped.release();
  }
  ctx.on?.('agent/status',({agent,status})=>{if (status==='idle') clear(agent)});
  ctx.effect?.(()=>()=>{for (const agent of requests.keys()) clear(agent)});
  ctx.on?.('agent/inbox/claimed',({agent,message})=>{
    if (message?.source?.kind!=='user') return;
    clear(agent);
    if (agent.session?.header?.origin==='side' || agent.session?.id?.startsWith('im-'))return;
    const raw=(message.content??[]).filter(c=>c.type==='text').map(c=>c.text).join('\n');
    const {text}=instructionOf(raw);
    const refresh=refreshIntent(raw);
    const analysis=refresh?undefined:analysisIntent(raw);
    const request={text,refresh,analysis,current:()=>requests.get(agent)===request};
    requests.set(agent,request);
    const local=agent.model?.current?.()?.provider==='office-mlx';
    const direct=syncIntent(text) && !manual.test(text) && !noWrite.test(text) &&
      !/如何|怎么|能不能|举例|假设|示例|模仿|提示词|[?？]|先确认|制作图表|画图|导出|发送|上传|还有其他|多列|对比|按地区|每个|分别统计/u.test(text);
    if(!agent.ctx?.tools?.restrict || !(refresh || analysis || direct || (local && syncIntent(text))))return;
    try {
      const tools=agent.ctx.tools;
      const release=tools.restrict({allow:['skill','office_workspace']});
      turns.set(agent,{text,refresh,analysis,direct,release});
    } catch { /* Older hosts use their normal tool catalog. */ }
  });
  const focused=agent=>turns.get(agent);
  focused.request=agent=>requests.get(agent);
  return focused;
}

export function verifySyncRequest(text,args) {
  const mismatch=()=>{ throw Error('SYNC_REQUEST_MISMATCH 请核对原话中的目录、所有文件名、被替换的两个旧词以及单位。') };
  const paths=[args.workbook,args.notes,args.presentation,args.newDocument].filter(Boolean);
  if (new Set(paths).size!==paths.length || paths.length!==(text.match(/\.(?:xlsx|pptx|docx)\b/gi)??[]).length ||
      !args.presentation || (args.newDocument && !/新建|生成|创建|create|new\b/i.test(text))) mismatch();
  for (const path of paths) {
    const p=path.replace(/^\.\//,'');
    if (p.split('/').includes('..') || !text.includes(p)) mismatch();
    if (!p.includes('/') && text.includes('/'+p) && (!args.folder || !text.includes(args.folder+'/'+p))) mismatch();
  }
  if (args.folder && !text.includes(args.folder)) mismatch();
  if (args.notes && args.newDocument && args.notes===args.newDocument) mismatch();
  if (args.newDocument && !/(?:新建|生成|创建|create|new\b)/i.test(text.split(args.newDocument)[0])) mismatch();
  for (const word of [args.oldTotalText,...(args.notes?[args.oldNoteText]:[])]) if (!word || !text.includes(word)) mismatch();
  if (/美元|\bUSD\b/i.test(text) && args.unit!=='USD') mismatch();
}

// Only the real, current user message can authorize this deterministic recipe.
// A generated plan, tool argument, previous message or document is not permission.
const noWrite=/只(?:读检查|检查|看|预览|做预览|给方案)|仅(?:检查|预览|展示|分析)|(?:先不|不要|不用|不必|不需要|无需|不得|禁止|暂不|(?<!分)别|不允许|勿|不能|不)(?:直接|自动|实际|立即|立刻|先)?(?:写入|保存|同步|更新|替换|覆盖|创建|新建|改动|修改)|不落盘|不要执行|先不操作|先别动|别执行|禁止操作|只读模式|preview only|read[ -]only mode|do not (?:write|apply|save|update)|don['’]t (?:save|write)/iu;
const manual=/先(?:看|给我看|预览|审阅|确认|过目|看看|征得同意)|逐(?:份|一|个|项).{0,8}(?:确认|检查|审阅|同意)|等我|让我(?:先|手动)?确认|确认(?:后|再)|手动(?:应用|保存|确认)|写入前.{0,6}确认|保存前.{0,6}确认|征求|审批|ask (?:me|first)|before (?:writing|saving)|review (?:first|each)/iu;
const fileTypes=/\.(?:docx|xlsx|pptx)\b/giu;
function mentioned(text,path,folder) {
  if (!path || path.startsWith('/') || /[\\\x00-\x1f]/.test(path) || path.split('/').some(s=>!s||s==='.'||s==='..')) return false;
  // Do not accept a suffix ("x.xlsx" in "other/x.xlsx") for a different file.
  const exact=p=>{
    const i=text.indexOf(p);
    if(i<0)return false;
    const left=text.slice(0,i),right=text.slice(i+p.length);
    // A quoted Chinese filename may have another valid filename as a suffix.
    if(/[「“《][^」”》\n]+$/u.test(left) || /^\.[A-Za-z0-9]+/u.test(right))return false;
    return !/[A-Za-z0-9._/\\-]$/.test(left) && !/^[A-Za-z0-9_/\\-]/.test(right);
  };
  if(exact(path))return true;
  if(!folder || !path.startsWith(folder+'/'))return false;
  return exact(path.slice(folder.length+1)) &&
    (text.includes(folder+'/')||text.includes(folder+'」')||text.includes(folder+'”')||
     text.includes(folder+' 文件夹')||text.includes(folder+'目录'));
}
export function syncMode(text,args) {
  if(!text)return 'review';
  // An instruction to leave the two *sources* alone does not restrict the requested targets.
  const intent=text.replace(/(?:不要|禁止|不得|不)(?:改动|修改|写入|覆盖)(?:两份|任何)?(?:只读)?(?:源文件|来源文件|来源|原始资料)/gu,'来源只读')
    .replace(/(?:不需要|不要|无需|不用|免去)(?:我|再|我再|用户|逐份|手动|点击|点|逐个|一一|任何|弹窗|让|每次)*(?:确认|审批|[「“]?应用[」”]?)/gu,'直接执行');
  if(noWrite.test(intent))throw Error('PREVIEW_ONLY 本轮未授权写入，不执行 sync。');
  if(manual.test(intent))return 'review';
  if(!/保存|落盘|save\b/iu.test(intent)||!/求和|汇总|合计|总额|加总|sum\b|total\b/iu.test(intent))return 'review';
  if(/如何|怎么|能不能|举例|假设|示例|模仿|提示词|只读模式|[?？]|待授权|不要执行|不要操作|等.{0,6}授权/iu.test(intent))return 'review';
  const {workbook,notes,presentation,newDocument,oldTotalText,oldNoteText,unit='',slide=1,folder}=args;
  const list=[workbook,notes,presentation,newDocument].filter(Boolean);
  const mismatch=()=>{throw Error('SYNC_REQUEST_MISMATCH 请核对用户点名的来源、目标、页码、占位文字及单位。')};
  if(!workbook||!(newDocument||presentation)||new Set(list).size!==list.length||
    list.some(name=>!mentioned(text,name,folder))||list.length!==(text.match(fileTypes)||[]).length)mismatch();
  if(newDocument){
    const name=text.includes(newDocument)?newDocument:newDocument.split('/').at(-1);
    if(!/(?:新建|新生成|创建|生成|整理一份|做一份|create\b|new\b)[^。；，,!?！？\n]{0,45}$/iu.test(text.slice(0,text.indexOf(name))))mismatch();
  }
  if(presentation){
    if(!/替换|换成|改为|换为|更新|填入|填到|填进|放到|写入|同步|replace\b|update\b/iu.test(intent))return 'review';
    const pageNumber=s=>{
      if(/^\d+$/u.test(s))return Number(s);
      const digit=c=>'零一二三四五六七八九'.indexOf(c);
      if(s.length===1 && s!=='十')return digit(s);
      if(!/^[一二三四五六七八九]?十[一二三四五六七八九]?$/u.test(s))return NaN;
      const [tens,units]=s.split('十');
      return (tens?digit(tens):1)*10+(units?digit(units):0);
    };
    const pages=[...text.matchAll(/(?:第\s*([0-9一二三四五六七八九十百]+)\s*页|slide\s+([0-9]+))/giu)].map(m=>pageNumber(m[1]||m[2]));
    if(!Number.isSafeInteger(slide)||slide<1||(!pages.length?slide!==1:pages.some(page=>page!==slide)))mismatch();
    const expected=notes?[oldTotalText,oldNoteText]:[oldTotalText];
    const contents=list.reduce((rest,name)=>rest.replaceAll(name,' '),text);
    function namedReplacement(s) {
      if(!s || s.trim()!==s || s.length>160)return false;
      if([['“','”'],['「','」'],['"','"'],["'","'"],['《','》']].some(([l,r])=>contents.includes(l+s+r)))return true;
      // Permit an unquoted placeholder next to its replacement verb, not a
      // substring taken from a filename, an amount or an unrelated sentence.
      const idx=contents.indexOf(s);
      if(idx<0)return false;
      return /(?:替换|更新|覆盖|replace)\s*$/iu.test(contents.slice(0,idx)) ||
        /^\s*(?:替换|换成|改为|换为|改成|更新为|with\b)/iu.test(contents.slice(idx+s.length));
    }
    if(!expected.every(namedReplacement)){
      const implicit=initialSync(text,{presentation,notes});
      if(implicit.oldTotalText!==oldTotalText || (notes && implicit.oldNoteText!==oldNoteText))mismatch();
    }
    // Do not allow the model to exchange the two substitution roles.
    if(notes && (/行动|备注|待同步|安排|待办|note|action/i.test(oldTotalText)||
       /金额|销售额|合计|待汇总|总计|total|amount/i.test(oldNoteText)))mismatch();
  }
  const currency=/美元|\bUSD\b/i.test(text)?'USD':/人民币|(?:单位.{0,6}|金额.{0,4})元|“元”|「元」/u.test(text)?'元':undefined;
  if(currency && unit.trim()!==currency)mismatch();
  if(unit.trim() && !text.includes(unit.trim()) && unit.trim()!==currency)mismatch();
  return 'user_request';
}
