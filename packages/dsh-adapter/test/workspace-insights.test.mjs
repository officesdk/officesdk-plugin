import test from 'node:test';
import assert from 'node:assert/strict';
import {basename,resolve} from 'node:path';
import {analysisIntent,refreshIntent,workspaceTurn} from '../src/tools/workspace-turn.mjs';
import {registerOfficeWorkspace} from '../src/tools/office-workspace.mjs';
import {inferLinks} from '../src/tools/workspace-inference.mjs';
import {findMaterials} from '../src/host/workspace-materials.mjs';
import {syncInsights} from '../src/host/workspace-insights.mjs';
import {digest} from '../src/host/workspace-links.mjs';
import {evidenceCatalog,compareValues} from '../src/host/workspace-catalog.mjs';
import {syncDirection} from '../src/host/workspace-direction.mjs';
import {prepareEdits} from '../../core/src/agent/workspace-facts.mjs';

const instruction='按照「江海月报」文件夹里最新的经营数据和会议纪要，帮我把月度经营分析和汇报 PPT 同步更新一下。数字、经营结论和行动安排都要对得上，直接保存原文件。';
const outgoing='同步一下其他相关文档的数据';
const root='/local';
const lines=[
  ['门店','上月销售额（万元）','本月销售额（万元）','销售额目标（万元）','上月回款额（万元）','本月回款额（万元）'],
  ['江汉路店',420,380,400,290,310],['东湖店',360,300,350,240,270],['光谷店',220,240,250,170,190]
];
function grid(values){
  const rows=[];
  values.forEach((row,i)=>row.forEach((val,j)=>{
    const address=String.fromCharCode(65+j)+(i+1);
    rows.push({ref:'cell'+address,text:String(val),label:'销售!'+address,location:{sheet:'销售',address},
      ...(typeof val==='number'&&{number:val})});
  }));
  return {rows,suite:'sheet',sheets:[{name:'销售'}],relative:'数据.xlsx'};
}
function textFile(relative,values){
  const slide=relative.endsWith('pptx');
  const rows=values.map((text,i)=>({ref:relative+i,text,label:slide?'第'+(i+1)+'项':'¶'+(i+1),
    location:slide?{page:1,slideId:'s1',shapeId:'changed'+i}:{paragraph:i}}));
  const data=slide?{slides:[{id:'s1',shapes:rows.map(r=>({id:r.location.shapeId,text:r.text,canSetText:true,kind:'text'}))}]}:
    {paragraphs:values.map(text=>({text}))};
  return {relative,suite:slide?'presentation':'document',rows,data};
}
function sample(files,answers=[]){
  const live=files.map((f,i)=>({...f,name:basename(f.relative),fileId:'file'+i,path:resolve(root,f.relative),
    diskHash:f.diskHash??digest(f.relative)}));
  const calls=[],questions=[],changes=[];
  let saved,planned;
  const choose=async(question,options,header)=>{
    assert(!calls.includes('apply'));
    questions.push({question,options,header});
    if(!answers.length)return;
    const value=answers.shift();
    if(typeof value!=='string')return value;
    const at=options.findIndex(o=>o.label===value);
    assert(at>=0,JSON.stringify({value,options}));
    return at;
  };
  const run=async(p,derived)=>{
    calls.push(p.action);
    if(p.action==='select'){
      assert.deepEqual(p.files.map(f=>f.path),live.map(f=>f.relative));
      return {workspaceId:'w',files:live.map((f,i)=>({...f,role:p.files[i].role,records:f.rows.length}))};
    }
    if(p.action==='search'){
      if(!p.fileId)return {hits:[]};
      const rows=live.find(f=>f.fileId===p.fileId).rows;
      return {hits:rows.slice(p.offset,p.offset+p.limit)};
    }
    if(p.action==='plan'){
      assert(derived instanceof Map);
      const from=new Set(live.filter(f=>!p.targets.some(t=>t.fileId===f.fileId)).flatMap(f=>f.rows.map(r=>r.ref)));
      for(const fact of derived.values()){
        if(fact.method==='mark'){assert.equal(fact.value,'原判断待核实。');assert.equal(fact.inputs.length,0)}
        else assert(fact.inputs.length && fact.inputs.every(i=>from.has(i.ref)));
      }
      planned=p.targets.map(t=>{
        const f=live.find(f=>f.fileId===t.fileId);
        const plan=prepareEdits({...f,role:'target',writable:true,records:f.rows},t.edits,derived);
        changes.push({file:f.relative,texts:plan.ops.map(o=>o.text)});
        return {fileId:t.fileId,path:f.path,edits:plan.preview};
      });
      return {planId:'p',targets:planned};
    }
    if(p.action==='apply'){
      assert(planned && p.confirmed);
      return {status:'saved',targets:planned.map(t=>({fileId:t.fileId,path:t.path,status:'saved',diskHash:digest(t.path)}))};
    }
    assert.equal(p.action,'close');
  };
  return {ctx:{run,choose,root,current:()=>true,remember:(recipe,observed,matched)=>{
    saved={recipe,observed,matched};
  }},calls,questions,changes,saved:()=>saved};
}

function memo({base=32140.75,word='20000',ppt='32140.75',prior,answers=[],refresh={active:'/local/周会纪要.docx',outward:true,dataOnly:true},note='周五备货。',handNote}={}){
  const doc=textFile('周会纪要.docx',[word,handNote??note]),deck=textFile('周会看板.pptx',[ppt,note]);
  const link={workbook:'数据.xlsx',notes:'晨会行动.docx',newDocument:doc.relative,presentation:deck.relative,
    unit:'',slide:1,layout:digest(JSON.stringify(['销售','B2','销售额'])),
    bindings:[digest(prior??'32140.75'),digest(note)],outputs:[digest(deck.relative),digest('old')],
    ...(prior&&{overrides:{0:{index:1,sourceHash:digest('32140.75')}}})};
  const lab=sample([grid([['门店','销售额'],['门店一',base]]),textFile(link.notes,[note]),deck,doc],answers);
  return {...lab,go:()=>syncDirection({...lab.ctx,link,refresh})};
}

test('a directed sync from the active memo does not become a generic apply',async()=>{
  const raw=outgoing+'\n\n> 编辑目标：/local/周会纪要.docx';
  assert.deepEqual(refreshIntent(raw),{active:'/local/周会纪要.docx',outward:true,dataOnly:true});
  for(const s of ['把刚才的修改同步到其他相关文件','以这份纪要为准，同步一下其他相关文档的数据','其他相关文档的数据也同步一下','同步一下其他相关文档的数据并保存'])
    assert(refreshIntent(s)?.outward,s);
  assert.equal(refreshIntent('同步一下这些资料')?.confirmDirection,true);
  for(const s of ['先预览，'+outgoing,raw+'\n但是别写入','同步一下？','先问我再同步','同步一下其他相关文档的数据，不必保存','把这个改成20000','同步一下，等我确认后保存'])
    assert(!refreshIntent(s),s);
  const hooks={},ctx={on:(n,fn)=>{hooks[n]=fn},tools:{register:t=>{ctx.tool=t}}};
  let restricted=false,called=0;
  const agent={session:{id:'s'},ctx:{tools:{restrict({allow}){
    assert.deepEqual(allow,['skill','office_workspace']);restricted=true;return ()=>{restricted=false};
  }}}};
  const turn=workspaceTurn(ctx);
  registerOfficeWorkspace(ctx,{async officeWorkspace(sid,args,signal,current,options){
    assert.deepEqual(args,{action:'refresh'});assert(current());assert.equal(options.refresh.active,'/local/周会纪要.docx');
    called++;return {status:'saved'};
  }},turn);
  hooks['agent/inbox/claimed']({agent,message:{source:{kind:'user'},content:[{type:'text',text:raw}]}});
  assert(restricted);
  await assert.rejects(ctx.tool.execute({action:'apply',confirmed:true},{agent}),/USE_LINKED_SYNC/);
  await ctx.tool.execute({action:'relate',workbook:'invented.xlsx'},{agent});
  await assert.rejects(ctx.tool.execute({action:'refresh'},{agent}),/ALREADY_ATTEMPTED/);
  hooks['agent/status']({agent,status:'idle'});assert(!restricted);assert.equal(called,1);
});
test('a bounded complex request is different from a preview, transfer or an unscoped guess',()=>{
  assert.equal(analysisIntent(instruction).folder,'江海月报');
  assert.equal(analysisIntent('同步一下「江海月报」文件夹里的资料。').confirmDirection,true);
  assert.deepEqual(analysisIntent('根据「甲/经营数据.xlsx」更新「甲/月报.docx」和「甲/汇报.pptx」并保存').named,
    ['甲/经营数据.xlsx','甲/月报.docx','甲/汇报.pptx']);
  for(const s of ['预览','不要保存','先让我确认','如何','先不执行','只读','示例','发送','备份','先展示','能否','删除','生成一份新的','上传网盘'])
    assert(!analysisIntent(s+instruction),s);
  assert(!analysisIntent('按最新数据帮我同步更新报告和 PPT'));
});
test('an active directed change writes just the peer and never the detail rows',async()=>{
  const lab=memo({handNote:'这项手改不在数据同步范围内。'});
  const result=await lab.go();
  assert.equal(result.status,'saved');
  assert.deepEqual(lab.changes,[{file:'周会看板.pptx',texts:['20000']}]);
  assert.equal(lab.saved().recipe.overrides[0].index,1);assert(!lab.questions.length);
  assert.equal(lab.calls.at(-1),'close');
});
test('a neutral sync with a modified memo asks once and respects the choice or cancellation',async()=>{
  for(const value of [null,0,1]){
    const lab=memo({refresh:{active:'/local/周会纪要.docx'},answers:[value]});
    const r=await lab.go();
    assert.equal(lab.questions.length,1);
    assert.deepEqual(lab.questions[0].options.map(o=>o.description.split(' ')[0]),['32140.75','20000']);
    if(value===null){assert.equal(r.status,'stopped');assert(!lab.calls.includes('plan'));continue}
    assert.deepEqual(lab.changes,[{file:value?'周会看板.pptx':'周会纪要.docx',texts:[value?'20000':'32140.75']}]);
  }
});
test('the last accepted number, a fresh revision and raw total remain distinguishable',async()=>{
  const lab=memo({word:'23000',ppt:'20000',prior:'20000',refresh:{},answers:['以周会纪要.docx为准']});
  assert.equal((await lab.go()).status,'saved');
  assert.deepEqual(lab.questions[0].options.map(o=>o.description.split(' ')[0]),['32140.75','23000','20000']);
  assert.equal(lab.questions.length,1);
  const conflict=memo({base:95500,answers:[null]});
  assert.equal((await conflict.go()).status,'stopped');assert.equal(conflict.changes.length,0);
});
test('no active source means a direction decision; selecting the memo does not ask twice',async()=>{
  const lab=memo({refresh:{outward:true},answers:['以周会纪要.docx为准']});
  assert.equal((await lab.go()).status,'saved');assert.equal(lab.questions.length,1);
  assert.equal(lab.changes[0].file,'周会看板.pptx');
});
test('same-on-disk hand-aligned legacy links refresh metadata only, stable overrides do nothing',async()=>{
  const aligned=memo({ppt:'20000'});
  assert.equal((await aligned.go()).status,'unchanged');assert.equal(aligned.saved().matched,true);
  assert(!aligned.calls.includes('apply'));
  const stable=memo({ppt:'20000',prior:'20000',refresh:{}});
  assert.equal((await stable.go()).status,'unchanged');assert(!stable.saved());assert(!stable.questions.length);
});
test('sales, ranking, goal and signed changes are independently reproducible with exact decimals',()=>{
  const facts=evidenceCatalog([grid(lines)]);
  for(const text of ['销售额为920万元，环比下降8%','回款额为770万元，环比增长10%','江汉路店销售额最高，为380万元',
      '销售额目标达成率为92%，距目标还差80万元','光谷店销售额为240万元，环比增长9.09%'])
    assert(facts.some(f=>f.text===text&&f.refs.length),text);
  assert.equal(compareValues('0.30','0.2','环比'),'环比增长50%');
  assert.equal(compareValues('3','0','环比','万元'),'环比增长3万元');
  assert.equal(compareValues('-5','-3','环比','万元'),'环比下降2万元');
  assert.equal(compareValues('130','130','同比'),'同比持平');
  const row=evidenceCatalog([grid([['指标','上年同期','本期','目标'],['销售额（元）',80,90,100],['订单',0,6,8]])]);
  assert(row.some(f=>f.text==='销售额为90元，同比增长12.5%'));
  assert(row.some(f=>f.text==='订单为6'));
});
test('blank cells, formulas, subtotal rows, mismatched intervals and non-additive data fail closed',()=>{
  const mixed=structuredClone(lines);mixed[0][1]='上周销售额（万元）';
  const bad=structuredClone(lines);bad[1][1]=null;
  const formula=grid(lines);formula.rows[7].formula='=1+1';
  for(const f of [grid(mixed),grid(bad),formula,grid([...lines,['合计',1,2,3,4,5]]),grid([['门店','转化率'],['甲',0.25],['乙',0.5]])])
    assert.throws(()=>evidenceCatalog([f]));
});

function reportLab({person='陈静',word='补货安排：周五由刘宁提交清单。',ppt=word,
  sales='销售额为1150万元，环比增长15%。',cause='销售额增长说明渠道推广策略取得显著成效。',
  answers=[],proposal,refresh={},link}={}){
  const files=[{...grid(lines),relative:'月报/数据.xlsx'},
    textFile('月报/运营纪要.docx',['补货安排：周三前由'+person+'核对库存。','回款跟进：周四前由徐阳复核重点客户。']),
    textFile('月报/经营分析.docx',[sales,word,cause,'内部讨论稿。']),textFile('月报/汇报.pptx',[sales,ppt])];
  const lab=sample(files,answers);
  const infer=async(kind,input)=>{
    if(kind==='roles')return {intent:'clear',sources:['D1','D2'],destinations:['D3','D4']};
    assert.equal(kind,'map');
    const select=re=>input.facts.find(f=>re.test(f.text)).id;
    const amount=select(/^销售额为920万元，环比下降8%$/u),action=select(/^补货安排/u);
    const items=[amount,action,amount,null,amount,action].map((id,i)=>({at:'T'+(i+1),mode:id?'direct':'keep',use:id?[id]:[]}));
    return {items:proposal?proposal(items,input):items};
  };
  const analysis={instruction,named:files.map(f=>f.relative)};
  return {...lab,go:()=>syncInsights({...lab.ctx,analysis,scope:{workspaceRoot:root},service:{ctx:{}},infer,link,refresh})};
}
const alignedReport={sales:'销售额为920万元，环比下降8%。',word:'补货安排：周三前由陈静核对库存。',cause:'销售额变动原因待核实。'};
async function confirmedReport(){
  const lab=reportLab({answers:['标记原因待核实']});
  assert.equal((await lab.go()).status,'saved');
  return lab.saved().recipe;
}
test('causation cannot be auto-approved even if the model marks it direct; no duplicate objective sentence',async()=>{
  const lab=reportLab({answers:['标记原因待核实']});
  const r=await lab.go();
  assert.equal(r.status,'saved');assert.equal(r.inference.method,'session_model');
  assert.equal(lab.questions.length,1);
  assert.match(lab.questions[0].question,/缺少直接证据/);
  assert.deepEqual(lab.changes[0].texts,Object.values(alignedReport));
  assert.deepEqual(lab.changes[1].texts,Object.values(alignedReport).slice(0,2));
  assert(!JSON.stringify(lab.saved().recipe).includes('陈静'));
  assert.equal(lab.saved().recipe.bindings.length,5);
});
test('skip, unavailable questions, fabricated IDs and partial coverage cause zero writes',async()=>{
  for(const answers of [[null],[]]){
    const lab=reportLab({answers:[...answers]});
    assert.equal((await lab.go()).status,answers.length?'stopped':'choose');
    assert(!lab.saved());assert(!lab.calls.includes('plan'));assert.equal(lab.calls.at(-1),'close');
  }
  for(const proposal of [items=>items.slice(0,2),items=>[...items,items[0]],items=>{
    items[0].use=['invented'];return items;
  }]){
    const lab=reportLab({proposal});
    await assert.rejects(lab.go(),/比对|验证|核实/);
    assert(!lab.saved());assert(!lab.calls.includes('apply'));assert.equal(lab.calls.at(-1),'close');
  }
});
test('a marker without evidence is an explicit choice, not a citation of the first cell',async()=>{
  const lab=reportLab({answers:['标记判断待核实'],proposal:items=>{
    items[2]={at:'T3',mode:'uncertain',use:[]};return items;
  }});
  const r=await lab.go();assert.equal(r.status,'saved');
  assert(lab.changes[0].texts.includes('原判断待核实。'));
  assert.equal(lab.saved().recipe.bindings.length,4);
});
test('a different action label is not enough to replace an instruction, even for two valid notes',async()=>{
  const lab=reportLab({answers:[null],proposal:(items,input)=>{
    items[1].use=[input.facts.find(f=>f.text.startsWith('回款跟进')).id];return items;
  }});
  assert.equal((await lab.go()).status,'stopped');assert.match(lab.questions[0].question,/是否对应/);
  assert(!lab.calls.includes('apply'));
});
test('a later one-line refresh uses the verified bindings and updates both targets',async()=>{
  const link=await confirmedReport();
  const lab=reportLab({...alignedReport,person:'苏云',link});
  const r=await lab.go();assert.equal(r.status,'saved');assert.equal(r.inference.method,'verified_mapping');
  assert.equal(lab.questions.length,0);
  assert.deepEqual(lab.changes.map(c=>c.texts),Array(2).fill(['补货安排：周三前由苏云核对库存。']));
});
test('a manual edit is offered once, can be propagated or kept local, and is never reversed silently',async()=>{
  const link=await confirmedReport();
  const edit='补货安排：周三前由郑岚核对库存。';
  for(const decision of ['采用最新来源','以经营分析.docx为准','保留手改内容',null]){
    const lab=reportLab({...alignedReport,word:edit,ppt:alignedReport.word,answers:[decision],link});
    const r=await lab.go();
    assert.equal(lab.questions.length,1);
    if(!decision){assert.equal(r.status,'stopped');assert(!lab.saved());continue}
    if(decision==='保留手改内容'){
      assert.equal(r.status,'unchanged');assert.equal(lab.saved().matched,true);
      const again=reportLab({...alignedReport,word:edit,ppt:alignedReport.word,link:lab.saved().recipe});
      assert.equal((await again.go()).status,'unchanged');assert(!again.questions.length);continue;
    }
    const copy=decision.startsWith('以');
    assert.deepEqual(lab.changes,[{file:copy?'月报/汇报.pptx':'月报/经营分析.docx',texts:[copy?edit:alignedReport.word]}]);
    assert.equal(r.status,'saved');
  }
});
test('outward sync of an action in a linked report respects data-only requests, direction and cancellation',async()=>{
  const link=await confirmedReport(),word='补货安排：周三前由郑岚核对库存。';
  const input={...alignedReport,word,ppt:alignedReport.word,link};
  const active='/local/月报/经营分析.docx';
  const numbers=reportLab({...input,refresh:{active,outward:true,dataOnly:true}});
  assert.equal((await numbers.go()).status,'unchanged');assert(!numbers.changes.length);
  const out=reportLab({...input,refresh:{active,outward:true}});
  assert.equal((await out.go()).status,'saved');assert(!out.questions.length);
  assert.deepEqual(out.changes,[{file:'月报/汇报.pptx',texts:[word]}]);
  const unsure=reportLab({...input,refresh:{outward:true},answers:[null]});
  assert.equal((await unsure.go()).status,'stopped');assert.equal(unsure.questions.length,1);assert(!unsure.changes.length);
});
test('the current DSH model is used only for IDs, a stale or cancelled turn cannot continue',async()=>{
  let turns=0;
  const agent={model:{current:()=>({provider:'current-provider',model:'current-model'})},session:{id:'a'},ctx:{llm:{
    async *stream(options){
      assert.equal(options.model,'current-model');assert.equal(options.sessionId,'a');assert(!options.tools);
      yield {type:'text-delta',text:turns++?'{"items":[]}':'malformed'};
      yield {type:'finish',reason:{kind:'stop'}};
    }
  }}};
  assert.deepEqual(await inferLinks(agent,'map',{targets:[]},null,()=>true),{items:[]});
  assert.equal(turns,2);
  await assert.rejects(inferLinks(agent,'map',{},null,()=>false),/EXPIRED/);
  await assert.rejects(inferLinks(agent,'roles',{},AbortSignal.abort(),()=>true),/abort/i);
  assert.equal(turns,2);
});
test('uncertain roles require a real direction choice before reading any content',async()=>{
  const ctx={analysis:{instruction:'同步这些文件',named:['项目/甲.xlsx','项目/乙.docx']},service:{ctx:{}},current:()=>true,
    scope:{workspaceRoot:root},infer:async()=>({intent:'ask',sources:['D1'],destinations:['D2']})};
  const result=await findMaterials({...ctx,choose:async(q,options)=>{
    assert.match(q,/方向/);assert.match(options[0].description,/甲.xlsx.*乙.docx/);return 1;
  }});
  assert.equal(result.status,'stopped');
  const empty=await findMaterials({...ctx,infer:async()=>({intent:'ask',sources:[],destinations:[]}),choose:async()=>0});
  assert.deepEqual(empty.sources,['项目/甲.xlsx']);assert.deepEqual(empty.destinations,['项目/乙.docx']);
});

test('unquoted file names keep Chinese verbs out of paths; quoted names are literal',()=>{
  const sentence='根据各店经营数据.xlsx 和运营会议纪要.docx，更新月度经营分析.docx 和经营会汇报.pptx，同步改写经营结论并保存。';
  assert.deepEqual(analysisIntent(sentence).named,['各店经营数据.xlsx','运营会议纪要.docx','月度经营分析.docx','经营会汇报.pptx']);
  assert.deepEqual(analysisIntent('用甲.xlsx和乙.docx同步更新丙.docx和丁.pptx并保存。').named,
    ['甲.xlsx','乙.docx','丙.docx','丁.pptx']);
  assert.equal(analysisIntent('帮我根据江海月报文件夹里的数据同步更新报告和 PPT').folder,'江海月报');
  assert.deepEqual(analysisIntent('以「用电数据.xlsx」为准更新「更新计划.docx」并保存').named,['用电数据.xlsx','更新计划.docx']);
});
test('both composer surfaces avoid sending a cross-file modification to selection rewrite',async()=>{
  const {linkedInstruction,stageChatEdit,tryParallelChat}=await import('../src/client/document-context.mjs');
  const draft='把刚才的修改同步到其他相关文件';
  const controller={source:{path:'/local/周会看板.pptx'},chatSelection:{original:'20000'},agent(){assert.fail('local edit')}};
  assert(linkedInstruction(draft));
  assert(!stageChatEdit(controller,draft));
  assert(!tryParallelChat(controller,new Map([['s',{draft}]]),'s'));
  assert(stageChatEdit(controller,'改成20000'));
});
test('DSH private recovery files stay outside the user folder and reject a redirected recovery directory',async()=>{
  const {recoveryRoot}=await import('../src/host/office-workspace.mjs');
  const {mkdtemp,mkdir,realpath,symlink,readdir,stat}=await import('node:fs/promises');
  const {tmpdir}=await import('node:os');
  const temp=await realpath(await mkdtemp(resolve(tmpdir(),'officesdk-recovery-test-')));
  const data=resolve(temp,'profile'),folder=resolve(temp,'workspace');
  await mkdir(data);await mkdir(folder);
  const file={path:resolve(folder,'A.docx')};
  const dir=await recoveryRoot(data,file);
  assert.equal(dir,resolve(data,'office-recovery',digest(file.path)));
  assert.deepEqual(await readdir(folder),[]);
  if(process.platform!=='win32'){
    assert.equal((await stat(dir)).mode&0o777,0o700);
    const other=resolve(temp,'other');await mkdir(other);
    await symlink(folder,resolve(other,'office-recovery'));
    await assert.rejects(recoveryRoot(other,file),/PRIVATE_RECOVERY_UNAVAILABLE/);
  }
});

test('a preview anchor can identify an outward source but cannot be overwritten',async()=>{
  const {editQuoteRule}=await import('../src/client/edit-quote.mjs');
  const input=outgoing+'\n\n> 查看来源：/local/周会纪要.docx';
  const refresh=refreshIntent(input);
  assert(refresh.viewOnly && refresh.outward);
  const display=editQuoteRule.match(input,0);
  assert.equal(display.data.name,'周会纪要.docx');assert(display.data.viewing);
  const lab=memo({refresh});
  assert.equal((await lab.go()).status,'saved');assert.equal(lab.changes[0].file,'周会看板.pptx');
  const reverse=memo({refresh,base:60000,answers:[0]});
  assert.equal((await reverse.go()).status,'stopped');assert(!reverse.calls.includes('apply'));
});
test('the saved summary identifies the exact document with the uncertainty label',async()=>{
  const lab=reportLab({answers:['标记原因待核实']});
  const r=await lab.go();
  assert.match(r.summary,/仅在 月报\/经营分析\.docx 中写入/);
  assert.doesNotMatch(r.summary,/汇报\.pptx 中写入/);
  assert.match(r.decisions[0],/经营分析\.docx/);
});
test('page and named slot checks tolerate omitted conventional tokens but reject a different page',async()=>{
  const {syncMode,initialSync}=await import('../src/tools/workspace-turn.mjs');
  const source='将日报.xlsx 里的销售额加总，填到周报.pptx 第一页的“待汇总”，把“待同步”换成纪要.docx 的原话并保存。';
  const args=initialSync(source,{workbook:'日报.xlsx',presentation:'周报.pptx',notes:'纪要.docx'});
  assert.equal(syncMode(source,args),'user_request');
  assert.throws(()=>syncMode(source.replace('第一页','第二页'),args),/MISMATCH/);
  assert.equal(syncMode(source.replace('第一页','第十二页'),{...args,slide:12}),'user_request');
  for(const term of ['不用保存','不必保存','不需要保存','无需保存'])
    assert(!analysisIntent(instruction+term));
});

test('a replaced viewer may reconnect only during initial acquisition, never after a choice or a write',async()=>{
  const {runBatch}=await import('../src/host/workspace-batch.mjs');
  const message='VIEW_CHANGED. Select the live files again.';
  for(const errorAt of ['select','search','plan','apply','twice','unsaved']){
    const lab=memo(),calls=[];
    const run=async(p,fields)=>{
      calls.push(p.action);
      if(p.action==='search' && errorAt==='unsaved')throw Error('UNSAVED_SYNC_INPUT');
      if((p.action===errorAt&&calls.filter(a=>a===p.action).length===1)||
        (p.action==='search'&&errorAt==='twice'))throw Error(message);
      return lab.ctx.run(p,fields);
    };
    const execute=()=>runBatch({...lab.ctx,run,files:['数据.xlsx','晨会行动.docx','周会看板.pptx','周会纪要.docx'].map((path,i)=>({path,role:i<2?'source':'target'})),
      resolvePlan:async live=>({changes:[{file:live[2],row:live[2].rows[0],refs:[live[0].rows.at(-1).ref],text:'100'}]})});
    if(['select','search'].includes(errorAt))assert.equal((await execute()).status,'saved');
    else if(errorAt==='twice')assert.equal((await execute()).status,'stopped');
    else await assert.rejects(execute(),/VIEW_CHANGED|UNSAVED_SYNC_INPUT/);
    assert.equal(calls.filter(a=>a==='select').length,['twice','select','search'].includes(errorAt)?2:1);
    assert.equal(calls.filter(a=>a==='apply').length,['select','search','apply'].includes(errorAt)?1:0);
    assert.equal(calls.at(-1),'close');
  }
});

test('the model cannot silently reverse an explicit source and target',async()=>{
  const text='根据「项目/会议纪要.docx」里的数据，更新「项目/周报.docx」并保存。';
  const ctx={analysis:analysisIntent(text),service:{ctx:{}},current:()=>true,scope:{workspaceRoot:root},
    infer:async()=>({intent:'clear',sources:['D2'],destinations:['D1']})};
  let prompted=false;
  const result=await findMaterials({...ctx,choose:q=>{prompted=true;assert.match(q,/方向/);return null}}).catch(e=>e.decision);
  assert(prompted);assert.equal(result.status,'stopped');
  for(const phrase of ['同步下其它相关文档的数据','更新下其他的关联文件','帮我同步一下其他相关联的文档'])
    assert(refreshIntent(phrase)?.outward,phrase);
});
