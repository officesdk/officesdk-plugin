import fs from 'node:fs';
import {mkdtemp, rm, writeFile} from 'node:fs/promises';
import path from 'node:path';
import {runPython} from '../src/python.mjs';
import {randomBytes} from 'node:crypto';
import {wordTemplate} from '../vendor/packages/dsh-adapter/src/host/template-match.mjs';
import {styleCards} from '../vendor/packages/dsh-adapter/src/host/style-catalog.mjs';
import {data, confined, project} from '../src/common.mjs';

const skills = path.join(project,'vendor/skills');
const templates = path.join(skills,'shimo-docx/templates');
const styles = path.join(skills,'shimo-pptx/styles');
const templateIds = fs.readdirSync(templates).filter(s => s.endsWith('.docx')).map(s => s.slice(0,-5));
export const choices = styleCards(styles,fs.readdirSync(styles),undefined,{forPlan:true});
const plans = new Map();
const worksheets = path.join(project,'vendor/templates/blank.xlsx');

export function selectWordTemplate(file, args) {
  // WorkBuddy sometimes reduces a short, constrained request to a genre label.
  // Never invent an attendance table or empty decision rows from that label alone.
  if (args.template == null && args.meetingDecisionCount == null &&
      /^(?:会议纪要|会议记录|例会纪要|例会记录|meeting minutes|meeting notes)$/i.test(String(args.intent ?? '').trim())) return 'blank';
  const selected = args.template ?? wordTemplate(args.intent,file,templateIds);
  const template = selected === 'basic' ? 'blank' : selected;
  if (!templateIds.includes(template)) throw Error('未知 Word 模板。');
  return template;
}

export async function createWord(file,args) {
  const template=selectWordTemplate(file,args);
  const source = path.join(templates,template+'.docx');
  if (['blank','gongwen'].includes(template)) {
    fs.copyFileSync(source,file,fs.constants.COPYFILE_EXCL);
  } else {
    const dir = await mkdtemp(path.join(data,'word-'));
    const output = path.join(dir,'prepared.docx');
    try {
      const params = ['--source',source,'--out',output];
      let script = 'prepare_live_template.py';
      if (template === 'project-plan') {
        script = 'project_plan.py';
        const metadata = args.projectMetadata ?? {};
        const n = metadata.milestoneCount ?? 4;
        if (!Number.isInteger(n) || n < 1 || n > 12) throw Error('里程碑必须为 1 至 12 行。');
        const input = path.join(dir,'input.json');
        await writeFile(input,JSON.stringify({...metadata,startBlank:true,milestones:Array.from({length:n},()=>({}))}));
        params.push('--input',input);
      } else if (template === 'meeting-minutes') {
        const n = args.meetingDecisionCount ?? 3;
        if (!Number.isInteger(n) || n < 1 || n > 12) throw Error('会议决定必须为 1 至 12 行。');
        params.push('--rows',String(n));
      } else if (template === 'project-proposal') params.push('--rows','5','--preserve-rows');
      await runPython(['-I',path.join(skills,'shimo-docx/scripts',script),...params],{timeout:30000});
      fs.copyFileSync(output,file,fs.constants.COPYFILE_EXCL);
    } finally { await rm(dir,{recursive:true,force:true}); }
  }
  return {template};
}

export function createSheet(file,args) {
  if (args.template && args.template!=='blank') throw Error('未知工作簿模板。');
  fs.copyFileSync(worksheets,file,fs.constants.COPYFILE_EXCL);
}

export function plan(args) {
  const file = confined(args.path,{create:true,ext:'pptx'});
  if (fs.existsSync(file)) throw Error('文件已存在。请选择新文件名。');
  const count = args.slideCount;
  if (!Number.isInteger(count) || count<1 || count>400) throw Error('建议页数应在 1 到 400 之间。');
  const templates = args.designMode === 'template';
  const style = choices.find(s=>s.id===(templates ? args.style ?? 'default' : 'default'));
  if (!style || (style.fixedCount && style.fixedCount!==count)) throw Error('风格与建议页数不匹配。');
  const now = Date.now();
  for (const [id,p] of plans) if (p.file===file || p.expires<now) plans.delete(id);
  const planId=randomBytes(16).toString('hex');
  plans.set(planId,{file,templates,expires:now+3600000});
  const counts=[count,...new Set([Math.max(1,count-2),count+2,count+4])].filter((n,i,a)=>n<=400 && a.indexOf(n)===i).slice(0,3);
  const recommendedFirst=[style,...choices.filter(s=>s.id!==style.id)];
  const questions=[
    {header:'页数',question:'这份演示做几页？',multiSelect:false,
      options:counts.map((n,i)=>({label:n+' 页'+(!i?'（推荐）':''),description:i?'按 '+n+' 页安排内容。':String(args.reason||'按本次内容建议。').slice(0,100)}))},
    {header:'风格',question:'选择哪种演示风格？',multiSelect:false,
      options:recommendedFirst.map(s=>({label:s.name.zh,description:s.fixedCount?'仅适用于 '+s.fixedCount+' 页。':s.id===style.id?'本次推荐风格。':'使用此套演示版式。'}))}
  ];
  if (!templates) return {name:path.basename(file),planId,designMode:'content',questions:questions.slice(0,1),next:'仅确认页数。用 AskUserQuestion 获取用户提交的 slideCount 后传 planId 和 userConfirmed，按内容自由排版。取消则结束。'};
  return {name:path.basename(file),planId,questions,styles:recommendedFirst.map(s=>({label:s.name.zh,style:s.id,fixedCount:s.fixedCount})),
    next:'立即调用 WorkBuddy 原生 AskUserQuestion，传入 questions，让用户在选项对话框选择。等到用户提交后，把两项实际答案和 planId 传给 presentation_create。取消则结束。'};
}

export function confirmedPlan(file,args){
  const p=plans.get(args.planId);
  if(!p || p.file!==file || p.expires<Date.now())throw Error('缺少当前文件的方案，请先用 presentation_plan 准备原生选项对话框。');
  const {slideCount}=args;
  const style=p.templates ? args.style : undefined;
  if(args.userConfirmed!==true)throw Error('等待用户在 WorkBuddy 对话框提交方案。');
  const pack=choices.find(s=>s.id===(p.templates ? style : 'default'));
  if(!Number.isInteger(slideCount)||slideCount<1||slideCount>400||!pack||(pack.fixedCount && pack.fixedCount!==slideCount))throw Error('所选页数和风格不匹配。请让用户在原生对话框重新选择。');
  if(p.selection && (p.selection.slideCount!==slideCount || p.selection.style!==style))throw Error('已确认的方案有变，请重新请求用户选择。');
  return p.selection??=p.templates ? {slideCount,style} : {slideCount,designMode:'content'};
}

export function createDeck(file,{slideCount,style,designMode}) {
  const content=designMode==='content';
  const pack=choices.find(s=>s.id===(content ? 'default' : style));
  const root = path.join(styles,pack.id);
  let source = path.join(root,'flexible.pptx');
  if (!fs.existsSync(source)) source = path.join(root,'template.pptx');
  fs.copyFileSync(source,file,fs.constants.COPYFILE_EXCL);
  return {suite:'presentation',...(content?{designMode,slideLayouts:Array(slideCount).fill('blank')}:{style}),slideCount,done:[],partial:[],fixed:Boolean(pack.fixedCount)};
}
