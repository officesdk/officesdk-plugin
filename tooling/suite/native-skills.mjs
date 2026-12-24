// Keep each native client's existing entry point, tool names and delivery contract.
// Update shared Word/Excel guidance without requiring DSH's chat or present tool.
import fs from 'node:fs/promises';
import path from 'node:path';
import {officialDocumentSchema} from '../../packages/dsh-adapter/src/host/official-document.mjs';
import {catalogOf,catalogText,readTree,skillEntry} from '../../packages/dsh-adapter/src/skills/catalog.mjs';

const word = `## Word 原件续改与结构检查

按交付用途选版。用户指定模板优先。普通文章用 A4，连续正文段前段后均为 0 磅。两行纪要按两段写，未要求表格时省略空白决议表。续改前读取当前编辑器中的最新正文、选区和手改，沿用同一路径，按当前选区或唯一原文定位。只改请求涉及的段落，保留其他段落、编号、混合样式、表格和图片。发生冲突时重新读取。待确认时停止写入。

中文公文仅在明确要求机关公文版式、GB/T 9704、套打或红头时使用。介绍写法、普通报告和群通知按原文体处理。核实发文机关、文号、日期、落款，不虚构签发人、印章或密级。区分普通公文、预印纸套打和完整电子红头。套打留出版头空间，避免重绘标志和红线。仅在当前工具声明 gongwen 参数时才传该对象，否则优先沿用用户提供的版式，并说明不能核验的格式。

保存前检查标题层级、分页、孤立标题、表格和插图裁切。保存后读回原路径，核对目标段落和用户手改。文本读回无法验证页面外观。不得用脚本覆盖打开的原件。`;

const excel = `## Excel 原件续改与公式核对

使用当前编辑器读回实际工作表名、目标区域、公式、显示值和未保存手改。按工作表和 A1 地址只改指定输入格，保留其他工作表、公式、样式和用户修改。返回数据截断时缩小范围重读。保留表名、列序和计算口径，编号与前导零用文本，数量、金额和比例用数字，区分空白与零。未登记的预留行保持空白，不补造示例数据。

派生结果写入可重算的原生公式，参数注明来源和单位，按需使用绝对引用。只调整输入时保留原公式，例如数量 B2 和单价 C2 改动后 D2 仍为 =B2*C2。检查格式精度、列宽和换行，独立验算首行、末行与合计，排查 #REF!、#DIV/0!、#VALUE!、#NAME?、#N/A、空缓存和错位引用。部分成功先读回再继续，用户拒绝后停止。保存后在原路径核对公式与显示值。无法验证的区域明确说明，不用脚本覆盖打开的原件。`;

const both = word+'\n\n'+excel;
const instruction = '新建公文时将完整正文放在 gongwen.markdown，外层 content 传空字符串，传 template="gongwen" 和 gongwen 对象。用 title 和 markdown 给出完整标题和正文。普通版用 format="ordinary"，套打或电子红头用 format="formal"，letterhead 分别用 "preprinted" 或 "digital"。电子红头需要真实 org。收到 initialContentReady 后只读回核验，避免重复写入。';
const append = async (file, text) => fs.appendFile(file,'\n\n'+text+'\n');

// Use the published deck tools and checks everywhere. Only the extracted
// staging tree is adapted, leaving the published DSH tarball intact.
async function adaptSlides(native, skills) {
  const source = path.join(skills,'shimo-pptx');
  for (const rel of ['SKILL.md','references/host.md','references/style.md','references/editorial.md','checks/guide.md']) {
    const file = path.join(source,rel);
    const text = (await fs.readFile(file,'utf8'))
      .replaceAll('用 DSH 的 `present`','使用当前客户端的文件交付入口')
      .replaceAll('DSH 返回 confirmed 后直接调用 `presentation_create`','当前宿主提供 `presentation_create` 且规划返回 confirmed 后才调用该工具')
      .replaceAll('当前 DSH 会话','当前会话')
      .replaceAll('DSH','当前宿主');
    await fs.writeFile(file,text);
  }
  const prompt = await fs.readFile(path.join(source,'SKILL.md'),'utf8');
  const {version} = skillEntry('shimo-pptx',readTree(source));
  const label = prompt.match(/^  displayVersion: (v[0-9.]+)$/m)?.[1];
  if (!label || !version || !version.startsWith(label.slice(1)+'.')) throw Error('Invalid presentation skill version');
  for (const root of ['hermes/skills','grok/styles','zcode/skills']) {
    const dir = path.join(native,root,'shimo-pptx');
    const entry = path.join(dir,'SKILL.md');
    // ZCode plans through its own sidebar and must retain its delivery IDs.
    const zcode = root==='zcode/skills' ? await fs.readFile(entry,'utf8') : null;
    await fs.cp(source,dir,{recursive:true});
    const local = zcode ? zcode.replace(/^  version: .+$/m,'  version: '+version)
      .replace(/## PPT Skill v[0-9.]+/,'## PPT Skill '+label)
      + '\n续编和保存后复核请读[副本编辑与核对](checks/guide.md)。保留手改，不对组合父级直接写入文本。\n'
      : prompt.replace('name: officesdk-pptx','name: shimo-pptx');
    await fs.writeFile(entry,local);
    const yaml = path.join(dir,'agents/openai.yaml');
    await fs.writeFile(yaml,(await fs.readFile(yaml,'utf8')).replace(/PPT Skill v[0-9.]+/,'PPT Skill '+label));
  }
}

export async function adaptNativeSkills({repo,layer}) {
  const native = path.join(repo,'adapters/native');
  const skills = path.join(layer,'skills');
  for (const [entry, text] of Object.entries({
    'codex/skills/officesdk':both, 'codex/skills/word-meeting-minutes':word, 'codex/skills/excel-inventory':excel,
    'antigravity/skills/officesdk':both, 'minimax/skills/officesdk':both, 'cursor/skills/officesdk':both,
    'grok/agent/skills/office-edit':both, 'workbuddy/skills/office-word':word, 'workbuddy/skills/office-excel':excel,
    'zcode/skills/shimo-docx':word,'zcode/skills/shimo-xlsx':excel,
  })) await append(path.join(native,entry,'SKILL.md'),text);
  await append(path.join(native,'cursor/office-tasks.mdc'),both);

  const hermes = path.join(native,'hermes');
  const toolsPath = path.join(hermes,'runtime/tools.json');
  const tools = JSON.parse(await fs.readFile(toolsPath));
  const create = tools.find(tool => tool.name==='document_create');
  create.parameters.properties.gongwen = officialDocumentSchema;
  create.description += ' For a Chinese official document pass template gongwen, content as an empty string and the complete body in gongwen.markdown.';
  await fs.writeFile(toolsPath,JSON.stringify(tools,null,2)+'\n');

  // Ship the same templates, checks and licenses. Retain host-specific tool
  // instructions and do not ask other hosts to invoke DSH's delivery tool.
  for (const format of ['docx','xlsx']) {
    const name = 'shimo-'+format;
    const src = path.join(skills,name);
    const original = await fs.readFile(path.join(src,'SKILL.md'),'utf8');
    const header = original.split('\n---\n')[0]+'\n---\n';
    if (!header.includes('name: officesdk-'+format+'\n')) throw new Error('Unexpected skill metadata: '+name);
    const guidance = format==='docx'?word:excel;
    const local = original.slice(header.length)
      .replaceAll('用 DSH 的 `present`','按当前宿主的交付步骤').replaceAll('当前 DSH 会话','当前会话');
    for (const dest of ['hermes/skills','grok/styles','zcode/skills','minimax/styles','antigravity/styles']) {
      const folder = path.join(native,dest,name);
      const file = path.join(folder,'SKILL.md');
      const previous = await fs.readFile(file,'utf8').catch(e=>{if(e.code!=='ENOENT') throw e;});
      const body = previous?.split('\n---\n').slice(1).join('\n---\n').trim();
      await fs.cp(src,folder,{recursive:true});
      let prompt = guidance;
      if (dest==='zcode/skills') prompt = body;
      if (dest==='hermes/skills') prompt = format==='xlsx' ? local+'\n'+excel
        : [body.replaceAll('当前 DSH 会话','当前会话'),word,instruction].join('\n\n');
      await fs.writeFile(file,header.replace('name: officesdk-'+format,'name: '+name)+prompt+'\n');
    }
    // WorkBuddy and Codex install their own registered prompts above.
    await fs.writeFile(path.join(src,'SKILL.md'),header+guidance+'\n');
  }
  await adaptSlides(native,skills);
  for (const root of [hermes,layer]) {
    const entries = {};
    for (const name of ['shimo-docx','shimo-xlsx','shimo-pptx']) {
      entries[name] = {...skillEntry(name,readTree(path.join(root,'skills',name))),bundled:'public'};
    }
    await fs.writeFile(path.join(root,'skills-catalog.json'),catalogText(catalogOf(entries,{layer:'full',remoteCatalog:false})));
  }
}

export async function writePersonalSkills(folder) {
  await fs.writeFile(path.join(folder,'word-excel.json'),JSON.stringify({word:word+'\n\n'+instruction,excel},null,2)+'\n');
}
