import test from 'node:test';
import assert from 'node:assert/strict';
import { cpSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { BUNDLED_RANK, PROVIDER, SKILL_NAMES, apply, bundledSkills, createProvider, parseSkill } from '../src/skills/index.mjs';

const ROOT = fileURLToPath(new URL('../skills/', import.meta.url));
const manifest = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));

test('every bundled skill ships and lists with description, whenToUse and resources', () => {
  const warnings = [];
  const candidates = bundledSkills(ROOT, text => warnings.push(text));
  assert.deepEqual(warnings, []);
  assert.deepEqual(candidates.map(c => c.name), SKILL_NAMES);
  assert.deepEqual(SKILL_NAMES, ['shimo-pptx', 'shimo-docx', 'shimo-xlsx', 'office-workspace']);
  for (const c of candidates) {
    assert.equal(c.rank, BUNDLED_RANK);
    assert.equal(c.provider, PROVIDER);
    assert.equal(c.source, 'bundled');
    assert.deepEqual(c.invocation, { modelInvocable: true, userInvocable: true });
    assert.match(c.description, /OfficeSDK/);
    assert.match(c.description, c.name === 'office-workspace' ? /跨文件协作/ : c.name === 'shimo-docx' ? /Word/ : c.name === 'shimo-xlsx' ? /Excel/ : /slide|presentation/i);
    assert.match(c.whenToUse, /加载/);
    assert.equal(c.path, join(ROOT, c.name, 'SKILL.md'));
    assert.equal(c.resourceBase.kind, 'directory');
    assert.ok(c.resourceBase.path.endsWith(`/skills/${c.name}`));
    assert.ok(!('metadata' in c));
  }
  const [pptx, docx] = candidates;
  assert.match(pptx.description, /实时生成/);
  assert.match(pptx.description, /presentation_create/);
  assert.match(pptx.description, /样式包/);
  assert.match(docx.description, /新建 Word/);
  assert.match(docx.description, /默认在右侧 OfficeSDK 编辑器里实时写/);
  assert.match(docx.description, /红头公文和页码也一样/);
  for (const skill of candidates) assert.doesNotMatch(skill.description + skill.whenToUse, /离线|brand_deck|脚本出稿/);
});

test('the presentation skill supports local review and editing a working copy', () => {
  const read = file => readFileSync(join(ROOT, 'shimo-pptx', file), 'utf8');
  assert.ok(read('SKILL.md').includes('checks/guide.md'));
  assert.match(read('references/host.md'), /Group/);
  const guide = read('checks/guide.md');
  for (const command of ['review', 'prepare', 'verify']) assert.ok(guide.includes('deck_review.py ' + command));
  assert.match(guide, /previewPhase: "ready"/);
  assert.match(read('scripts/deck_review.py'), /from typography_summary import/);
  assert.match(read('scripts/typography_summary.py'), /def summarize_typography/);
  assert.match(read('checks/LICENSE.txt'), /Hugo He/);
});

test('Word uses the live editor for letterhead and explains native object limitations in place', () => {
  const skill = readFileSync(join(ROOT, 'shimo-docx', 'SKILL.md'), 'utf8');
  assert.match(skill, /明确要求红头的公文/);
  assert.match(skill, /initialContentReady: true/);
  assert.match(skill, /references\/gbt9704\/guide.md/);
  assert.match(skill, /addImage 插入正文段落末尾/);
  assert.match(skill, /专用表格工具/);
  assert.doesNotMatch(skill, /gongwen_docx|离线脚本方式/);
});

test('skill versions follow the plugin rule (shimo-pptx 1.1.0, shimo-docx 0.0.11, shimo-xlsx 1.0.0) and the old names are gone from the shipped skills', () => {
  const versions = { 'shimo-pptx': '1.1.0', 'shimo-docx': '0.0.11', 'shimo-xlsx': '1.0.0', 'office-workspace': '0.1.1' };
  assert.deepEqual(Object.keys(versions).toSorted(), [...SKILL_NAMES].toSorted());
  for (const name of SKILL_NAMES) assert.match(readFileSync(join(ROOT, name, 'SKILL.md'), 'utf8'), new RegExp(`\\n {2}version: ${versions[name].replaceAll('.', '\\.')}\\n`), name);
  // Plan the whole deck before page content is available.
  const pptx = readFileSync(join(ROOT, 'shimo-pptx', 'SKILL.md'), 'utf8');
  assert.match(pptx, /普通新稿只确认页数/);
  assert.match(pptx, /completedSlideIds/);
  assert.match(pptx, /整批撤回/);
  assert.doesNotMatch(pptx, /一页一次调用|每页一次/);
  // The chat keeps a short result; the slides keep content only; city pictures go full width, not into 312×270.
  assert.match(pptx, /不要往聊天里写进度/);
  assert.match(pptx, /只回两三句/);
  assert.match(pptx, /不要贴 `sources\.md` 全文/);
  assert.match(pptx, /标题和副标题占位符/);
  assert.match(pptx, /每行 2–6 个汉字/);
  assert.match(pptx, /按语义分行/);
  assert.match(pptx, /default 样式里城市、风景这类横图用全幅图文/, 'photo-statement is a default slot');
  assert.match(pptx, /限流/);
  assert.match(pptx, /--box 720x354\.6/);
  assert.match(pptx, /--anchor top\|bottom\|left\|right/);
  assert.doesNotMatch(pptx, /--box 312x270/);
  // The editor is called by the plugin's display name, OfficeSDK.
  assert.match(pptx, /右侧的 OfficeSDK 编辑器里实时生成/);
  assert.doesNotMatch(pptx, /石墨/);
  // shimo-docx writes live with the document tools, and says plainly there is no rollback.
  const docx = readFileSync(join(ROOT, 'shimo-docx', 'SKILL.md'), 'utf8');
  for (const tool of ['document_create', 'document_edit', 'document_read', 'document_save']) assert.match(docx, new RegExp(tool));
  assert.match(docx, /没有回滚/);
  assert.match(docx, /不要说已回滚或已撤销/);
  assert.doesNotMatch(pptx, /brand_deck\.py|改用离线/);
  const files = dir => readdirSync(dir, { withFileTypes: true }).flatMap(entry => entry.isDirectory() ? files(join(dir, entry.name)) : [join(dir, entry.name)]);
  for (const file of files(ROOT).filter(file => /\.(md|json|py)$/.test(file) && !file.endsWith('CHANGELOG.md'))) {
    assert.doesNotMatch(readFileSync(file, 'utf8'), /dsh-(pptx|docx)-(style|live)/, file);
  }
});

test('both authoring skills describe image routing and content-led layout choices', () => {
  const doc = readFileSync(join(ROOT, 'shimo-docx/SKILL.md'), 'utf8');
  const ppt = readFileSync(join(ROOT, 'shimo-pptx/SKILL.md'), 'utf8');
  assert.match(doc, /普通 A4（`blank`）/);
  assert.doesNotMatch(doc, /gongwen`（默认）|普通 A4」= `basic`/);
  assert.match(ppt, /未指定时让内容决定页数/);
  const ref = 'references/style.md';
  assert.ok(ppt.includes(ref));
  const rules = readFileSync(join(ROOT, 'shimo-pptx', ref), 'utf8');
  for (const principle of ['阅读任务', '字形', '安全区', '等量左右内边距', '统计口径', '等比裁切', '品牌', '逐页核对']) assert.ok(rules.includes(principle), principle);
  assert.doesNotMatch(ppt, /默认 ?(?:8|13) 页/);
  for (const skill of [doc, ppt]) {
    assert.match(skill, /生图失败|生成失败|调用失败/);
    assert.match(skill, /真实来源/);
    const { fields } = parseSkill(skill);
    assert.match(fields.description, /模型原生生图，缺少原生能力时网上找图/);
    assert.match(fields.whenToUse, /只有用户点名某个外部生图服务时才调用该服务/);
  }
});

test('the bundled rank sorts after every project and user skill root', () => {
  // dsh-skill-filesystem: project .dsh 100, project .agents 200, custom 300, ~/.dsh 400, ~/.agents 500; packaged 600.
  assert.equal(BUNDLED_RANK, 600);
});

test('get() reads the current body and keeps the summary fields', async () => {
  const root = mkdtempSync(join(tmpdir(), 'officesdk-skills-'));
  cpSync(ROOT, root, { recursive: true });
  const provider = createProvider(bundledSkills(root));
  const [pptx] = await provider.list();
  const first = await provider.get(pptx, {});
  assert.equal(first.name, 'shimo-pptx');
  assert.equal(first.whenToUse, pptx.whenToUse);
  assert.ok(!('rank' in first) && !('locator' in first));
  assert.match(first.content, /^# 新建 PPT/);
  const file = join(root, 'shimo-pptx', 'SKILL.md');
  writeFileSync(file, readFileSync(file, 'utf8').replace('# 新建 PPT', '# 新建 PPT（改）'));
  assert.match((await provider.get(pptx, {})).content, /^# 新建 PPT（改）/);
});

test('a bad SKILL.md skips only that skill', () => {
  const root = mkdtempSync(join(tmpdir(), 'officesdk-skills-'));
  cpSync(ROOT, root, { recursive: true });
  writeFileSync(join(root, 'shimo-docx', 'SKILL.md'), '---\nname: Bad_Name\ndescription: x\n---\nbody');
  const warnings = [];
  assert.deepEqual(bundledSkills(root, text => warnings.push(text)).map(c => c.name), ['shimo-pptx', 'shimo-xlsx', 'office-workspace']);
  assert.match(warnings[0], /shimo-docx/);
  writeFileSync(join(root, 'shimo-pptx', 'SKILL.md'), 'no frontmatter');
  assert.deepEqual(bundledSkills(root, () => {}).map(c => c.name), ['shimo-xlsx', 'office-workspace']);
  writeFileSync(join(root, 'shimo-xlsx', 'SKILL.md'), 'no frontmatter');
  writeFileSync(join(root, 'office-workspace', 'SKILL.md'), 'no frontmatter');
  assert.deepEqual(bundledSkills(root, () => {}), []);
});

test('apply registers one provider; nothing when no skill is valid', async () => {
  const registered = [];
  const ctx = { skills: { registerProvider: create => registered.push(create({ signal: new AbortController().signal, invalidate() {} })) } };
  apply(ctx, {}, { root: ROOT });
  assert.equal(registered.length, 1);
  assert.equal(registered[0].name, PROVIDER);
  const visible = await registered[0].list();
  assert.deepEqual(visible.map(c => c.name), ['officesdk-pptx', 'officesdk-docx', 'officesdk-xlsx', 'office-workspace']);
  for (const item of visible) {
    const skill = await registered[0].get(item);
    assert.equal(skill.name, item.name);
    assert.doesNotMatch(skill.content, /Claude|Anthropic|shimo-|Gemini|ChatGPT|谁是专家|Codex|Hermes|mizzlelover/i);
  }
  apply(ctx, {}, { root: mkdtempSync(join(tmpdir(), 'officesdk-skills-empty-')) });
  assert.equal(registered.length, 1);
});

test('frontmatter parser: quoted, block and nested values', () => {
  const { fields, content } = parseSkill('---\nname: "a-b"\ndescription: |\n  line one\n  line two\nwhenToUse: >\n  folded\n  text\nmetadata:\n  version: 1.0.0\n---\n\n# Body\n');
  assert.deepEqual(fields, { name: 'a-b', description: 'line one\nline two', whenToUse: 'folded text' });
  assert.equal(content, '# Body');
  const odd = parseSkill(`\uFEFF---\nname: a-b # the id\ndescription: "say \\"hi\\"\\nnow"\nwhenToUse: 'it''s'\n---\nx`);
  assert.deepEqual(odd.fields, { name: 'a-b', description: 'say "hi"\nnow', whenToUse: "it's" });
  assert.throws(() => parseSkill('---\nname: a\ndescription: "bad \\q"\n---\n'));
});

test('the package ships the skills sub-plugin and its files', () => {
  assert.equal(manifest.exports['./skills'], './lib/skills/index.mjs');
  assert.equal(manifest.exports['./skills/locale/*.json'], './locale/skills/*.json');
  assert.ok(manifest.files.includes('lib/skills') && manifest.files.includes('skills'));
  const plugin = readFileSync(new URL('../plugin.yml', import.meta.url), 'utf8');
  assert.match(plugin, /- id: officesdk-skills\n\s+name: officesdk\/skills\n/);
  // Option A: enabled by default; the user turns it off on the plugins page.
  assert.doesNotMatch(plugin.split('officesdk-skills')[1], /disabled/);
  for (const lang of ['zh', 'en']) assert.ok(JSON.parse(readFileSync(new URL(`../locale/skills/${lang}.json`, import.meta.url), 'utf8')).meta.title);
});

test('shimo-pptx prioritizes the requested style and deliverable, with a picker only on request', () => {
  const skill = readFileSync(join(ROOT, 'shimo-pptx', 'SKILL.md'), 'utf8');
  const section = skill.slice(skill.indexOf('## 2. 选样式'), skill.indexOf('## 3. 配图'));
  for (const rule of [/用户点名了/, /meta\.aliases/, /仅|只有用户主动要求比较风格/, /能满足页数的包/, /intent/, /confirmed 后直接调用 `presentation_create`/, /保存成功后/, /时间轴/]) assert.match(section,rule);
  assert.doesNotMatch(section,/先推荐再动手/);
});

test('live Office skills include attribution, offline checks and the same starter workbook', () => {
  for (const [name, tool, script] of [['shimo-docx', 'document', 'office/validate.py'], ['shimo-xlsx', 'spreadsheet', 'recalc.py']]) {
    const root = bundledSkills(ROOT, assert.fail).find(c => c.name === name).resourceBase.path;
    const body = readFileSync(join(root, 'SKILL.md'), 'utf8');
    for (const action of ['create', 'read', 'edit', 'save']) assert.ok(body.includes(tool + '_' + action), action);
    assert.match(body, /checks\/guide.md/);
    assert.match(readFileSync(join(root, 'checks/guide.md'), 'utf8'), /THIRD-PARTY-NOTICES/);
    assert.match(readFileSync(join(root, 'checks/LICENSE.txt'), 'utf8'), /Apache License/);
    assert.ok(readFileSync(join(root, 'checks/scripts', script)).length > 1000);
  }
  assert.deepEqual(readFileSync(join(ROOT, 'shimo-xlsx/templates/blank.xlsx')), readFileSync(join(ROOT, '../templates/blank.xlsx')));
});
