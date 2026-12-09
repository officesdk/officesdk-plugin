import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { wordTemplate } from '@dsh/template-match.mjs';
const run = promisify(execFile);
const words = [
  'blank',
  'gongwen',
  'weekly-report',
  'formal-letter',
  'meeting-minutes',
  'project-plan',
  'project-proposal',
  'product-requirements',
];
export const deckStyles = ['default', 'slide-000', 'slide-002', 'slide-008'];
export async function template(root, temp, filename, args, plan) {
  const ext = path.extname(filename).toLowerCase();
  if (ext === '.xlsx')
    return { bytes: await readFile(path.join(root, 'templates/blank.xlsx')), creationArea: 'sheet' };
  const dir = await mkdtemp(path.join(temp, 'prepare-'));
  try {
    if (ext === '.docx') {
      const style = args.template ?? wordTemplate(args.intent, filename, words);
      if (!words.includes(style)) throw Error('请选择已安装的 Word 风格');
      const base = path.join(root, 'styles/shimo-docx'),
        source = path.join(base, 'templates', style + '.docx');
      if (['blank', 'gongwen'].includes(style))
        return { bytes: await readFile(source), creationArea: 'page', style };
      const out = path.join(dir, 'prepared.docx');
      const project = style === 'project-plan',
        script = project ? 'project_plan.py' : 'prepare_live_template.py';
      const input = path.join(dir, 'input.json');
      await writeFile(input, JSON.stringify(args.projectMetadata ?? {}));
      const options = project
        ? ['--input', input]
        : style === 'meeting-minutes'
          ? ['--rows', String(args.meetingDecisionCount ?? 3)]
          : style === 'project-proposal'
            ? ['--rows', '5', '--preserve-rows']
            : [];
      await run(
        'python3',
        ['-I', path.join(base, 'scripts', script), '--source', source, '--out', out, ...options],
        { cwd: dir, timeout: 30000 },
      );
      const initialBlank =
        {
          'project-plan': 'project',
          'project-proposal': 'proposal',
          'meeting-minutes': 'meeting',
          'formal-letter': 'letter',
        }[style] ?? 'template';
      return { bytes: await readFile(out), creationArea: 'page', initialBlank, style };
    }
    if (!plan) throw Error('先在聊天中确认演示文稿的页数');
    if (!plan.style) return {
      bytes: await readFile(path.join(root,'styles/shimo-pptx/styles/default/template.pptx')),
      prepare:plan.count, count:plan.count, slideLayouts:Array(plan.count).fill('blank'), designMode:'content',
    };
    const base = path.join(root, 'styles/shimo-pptx'),
      styleDir = path.join(base, 'styles', plan.style);
    const spec = JSON.parse(await readFile(path.join(styleDir, 'style.json')));
    const fixed = spec.fixed_deck && spec.fixed_deck.slideCount === plan.count;
    if (fixed) {
      const out = path.join(dir, 'prepared.pptx');
      let script = 'prepare_existing_deck.py';
      const flags = [];
      if (plan.style === 'slide-002') {
        script = 'fill_reporting_deck.py';
        const spec = path.join(dir, 'data.json');
        await writeFile(spec, JSON.stringify({ slides: Array.from({ length: plan.count }, () => ({})) }));
        flags.push('--spec', spec);
      }
      await run(
        'python3',
        [
          '-I',
          path.join(base, 'scripts', script),
          '--source',
          path.join(styleDir, 'template.pptx'),
          '--out',
          out,
          ...flags,
        ],
        { cwd: dir, timeout: 30000 },
      );
      return {
        bytes: await readFile(out),
        initialBlank: 'ppt-template',
        count: plan.count,
        style: plan.style,
      };
    }
    const source = spec.fixed_deck?.flexible ? 'flexible.pptx' : 'template.pptx';
    return {
      bytes: await readFile(path.join(styleDir, source)),
      prepare: plan.count,
      count: plan.count,
      style: plan.style,
    };
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}
