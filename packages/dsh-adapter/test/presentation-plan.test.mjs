import test from 'node:test';
import assert from 'node:assert/strict';
import { apply } from '../src/tools/index.mjs';

const options = {
  designMode: 'template', path: '咖啡介绍.pptx', pages: [{ slideCount: 8, reason: '介绍产地、工艺和风味' }, { slideCount: 5, reason: '保留三项核心内容' }],
  styles: [{ style: 'default', reason: '图文介绍' }, { style: 'slide-008', reason: '适合讲解流程' }],
};
const packs = [
  { id: 'default', name: { zh: '蓝色品牌', en: 'Blue Brand' }, aliases: ['品牌'] },
  { id: 'slide-008', name: { zh: '培训与经验分享', en: 'Training' }, aliases: ['培训'] },
  { id: 'slide-000', name: { zh: '空白幻灯片', en: 'Blank' }, aliases: [], fixedCount: 1 },
];

function fixture(ask) {
  const tools = new Map(), calls = [];
  const exec = { agent: { session: { id: 'one', header: { cwd: '/work' } } }, signal: new AbortController().signal };
  apply({ tools: { register: t => tools.set(t.name, t) }, get: key => key === 'userQuestions' && { ask },
    shimoPreview: { aiPlanStyles: async () => packs, aiRead: async (...args) => { calls.push(['read', ...args]); return {}; },
      aiCreate: async (...args) => { calls.push(['create', ...args]); return { created: true }; } } });
  return { run: (tool, args, ctx = exec) => tools.get(tool).execute(args, ctx), exec, calls };
}

test('new and redesigned decks wait for both choices before file creation or the target preview', async () => {
  const form = Promise.withResolvers(), answer = Promise.withResolvers();
  const { run, calls, exec } = fixture(input => { form.resolve(input); return answer.promise; });
  const prepare = { path: options.path, previewPhase: 'prepare' };
  await assert.rejects(run('presentation_create', { path: options.path, slideCount: 8 }), /presentation_plan/);
  const planning = run('presentation_plan', options);
  const { questions } = await form.promise;
  assert.deepEqual(questions.map(q => [q.id, ...q.options.map(o => o.label)]), [
    ['slideCount', '8 页（推荐）', '5 页'], ['style', '蓝色品牌（推荐）', '培训与经验分享'],
  ]);
  await assert.rejects(run('presentation_read', prepare), /presentation_plan/);
  await assert.rejects(run('presentation_create', { path: options.path, slideCount: 8 }), /presentation_plan/);
  assert.equal(calls.length, 0);
  answer.resolve({ answers: [{ id: 'slideCount', selected: ['5 页'] }, { id: 'style', selected: ['培训与经验分享'] }] });
  const plan = await planning;
  assert.deepEqual(plan, { status: 'confirmed', path: options.path, slideCount: 5, style: 'slide-008' });
  await assert.rejects(run('presentation_create', { path: 'other.pptx', slideCount: 5 }), /presentation_plan/);
  await assert.rejects(run('presentation_read', prepare, { ...exec, agent: { session: { id: 'two' } } }), /presentation_plan/);
  await assert.rejects(run('presentation_create', { path: options.path, style: 'default', slideCount: 8 }), /confirmed slideCount 5/);
  assert.equal((await run('presentation_read', prepare)).preparing, false);
  await run('presentation_create', { path: '/work/' + options.path, style: 'slide-008', slideCount: 5 });
  assert.deepEqual(calls.map(c => c[0]), ['create']);
  assert.equal(calls[0][2].style, 'slide-008');
  assert.equal(calls[0][2].slideCount, 5);
  await assert.rejects(run('presentation_read', prepare), /presentation_plan/);
});

test('custom count and style alias override suggestions; skipped, invalid and cancelled answers never authorize creation', async () => {
  for (const [count, style, expected] of [['12 页', '培训', 'confirmed'], ['', '培训', 'skipped'], ['8', '', 'skipped'], ['0', '品牌', 'needs-clarification'], ['7', '空白幻灯片', 'needs-clarification']]) {
    const { run, calls } = fixture(async () => ({ answers: [{ id: 'slideCount', selected: [], custom: count }, { id: 'style', selected: [], custom: style }] }));
    const plan = await run('presentation_plan', options);
    assert.equal(plan.status, expected);
    if (expected === 'confirmed') assert.deepEqual([plan.slideCount, plan.style], [12, 'slide-008']);
    else await assert.rejects(run('presentation_create', { path: options.path, slideCount: 8 }), /presentation_plan/);
    assert.equal(calls.length, 0);
  }
  const { run, calls } = fixture(async () => { throw new Error('cancelled'); });
  await assert.rejects(run('presentation_plan', options), /cancelled/);
  await assert.rejects(run('presentation_create', { path: options.path, slideCount: 8 }), /presentation_plan/);
  await run('presentation_read', { path: 'existing.pptx' });
  assert.equal(calls.length, 1, 'reading existing slides is independent of planning');
});


test('ordinary plans ask only for length, including callers still sending old style suggestions', async () => {
  for (const styles of [undefined, options.styles]) {
    const { run, calls } = fixture(async ({ questions }) => {
      assert.deepEqual(questions.map(q => q.id), ['slideCount']);
      return { answers: [{ id: 'slideCount', custom: '4 页' }] };
    });
    const { path, pages } = options;
    assert.deepEqual(await run('presentation_plan', {path, pages, ...(styles && {styles})}), {status:'confirmed', path, slideCount:4, designMode:'content'});
    await assert.rejects(run('presentation_create', {path, slideCount:4, style:'default'}), /omit style/);
    assert.equal(calls.length, 0);
    await run('presentation_create', {path, slideCount:4});
    assert.deepEqual(calls[0][2], {path, slideCount:4, designMode:'content'});
  }
});

test('skipping a content plan or giving an invalid count never creates a file', async () => {
  for (const custom of ['', '0']) {
    const { run, calls } = fixture(async () => ({answers:[{id:'slideCount', custom}]}));
    const { path, pages } = options;
    const plan = await run('presentation_plan', {path, pages});
    assert.equal(plan.status, custom ? 'needs-clarification' : 'skipped');
    await assert.rejects(run('presentation_create', {path, slideCount:6}), /presentation_plan/);
    assert.equal(calls.length, 0);
  }
});
