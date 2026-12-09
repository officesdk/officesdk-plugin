import { resolve } from 'node:path';
import { PPTX_LIMITS } from '../../../core/src/index.mjs';

const validCount = value => Number.isInteger(value) && value >= 1 && value <= PPTX_LIMITS.maxPlannedSlides;
const pendingMessage = 'Call presentation_plan for this output path and wait for the user to confirm the content plan before opening or creating the new deck.';

function pageNumber(answer) {
  const match = /^(?:slides?\s*)?(\d+)(?:\s*(?:页|張|张|slides?))?$/i.exec(answer.normalize('NFKC').trim());
  const value = match && Number(match[1]);
  return validCount(value) ? value : undefined;
}

function styleNamed(styles, text) {
  const name = text.trim().toLowerCase();
  return styles.find(style => [style.id, style.name.zh, style.name.en, ...style.aliases].some(alias => alias.toLowerCase() === name));
}

function choices(items, labelFor, lang) {
  const labels = new Set();
  return items.flatMap(item => {
    const name = labelFor(item);
    if (labels.has(name)) return [];
    const first = !labels.size;
    labels.add(name);
    const label = first && items.length > 1 ? name + (lang === 'en' ? ' (Recommended)' : '（推荐）') : name;
    return [{ label, description: item.reason, value: item.value }];
  });
}

function selected(result, id, options) {
  const answer = result.answers.find(item => item.id === id);
  const text = (answer?.custom || answer?.selected?.[0] || '').trim();
  return { text, value: options.find(option => option.label === text)?.value };
}

/** A plan belongs to a live agent session and one destination. No file or preview exists during ask(). */
export function presentationPlans(ctx) {
  const sessions = new WeakMap();
  function target(exec, path) {
    const session = exec.agent?.session;
    if (!session?.id) throw new Error('Presentation tools need an agent Session.');
    if (typeof path !== 'string' || !/\.pptx$/i.test(path)) throw new Error('A .pptx target path is required.');
    let plans = sessions.get(session);
    if (!plans) { plans = new Map(); sessions.set(session, plans); }
    return { plans, key: resolve(session.header?.cwd ?? '.', path) };
  }
  return {
    async ask({ path, pages, designMode = 'content', styles: candidates, language = 'zh' }, exec) {
      const { plans, key } = target(exec, path);
      if (plans.get(key)?.asking) throw new Error('There is already a question open for this deck. Wait for its answer.');
      const questions = ctx.get?.('userQuestions');
      if (!questions) throw new Error('The DSH userQuestions service is unavailable. Resume this request in the DSH conversation to confirm the slide count.');
      plans.set(key, { asking: true });
      try {
        if (!pages?.length || pages.some(p => !validCount(p.slideCount))) throw new Error('Suggest valid slide counts based on the content.');
        // Only explicit template requests may open the picker, even if an older caller still sends suggestions.
        const templates = designMode === 'template';
        if (templates && !candidates?.length) throw new Error('Suggest at least one installed style.');
        const installed = templates ? await ctx.shimoPreview.aiPlanStyles(exec.agent.session.id, exec.signal) : [];
        const pageChoices = choices(pages.map(p => ({ ...p, value: p.slideCount })), p => language === 'en' ? p.value + (p.value === 1 ? ' slide' : ' slides') : p.value + ' 页', language);
        const styles = (templates ? candidates : []).map(candidate => {
          const style = styleNamed(installed, candidate.style);
          if (!style) throw new Error('Choose from the installed styles: ' + installed.map(s => s.id + ' (' + s.name[language] + ')').join(', '));
          if (style.fixedCount && pages.some(p => p.slideCount !== style.fixedCount)) throw new Error(style.name[language] + ' requires ' + style.fixedCount + ' slides. Recommend a compatible style.');
          return { ...candidate, value: style.id, title: style.name[language] };
        });
        const styleChoices = choices(styles, s => s.title, language);
        const en = language === 'en';
        const options = items => items.map(({ label, description }) => ({ label, description }));
        const result = await questions.ask({ agent: exec.agent, signal: exec.signal, questions: [
          { id: 'slideCount', header: en ? 'Slide count' : '页数', question: en ? 'How many slides would you like?' : '这份 PPT 做多少页？', options: options(pageChoices) },
          ...(templates ? [{ id: 'style', header: en ? 'Template style' : '模板风格', question: en ? 'Which template style would you like?' : '用哪种模板风格？', options: options(styleChoices) }] : []),
        ] });
        exec.signal?.throwIfAborted();
        const page = selected(result, 'slideCount', pageChoices);
        const style = selected(result, 'style', styleChoices);
        const slideCount = page.value ?? pageNumber(page.text);
        const pack = styleNamed(installed, style.value ?? style.text);
        if (!page.text || (templates && !style.text)) return { status: 'skipped', answers: result.answers, next: 'Stop here. Keep any answered preferences. A skipped question is not a choice.' };
        if (!slideCount || (templates && !pack) || (pack?.fixedCount && pack.fixedCount !== slideCount)) {
          return { status: 'needs-clarification', answers: result.answers, next: 'Clarify the custom choice or incompatible combination. Carry the other selection forward when proposing again.' };
        }
        const plan = templates ? { slideCount, style: pack.id } : { slideCount, designMode: 'content' };
        plans.set(key, plan);
        return { status: 'confirmed', path, ...plan };
      } finally {
        if (plans.get(key)?.asking) plans.delete(key);
      }
    },
    require(exec, path, args) {
      const { plans, key } = target(exec, path);
      const plan = plans.get(key);
      if (!plan || plan.asking) throw new Error(pendingMessage);
      if (args && ((args.slideCount != null && args.slideCount !== plan.slideCount) || (args.style != null && args.style !== plan.style))) {
        if (plan.designMode === 'content') throw new Error('Use the confirmed slideCount ' + plan.slideCount + ' and omit style for content-led slides.');
        throw new Error('Use the confirmed slideCount ' + plan.slideCount + ' and style ' + plan.style + ' for this deck.');
      }
      return plan;
    },
    finish(exec, path, plan) {
      const { plans, key } = target(exec, path);
      if (plans.get(key) === plan) plans.delete(key);
    },
  };
}
