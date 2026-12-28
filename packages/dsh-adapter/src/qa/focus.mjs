/** Only the local QA turn needs a smaller tool catalog. The host still controls permissions. */
export function focusQA(ctx, skillBody = '') {
  const active = new Map();
  const previous = new WeakSet();
  const release = agent => {
    const state = active.get(agent);
    if (state) {
      active.delete(agent);
      state.dispose();
    }
  };
  ctx.on?.('agent/status', ({agent, status}) => { if (status === 'idle') release(agent); });
  ctx.effect?.(() => () => { for (const agent of active.keys()) release(agent); });
  ctx.on?.('agent/inbox/claimed', ({agent, message}) => {
    if (message.source?.kind !== 'user') return;
    release(agent);
    if (agent.model?.current?.()?.provider !== 'office-mlx' ||
        agent.session?.header?.origin === 'side' || agent.session?.id?.startsWith('im-')) {
      previous.delete(agent);
      return;
    }
    const prompt = message.content.filter(c => c.type === 'text').map(c => c.text).join('\n');
    if (/新建|生成|创建|create\b|generate\b|跨文件|office[-\s_]workspace/i.test(prompt)) {
      previous.delete(agent);
      return;
    }
    const request = /office[-\s]?qa\b(?![\\/])|质检|文档质量检查/i.test(prompt);
    const followUp = previous.has(agent) &&
      /授权|另存|修复|同意|复检|副本|重开|打开|重读|重新检测|recheck|reopen|repair/i.test(prompt);
    if (!request && !followUp) { previous.delete(agent); return; }

    const intent = prompt.replace(/(?:不要|别|不)(?:修改|改动|改|覆盖)(?:原件|原文件|原稿|原文档)/g,'保留原件');
    const readOnly = /只读|不要修|不修复|先不修|等我授权|不修改|不要改|未授权|别修改|仅检查|只检查|read.only|do not (fix|repair)/i.test(intent);
    const open = /打开|预览|重开|查看副本|重读|open|preview/i.test(prompt);
    const write = !readOnly && /授权|同意|确认修复|批准|请修复|修复\s*R\d|另存|apply|please (fix|repair)/i.test(prompt);
    // Load this bundled skill in context for the local model. A separate skill lookup used to
    // end the user's first turn with "about to check" without ever reading their file.
    const allow = ['office_qa_check'];
    if (write) allow.push('office_qa_repair');
    if (open) allow.push('office_qa_open');
    try {
      const dispose = agent.ctx.tools.restrict({allow});
      active.set(agent, {dispose, write, open});
      previous.add(agent);
    } catch {
      // A missing optional host tool must never cause us to grant new permissions.
      previous.delete(agent);
    }
  });
  return agent => {
    const state = active.get(agent);
    if (!state) return '';
    return [
      'Office QA 技能已加载，以下为当前技能正文。',
      skillBody,
      '本轮工具范围如下。请直接调用所需工具，收到结果前不要报告进度或声称完成。',
      state.write ? '已有报告且用户授权时，调用 office_qa_repair，ids 只选本次已授权编号。' : '本轮仅只读。',
      state.open ? '打开或重开时只调用 office_qa_open，传入已保存的副本路径。' : '',
      '质检用 office_qa_check。在用户允许本地渲染的可信文件上使用 render=true。',
      '严格区分自动修复和人工复核。按工具结果报告，不自行添加编号，不声称仍有问题的文件可交付。'
    ].join('\n');
  };
}
