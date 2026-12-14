// Rank the requested deliverable, rather than incidental words in its source material.
const wordIntents = {
  'meeting-minutes': ['会议纪要','会议记录','例会纪要','例会记录','meeting minutes','meeting notes','会后纪要','会后整理','整理会议决定'],
  'weekly-report': ['工作周报','个人周报','工作日报','周报','日报','weekly report','weekly update','daily report'],
  'product-requirements': ['产品需求文档','产品需求','需求说明','功能需求','需求文档','product requirements','prd'],
  'project-plan': ['项目计划','项目计划书','项目排期','里程碑计划','实施计划','project plan','project schedule','milestone plan'],
  'project-proposal': ['项目建议书','立项建议','立项申请','项目提案','立项建议书','project proposal','business case'],
  'formal-letter': ['正式信函','商务信函','邀请函','致函','formal letter','business letter'],
  gongwen: ['公文','公文版式','红头','红头公文','通报','请示','下发通知','正式公文通知','机关通知','official notice','official document'],
};
const pptIntents = {
  'slide-002':['季度复盘','季度总结','工作总结','经营分析','工作汇报','团队汇报','经营汇报','业绩汇报','进度汇报','季度汇报','team performance','quarterly results','季度业绩','年终总结','quarterly review','business review','team update','work report','retrospective'],
  'slide-008':['员工培训','入职培训','培训','经验分享','知识分享','新人上手','新员工入职','training','onboarding','knowledge sharing','workshop'],
  'slide-000':['空白幻灯片','空白演示','空白ppt','blank deck','blank slide'],
};
function normalize(text) {
  return String(text ?? '').normalize('NFKC').toLowerCase().replace(/[-_]+/g,' ').trim();
}
function bestMatch(text, entries) {
  const query = normalize(text);
  let best;
  let high = 0;
  for (const [id,terms] of entries) {
    const hits = [...new Set(terms.map(normalize).filter(Boolean))].filter(term => query.includes(term));
    const score = hits.length ? Math.max(...hits.map(term=>term.length)) + Math.min(hits.length-1,3) : 0;
    if (score > high) { best = id; high = score; }
  }
  return best;
}
// A conversion request can name the genre twice: once for the source and once for the output.
function targetPurpose(intent, path) {
  const filename = String(path ?? '').split(/[\\/]/).pop().replace(/\.[^.]+$/, '');
  const purpose = normalize(intent) || normalize(filename);
  return purpose.split(/(?:改写|整理|改编|转换|做)(?:成|为)|\binto\s+|[,，]\s*(?=(?:请|帮我)?(?:起草|生成|写|撰写|整理成))/u).at(-1).trim();
}
export function wordTemplate(intent, path, ids) {
  // The agent selects a template from the full conversation. Older callers can
  // supply a purpose or just a filename. Only infer a specialized genre where the
  // wording identifies it as the output, never from a mention inside the topic.
  const target = targetPurpose(intent, path);
  // A negated style is a constraint, never a requested layout.
  const positive = target.replace(/(?:不要|不用|无需|不采用|不使用|without|do not use)[^，,。.;；]*/gu, '');
  // Explicit format requests take priority over a genre such as meeting minutes.
  const format = /(?:gb\s*\/?\s*t\s*9704(?:\s+2012)?|党政机关公文格式|国标公文|公文版式|公文格式|红头纸套打|电子红头)/iu;
  if (ids.includes('gongwen') && !/^(?:介绍|讲解|解读|科普|研究|分析|关于)/u.test(positive)
      && format.test(positive) && !/(?:介绍|讲解|解读|科普|研究|分析|教程|怎么写|是什么|写法)/u.test(positive)
      && /(?:^|按|按照|采用|依照|使用|遵照|套用|参照|生成|起草|制作)\s*(?:国标\s*)?$/u.test(positive.split(format)[0])) return 'gongwen';
  // A two-line decision log has no metadata or attendance table to fill.
  const request = String(intent ?? '') || String(path ?? '').split(/[\\/]/).pop();
  if (/(?:纪要|会议决定|会议记录|会上定|meeting (?:minutes|decisions))/i.test(request) &&
      /(?:[两二2]\s*行(?:的)?(?:会议)?纪要|[一二两三四五六七八九十0-9]+\s*(?:行|句)(?:即可|就好|就行|以内)|(?:只要|只写|仅写|仅需|只留|只列)\s*(?:这)?[一二两三四五六七八九十0-9]+\s*(?:行|句|条决定)|(?:每项|每条|一项|一条)(?:决定)?一行|(?:only |just )?(?:two|2)[ -]lines?\b)/i.test(request) &&
      !/(?:(?:按|沿用|使用|用)(?:会议纪要|纪要|原)?模板|保留表格|需要表格|use (?:a |the )?template)/i.test(request)) return 'blank';
  const entries = Object.entries(wordIntents).filter(([id]) => ids.includes(id));
  // A short purpose such as "会议纪要，列明负责人" names the genre before its
  // requirements; "介绍会议纪要怎么写" names it only in the subject matter.
  const [head] = positive.split(/(?:用来|用于|介绍|讲解|解读|关于|\s+(?:about|explaining|on the topic of)\s+|[：:,，])/u);
  const headText = head.trim();
  const targetText = positive.trim().replace(/[。.!！]+$/u, '');
  for (const [id, terms] of entries) {
    for (const term of terms) {
      const label = normalize(term);
      if (headText === label || headText.endsWith(' ' + label)) return id;
      if (!/^[a-z]/u.test(label) && (headText.endsWith(label) || targetText.endsWith('的' + label))) return id;
    }
  }
  return 'blank';
}
export function pptTemplate(intent, path, packs, count) {
  const entries = packs.filter(pack => !count || !pack.count || count === pack.count).map(({id, terms})=>[id,[...(pptIntents[id] ?? []),...terms]]);
  return bestMatch(targetPurpose(intent, path), entries);
}
