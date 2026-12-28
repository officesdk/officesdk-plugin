const titles = {
  'word.blankPage':'疑似空白页', 'word.pageBreaks':'连续手动分页', 'word.styleOutlier':'字号偏离同样式正文',
  'word.tableOverflow':'表格宽度超出版心', 'word.fixedRow':'固定行高可能裁字', 'word.splitRow':'表格行可能跨页',
  'excel.normalStyle':'缺少默认样式',
  'excel.errorValue':'错误缓存', 'excel.brokenReference':'引用已损坏', 'excel.staleCache':'数值缓存与验算不符',
  'excel.calcError':'公式验算报错', 'excel.missingCache':'缺少数值缓存',
  'ppt.blankPage':'空白幻灯片', 'ppt.smallFont':'文字偏小', 'ppt.contrast':'文字对比度偏低', 'ppt.textOverflow':'文字可能溢出',
  'ppt.outside':'元素超出画布', 'ppt.overlap':'对象边界重叠', 'ppt.alignment':'边缘轻微错位'
};

export function project(r) {
  const {findings, ...head} = r;
  let sequence = 0;
  const eligible = r.render?.status === 'rendered' && !r.summary.truncated;
  // IDs are local to this report and use the same order as the approval dialog.
  const rows = findings.map(f => ({
    ...f, title:titles[f.code] ?? f.code, repairId:f.repair && eligible ? 'R' + (++sequence) : null
  }));
  return {...head, count:r.summary.errors+r.summary.warnings+r.summary.info, findings:rows, available:sequence};
}

export function summary(r) {
  if (r.status === 'cancelled') return {title:'未修改文件'};
  if (r.status === 'copy_verified') return {
    title:'已另存并复检 · ' + r.after.file,
    summary:r.changes.join('\n') + '\n原件已保留，副本仍有 ' + r.after.count + ' 条发现。'
  };
  return {title:'Office QA · ' + r.count + ' 条发现 · ' + r.available + ' 条可修复',
    summary:r.findings.map(f => (f.repairId || '人工复核') + '  ' + f.title + '  ' + JSON.stringify(f.location)).join('\n') || r.status};
}

// Keep the full structured report for the host. The model receives two disjoint sets,
// so a suggestion about typography cannot be mistaken for permission to change it.
function modelReport(r) {
  const available = [], manual = [];
  for (const {title, location, evidence, suggestion, severity, basis, repairId, repair} of r.findings) {
    const row = {title, location, evidence, severity, basis, suggestion};
    if (repairId) available.push({repairId, repair, ...row});
    else manual.push(row);
  }
  const {pdfSha256, ...render} = r.render;
  return {status:r.status, path:r.path ?? r.file, count:r.count, summary:r.summary,
    render, coverage:r.coverage, limitations:r.limitations,
    自动修复清单:available, 仅供人工复核_没有编号:manual,
    说明:'只列出自动修复清单中的编号及对应对象。人工复核项不能自动改动。visual 指排版风险。'};
}

export function forModel(r) {
  if (r.status === 'cancelled') return r;
  if (r.status !== 'copy_verified') return modelReport(r);
  return {status:r.status, output:r.output, readback:r.readback, recheckedOnDisk:r.recheckedOnDisk,
    changes:r.changes, before:r.before.summary, after:modelReport(r.after),
    结论:r.after.count ? '仅列出的改动已完成，仍有 '+r.after.count+' 条发现需要核对，不可称为全部通过或可交付。'
      : '在本次实际检测范围内未发现剩余问题。'};
}
