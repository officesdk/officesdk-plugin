// A failed first import may be retried once against the same path. A recovered
// draft, a conflict, or any input in the mounted view must stay with its owner.
export function retryWriterImport(view, error, retried) {
  if (retried || view.suite !== 'document' || view.page || view.dirty || view.conflict ||
      view.userInput || view.manualChanges) return false;
  // rc.33 reports mount failures as 160001 as well as invalid snapshots
  // (161003). Retry the view only, never create or replace the original.
  const code = String(error?.code ?? error?.publicCode ?? '');
  const message = String(error?.message ?? error ?? '');
  if (error?.name === 'AbortError' || /denied|forbidden|cancel|权限|拒绝|取消/i.test(code+' '+message)) return false;
  return /文档快照无效|invalid (?:document |writer )?snapshot|MOW_INVALID_SNAPSHOT|\b161003\b/i.test(code+' '+message)
    || /^(?:160001|RUNTIME_UNCLASSIFIED_FAILURE)$/.test(code)
    || /^(?:文档运行失败|Document runtime failed)[。. ]?$/i.test(message.trim());
}
