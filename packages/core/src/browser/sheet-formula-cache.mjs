// The Sheet SDK emits calculated values as `ev`. Kit's XLSX writer reads `cellValue`
// for the OOXML cached value, including on export or when a dirty view closes.
export function withFormulaCache(delta) {
  if (typeof delta?.toJSON !== 'function') return delta;
  if (typeof delta.stringify === 'function' && !delta.stringify().includes('$2ev')) return delta;
  const ops = delta.toJSON();
  if (!Array.isArray(ops)) return delta;
  let changed = false;
  for (const sheet of ops) {
    for (const column of sheet.data?.table?.cols ?? []) {
      for (const cell of column.data?.delta ?? []) {
        const a = cell.attributes;
        // An invalidation has no result. A user-entered value takes precedence.
        if (a?.ev == null || Object.hasOwn(a, 'cellValue') || a.formula === null) continue;
        if (a.et === 'error') {
          let error = a.ev;
          if (typeof error === 'string') {
            try { error = JSON.parse(error); } catch { continue; }
          }
          if (typeof error?._calcError !== 'string') continue;
          a.cellValue = error._calcError;
        } else if (['number', 'boolean', 'string'].includes(typeof a.ev)) {
          a.cellValue = a.ev;
        } else continue;
        changed = true;
      }
    }
  }
  return changed ? new delta.constructor(ops) : delta;
}
