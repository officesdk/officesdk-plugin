import { withFormulaCache } from '../packages/core/src/browser/sheet-formula-cache.mjs';
export { withFormulaCache };

export function installSheetFormulaCache(source) {
  if (source.includes('function withFormulaCache(')) return source;
  const hook = 'function jt(e){if(e==null)return null;';
  if (source.split(hook).length !== 2) throw Error('Unrecognized Sheet changeset adapter');
  return source.replace(hook, () => withFormulaCache.toString() + '\n' + hook + 'e=withFormulaCache(e);');
}
