// The bundled Office Kit adapter predates English Sheet acceptance. Both catalogs are shipped by the SDK.
import {installSheetRangeGeometry} from './sheet-range-geometry.mjs';
import {installSheetFormulaCache} from './sheet-formula-cache.mjs';
import {createHash} from 'node:crypto';
import {readFile,writeFile} from 'node:fs/promises';

import { officeRibbonTerms } from '../packages/core/src/browser/ribbon-terms.mjs';

export const upstreamEditorSha256='b25477cf3920ff192ade20bbb9fe12dc8ffe37adf1dd2d661b412889dee888f2';

export function enableSheetLocales(source) {
  const from='e.language!=="zh-CN"', to='!["zh-CN","en-US"].includes(e.language)';
  const previous=source.split(to).length===3 && source.includes('const v=e.language;if(e.mode==="readonly"');
  if (!previous) {
    if(createHash('sha256').update(source).digest('hex')!==upstreamEditorSha256)throw Error('Unrecognized Office Kit adapter');
    if(source.split(from).length!==3)throw Error('Unrecognized Sheet locale options');
    source=source.replaceAll(from,to).replace('const v="zh-CN";if(e.mode==="readonly"','const v=e.language;if(e.mode==="readonly"');
  }
  source=installSheetRangeGeometry(source);
  if(source.includes('doc.__officeEnglishRibbon')) return installSheetFormulaCache(source);
  const hook='function _r(e,t,n){';
  if(source.split(hook).length!==2)throw Error('Missing Office Kit locale initialization');
  return installSheetFormulaCache(source.replace(hook,()=>officeRibbonTerms.toString()+'\n'+hook+'officeRibbonTerms(e,t);')); 
}

export async function enableHostEditorLocales(kit,page) {
  const source=await readFile(kit,'utf8');
  const editor=enableSheetLocales(source);
  if(source!==editor)await writeFile(kit,editor);
  if(!page)return;
  // The two older host pages have suite-specific bridges. Preserve their open/save lifecycle.
  const before=await readFile(page,'utf8');
  const after=before.replace('language:e==="sheet"?"zh-CN":i','language:i')
    .replace('(e?.get?.("lang")||t?.documentElement?.lang||"zh").toLowerCase().startsWith("en")?"en":"zh"',
      '/^zh(?:[-_]|$)/i.test(e?.get?.("lang")||t?.documentElement?.lang||navigator.language)?"zh":"en"');
  // The legacy page resolves the Kit language but otherwise leaves the ribbon's DOM lang stale.
  const legacy='return/^zh(?:[-_]|$)/i.test(e?.get?.("lang")||t?.documentElement?.lang||navigator.language)?"zh":"en"';
  const synced=after.replace(legacy,'return t.documentElement.lang=/^zh(?:[-_]|$)/i.test(e?.get?.("lang")||navigator.language)?"zh":"en"');
  if(before!==synced)await writeFile(page,synced);
}
