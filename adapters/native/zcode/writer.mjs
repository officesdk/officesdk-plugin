// The native page owns its transport. Use the same edit, readback and undo engines as the other hosts.
export {createKitDocumentAgent as documentAgent} from '../../../packages/core/src/browser/document-agent.mjs';
export {createKitSheetAgent as sheetAgent} from '../../../packages/core/src/browser/sheet-agent.mjs';
export {createKitPresentationAgent as slideAgent} from '../../../packages/core/src/browser/kit-agent.mjs';
import {startWriterWithoutRulers} from '../../../packages/core/src/browser/writer-start.mjs';
import {installWriterOutline} from '../../../packages/core/src/browser/writer-outline.mjs';

const outlines = new WeakMap();

export async function start(editor, root, signal, locale) {
  outlines.get(root)?.dispose();
  await startWriterWithoutRulers(editor, root, signal);
  if (signal.aborted) return;
  const document = root.ownerDocument;
  outlines.set(root, installWriterOutline({root, document, window:document.defaultView, locale, signal}));
}
