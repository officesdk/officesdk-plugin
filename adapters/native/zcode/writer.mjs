import {startWriterWithoutRulers} from '../../../packages/core/src/browser/writer-start.mjs';
import {installWriterOutline} from '../../../packages/core/src/browser/writer-outline.mjs';

const outlines = new WeakMap();

export async function start(editor, root, signal, locale) {
  outlines.get(root)?.();
  await startWriterWithoutRulers(editor, root, signal);
  if (signal.aborted) return;
  const document = root.ownerDocument;
  outlines.set(root, installWriterOutline({root, document, window:document.defaultView, locale, signal}));
}
