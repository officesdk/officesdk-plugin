// Blob URLs minted from this document's Kit responses are private to its MCP App.
const references = new Map();
const issued = new Map();
export const viewBlob = (url) => issued.get(url.split(/[?#]/, 1)[0]);
export const isViewMedia = (url) => issued.has(url);
export const resolveMedia = (ref) => (issued.has(ref) ? ref : references.get(ref) || 'about:blank');
export function rememberMedia(reference, bytes, mime) {
  if (!references.has(reference)) {
    const blob = new Blob([bytes], { type: mime || 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    references.set(reference, url);
    issued.set(url, blob);
  }
}
export function releaseMedia() {
  for (const url of issued.keys()) URL.revokeObjectURL(url);
  issued.clear();
  references.clear();
}
