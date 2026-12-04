// Stdio commands follow the newest connected card. When it unmounts, the prior card can resume.
const byDocument = new WeakMap();

export function rememberView(document, response) {
  let views = byDocument.get(document);
  if (!views) {
    views = new Set();
    byDocument.set(document, views);
  }
  views.add(response);
  response.once('close', () => {
    views.delete(response);
    if (!views.size) byDocument.delete(document);
  });
  return response;
}

export function previousView(document) {
  const views = byDocument.get(document);
  if (!views) return null;
  return [...views].reverse().find(view => !view.destroyed && !view.writableEnded) ?? null;
}

export async function yieldActiveView(view) {
  if (!view) return { released: true };
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      view.off('close', released);
      reject(new Error('原卡片尚未完成交接，请在原卡片结束当前操作后重试。'));
    }, 6500);
    function released() {
      clearTimeout(timer);
      resolve({ released: true });
    }
    view.once('close', released);
    view.write('event: officesdk-yield\ndata: {}\n\n');
  });
}
