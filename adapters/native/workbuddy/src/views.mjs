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

// A closed Windows dock can keep its SSE socket alive while its renderer is frozen.
// The visible editor polls state every 2.5s. Never retire a live or dirty writer.
export function canRetirePanel(m, document, now) {
  return m.ready && Number.isFinite(m.lastContact) && now-m.lastContact>=7500 &&
    m.clientDirty===false && !m.d.generation && !m.d.proposal &&
    document?.unsaved===false && !document.diskChanged && !document.stale &&
    !document.unknown && !document.fault && !document.aiActive && !document.holds?.size;
}
