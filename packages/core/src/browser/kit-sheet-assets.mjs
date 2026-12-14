/**
 * Sheet media for a Kit page (spec §13.3). The Sheet SDK and its image worker request the raw
 * `modoc-assets:` reference of a picture instead of the URL the editor resolves, and the worker starts from a
 * Blob or a `data:` URL (an opaque origin that cannot call the Host). The page therefore answers those
 * requests itself: `fetch` on the page and a message bridge in each image worker read the bytes through this
 * view's `media/` route. Nothing here talks to Kit. Modelled on office-kit's reference Host (demo-shared/sheet-assets.ts).
 */
import { sheetViewport, viewportDelta } from './sheet-viewport.mjs';
import { withFormulaCache } from './sheet-formula-cache.mjs';

const SCHEME = 'modoc-assets:';
const SHIM_MARK = 'officesdk-sheet-media-shim';

const UPLOAD_STATE = /^(?:sm-image-uploading:[A-Za-z0-9_-]+:\d+|sm-image-upload-failed:[A-Za-z0-9_-]+)$/;
const EMPTY_AVATAR = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';

// Preserve the SDK instance as the receiver of its methods and accessors.
function delegate(instance, overrides) {
  return new Proxy({}, { get(_target, key) {
    if (Object.hasOwn(overrides, key)) return overrides[key];
    const value = Reflect.get(instance, key);
    return typeof value === 'function' ? value.bind(instance) : value;
  } });
}

// Core's public sheet façade exposes the workbook. The calculation command belongs
// to the SDK instance created for this editor and must not leak across remounts.
const recalculations = new WeakMap();
export async function recalculateSheet(editor) {
  await recalculations.get(editor)?.();
}

/** Configure the native Sheet instance in this editor iframe while Core starts it. */
export async function startSheetEditor(window, editor, language = 'zh-CN', namespaces = [], viewport) {
  const key = '@officeSDK/editor-sdk-sheet';
  const originalEntry = window[key];
  const sdk = await originalEntry;
  if (typeof sdk?.createSheetSDK !== 'function') return editor.start();

  // A local user may have no avatar. Sheet's default about:blank image fails the
  // view's image policy each time its notes panel mounts.
  const runtime = window.__RUNTIME_ENV__ ??= {};
  runtime.USER_DEFAULT_AVATAR ??= EMPTY_AVATAR;
  let watcher;
  const entry = {
    ...sdk,
    async createSheetSDK(options) {
      const requests = options.assets?.proxy?.interceptors?.request;
      if (requests) {
        // Sheet compares the live picture src with its upload token before committing
        // the real file reference. Only these two SDK state markers are identities.
        const resolve = requests.intercept.bind(requests);
        requests.intercept = request => UPLOAD_STATE.test(request.url) ? request : resolve(request);
      }
      // Shared Office controls have their own language catalogs.
      for (const name of new Set([...namespaces, 'sheet-sdk', 'sheet-calc-engine'])) {
        window.s18n?.getS18n(name)?.setLocale?.(language);
      }
      const instance = await sdk.createSheetSDK({ ...options, i18n: { ...options.i18n, language } });
      const content = instance.content;
      const formula = instance.formula;
      if (typeof formula?.recalculate === 'function') recalculations.set(editor, () => formula.recalculate());
      // Normal manual/AI changes and the pre-save recalculation both feed Kit.
      const api = {};
      let Delta, notify;
      if (viewport) {
        watcher = sheetViewport(window, instance, { ...viewport, async forward(sheet, growth) {
          if (!Delta || !notify || !content?.updateContent) return;
          const change = new Delta(viewportDelta(sheet, growth));
          await content.updateContent(change);
          viewport.publish(change.stringify(), () => notify(change));
        } });
        if (typeof instance.destroy === 'function') api.destroy = (...args) => {
          watcher.dispose();
          return instance.destroy(...args);
        };
      }
      if (content?.addChangeListener) {
        api.content = delegate(content, {
          addChangeListener: listener => content.addChangeListener(delta => {
            if (!Delta && typeof delta?.stringify === 'function') {
              Delta = delta.constructor;
              notify = listener;
              watcher?.schedule();
            }
            return listener(withFormulaCache(delta));
          }),
        });
      }
      if (formula?.getChangedFormulaCache) {
        api.formula = delegate(formula, {
          getChangedFormulaCache: async (...args) => {
            const result = await formula.getChangedFormulaCache(...args);
            return result?.changes ? { ...result, changes: withFormulaCache(result.changes) } : result;
          },
        });
      }
      return delegate(instance, api);
    },
  };
  window[key] = entry;
  try {
    const started = await editor.start();
    watcher?.start();
    return started;
  } catch (error) {
    watcher?.dispose();
    throw error;
  }
  finally { if (window[key] === entry) window[key] = originalEntry; }
}

/** `modoc-assets:/media/<name>` (or `modoc-assets://media/<name>`) → Kit's reference form, else undefined. */
export function sheetMediaReference(url) {
  if (typeof url !== 'string' || !url.startsWith(SCHEME)) return undefined;
  const rest = url.slice(SCHEME.length).replace(/^\/+/, '').split(/[?#]/, 1)[0];
  if (!rest.startsWith('media/')) return undefined;
  let name;
  try { name = decodeURIComponent(rest.slice('media/'.length)); } catch { return undefined; }
  return /^[A-Za-z0-9._-]+$/.test(name) && !name.startsWith('.') ? `${SCHEME}/media/${name}` : undefined;
}


const WORKER_SHIM = `/* ${SHIM_MARK} */
(() => {
  const pending = new Map();
  let next = 1;
  const nativeAdd = self.addEventListener.bind(self);
  nativeAdd('message', event => {
    const data = event.data;
    if (!data || data.kind !== 'kit-result') return;
    const settle = pending.get(data.id);
    if (settle) { pending.delete(data.id); settle(data); }
  });
  try {
    self.addEventListener = function (type, listener, options) {
      if (type !== 'message' || typeof listener !== 'function') return nativeAdd(type, listener, options);
      return nativeAdd(type, function (event) {
        const data = event && event.data;
        if (data && (data.kind === 'kit-result' || data.kind === 'kit-fetch')) return;
        return listener.call(this, event);
      }, options);
    };
  } catch (error) { void error; }
  const nativeFetch = fetch.bind(self);
  self.fetch = function (input, init) {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.toString() : (input && input.url) || '';
    if (!url.startsWith('${SCHEME}')) return nativeFetch(input, init);
    const id = String(next++);
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => { if (pending.delete(id)) reject(new Error('media fetch timed out')); }, 30000);
      pending.set(id, data => {
        clearTimeout(timer);
        resolve(new Response(data.ok ? new Uint8Array(data.bytes) : null, { status: data.ok ? 200 : (data.status || 404), headers: data.contentType ? { 'content-type': data.contentType } : undefined }));
      });
      self.postMessage({ kind: 'kit-fetch', id, url });
    });
  };
})();
`;

/** Only the Sheet image worker gets the shim: a script that fetches by request key and listens for messages. */
export function injectWorkerSource(source, mime = '') {
  if (source.includes(SHIM_MARK)) return source;
  if (mime && !mime.includes('javascript') && !mime.includes('ecmascript')) return source;
  if (!source.includes('requestKey') || !source.includes('fetch(')) return source;
  if (!source.includes('addEventListener("message"') && !source.includes("addEventListener('message'")) return source;
  return `${WORKER_SHIM}\n${source}`;
}

/**
 * Installs the bridge on `window`. `read(reference, purpose)` returns `{ ok, status, contentType, bytes }`
 * for a Kit reference. The SDK only asks this way for pictures it draws, so the purpose is always `display`
 * (as in the reference Host); downloads go through the editor's own resolved URLs. Returns an uninstall
 * function (tests; the page keeps it for its lifetime).
 */
export function installSheetMediaBridge(window, read) {
  const { Blob: NativeBlob, Worker: NativeWorker } = window;
  const nativeFetch = window.fetch.bind(window);
  const answer = (url, purpose) => {
    const reference = sheetMediaReference(url);
    return reference ? read(reference, purpose).catch(() => ({ ok: false, status: 404 })) : Promise.resolve({ ok: false, status: 404 });
  };
  window.fetch = (input, init) => {
    const url = typeof input === 'string' ? input : input instanceof window.URL ? input.href : input?.url ?? '';
    if (!url.startsWith(SCHEME)) return nativeFetch(input, init);
    return answer(url, 'display').then(asset => new window.Response(asset.ok ? asset.bytes : null, { status: asset.ok ? 200 : asset.status || 404, headers: asset.contentType ? { 'content-type': asset.contentType } : undefined }));
  };
  function KitBlob(parts, options) {
    const text = Array.isArray(parts) && parts.every(part => typeof part === 'string') ? parts.join('') : null;
    if (text !== null) {
      const injected = injectWorkerSource(text, options?.type ?? '');
      if (injected !== text) return new NativeBlob([injected], { type: options?.type || 'application/javascript' });
    }
    return new NativeBlob(parts ?? [], options);
  }
  KitBlob.prototype = NativeBlob.prototype;
  function KitWorker(url, options) {
    let script = url;
    const prefix = 'data:application/javascript,';
    if (typeof script === 'string' && script.startsWith(prefix)) {
      const source = decodeURIComponent(script.slice(prefix.length));
      const injected = injectWorkerSource(source, 'application/javascript');
      if (injected !== source) script = `${prefix}${encodeURIComponent(injected)}`;
    }
    const worker = new NativeWorker(script, options);
    worker.addEventListener('message', event => {
      const data = event.data;
      if (!data || data.kind !== 'kit-fetch' || !data.id || typeof data.url !== 'string') return;
      void answer(data.url, 'display').then(asset => {
        const bytes = asset.ok && asset.bytes ? new Uint8Array(asset.bytes) : undefined;
        worker.postMessage({ kind: 'kit-result', id: data.id, ok: Boolean(bytes), status: asset.status, contentType: asset.contentType, bytes }, bytes ? [bytes.buffer] : []);
      });
    });
    return worker;
  }
  KitWorker.prototype = NativeWorker.prototype;
  window.Blob = KitBlob;
  window.Worker = KitWorker;
  return () => { window.fetch = nativeFetch; window.Blob = NativeBlob; window.Worker = NativeWorker; };
}
