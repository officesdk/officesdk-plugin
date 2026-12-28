import {measureOfficePreview} from './qa-layout.mjs';
import { officeRibbonTerms } from './ribbon-terms.mjs';
import {startWriter, writerRulerPreference} from './writer-start.mjs';
import {rememberFileZoom,restoreFileZoom,withZoomMenu} from '../../../workspace/file-zoom.mjs';
import {alignFirstWriterPage, applyCompletedView, releaseWriterOrigin} from '../../../workspace/completed-view.mjs';
import { executeRibbonAction } from '../../../workspace/ribbon-actions.mjs';
import { createFrameChannel, quietModals, serveAgent } from './frame.mjs';

export { quietModals };
import { createWriterImages } from './kit-writer-images.mjs';
import { installSheetMediaBridge, sheetMediaReference, startSheetEditor, recalculateSheet } from './kit-sheet-assets.mjs';
import { createSelectionFeature, createSelectionUi } from './selection-ui.mjs';
import { installEditorChrome } from './editor-chrome.mjs';
import { installWriterOutline } from './writer-outline.mjs';
import { createPendingReviews } from './pending-reviews.mjs';

/**
 * The editor page for a Kit view (spec §12.4, §13.3): office-kit's editor package mounts the suite, every local
 * change is numbered and sent to the Host in order, and the Host forwards it to Kit. The page never sees
 * Kit, its work directory or file passwords. When the Host refuses a change (a gap, a fault, a restarted
 * Kit) the page rebuilds the editor from the Host's current content.
 *
 * URL: <prefix>/kit/static/page/index.html?view=<id>&revision=<n>&parentOrigin=<origin>[&lang=<en|zh>]
 */
/** What the read-only refusal calls the open file. */
const SUITE_NOUN = { presentation: 'presentation', document: 'document', sheet: 'spreadsheet' };
/** Input that means the user is working in the editor; a change before any of it (or an AI edit) is the editor's own. */
export const ACT_EVENTS = Object.freeze(['keydown', 'beforeinput', 'input', 'compositionstart', 'paste', 'cut', 'drop', 'pointerdown', 'mousedown', 'touchstart', 'contextmenu']);
const RUNTIME_SCRIPTS = ['shared/react.js', 'shared/react-dom.js', 'shared/react-aliases.js'];

// Only the trusted Shimo Office view metadata supplies hostEditor. A different
// runtime alone does not imply a different editor, and missing versions stay strict.
export function usesSharedCatalog(hostEditor, release) {
  if (!hostEditor || typeof hostEditor !== 'object' || !release) return false;
  const known = value => typeof value === 'string' && /^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.+-]+)?$/.test(value);
  const differs = (actual, pinned) => known(actual) && known(pinned) && actual !== pinned;
  if ('version' in hostEditor) return differs(hostEditor.version, release.version);
  return ['writer', 'presentation'].some(suite => differs(hostEditor[suite], release.editors?.[suite]?.version));
}

/** What each suite's editor needs beyond the common options (office-kit editor package contracts). */
export function suiteMountOptions({ suite, mode, user, language, nextChangeSetRevision }) {
  const editing = mode === 'edit';
  // Shared toolbar components require React in all three suites. Sheet takes
  // a user only for editing (its read-only mode refuses edit options).
  return {
    language,
    runtimeScripts: RUNTIME_SCRIPTS,
    ...(editing && suite !== 'sheet' && { nextChangeSetRevision }),
    ...((suite === 'document' || (suite === 'sheet' && editing)) && user && { user: { uid: user.uid, name: user.name } }),
    // Sheet stays on its current (new) UI: no switch to the old one, and no feedback entry (no feedbackUrl). office-kit's
    // editor page takes `ui.versionSwitch` since 0.3.0-rc.1 (office-kit request K18); 0.2.4 and earlier refuse `ui`.
    ...(suite === 'sheet' && { ui: { versionSwitch: { disabled: true } } }),
  };
}

/**
 * DOCX opens with the whole first page visible, as Core's preview does. The Writer SDK has no zoom API in this mode, so the page
 * runs the SDK's own status-bar command, found by its language-independent hooks. Missing → default zoom.
 */
export async function fitWholeWriterPage(document, { timeoutMs = 5000, wait = ms => new Promise(resolve => setTimeout(resolve, ms)) } = {}) {
  for (let waited = 0; waited <= timeoutMs; waited += 100) {
    const zoom = document.querySelector('.editor-statusbar__zoom-value');
    if (zoom) {
      return withZoomMenu(document, zoom, async () => {
        for (let tries = 0; tries < 20; tries++) {
          const item = document.querySelector('[data-menu-binding-token="root:fit-whole-page"]');
          if (item) { item.click(); return true; }
          await wait(50);
        }
        return false;
      });
    }
    await wait(100);
  }
  console.warn('officesdk: whole page zoom unavailable; opening at the default zoom');
  return false;
}

/** The media kind each suite's Kit store expects for an inserted file (sheet takes none). */
export function attachmentKind(editorModule, suite, bucket, mime) {
  if (suite === 'presentation') return editorModule.presentationResourceCategory(bucket, mime);
  if (suite === 'document') return bucket === 'images' ? 'image' : 'embedding';
  return undefined;
}

export class PageError extends Error {
  constructor(code, message, { rebuild = false } = {}) { super(message); this.name = 'PageError'; this.code = code; this.rebuild = rebuild; }
}

async function call(fetchImpl, url, init) {
  const response = await fetchImpl(url, { credentials: 'same-origin', ...init });
  if (response.ok) return response;
  const body = await response.json().catch(() => ({}));
  throw new PageError(body.error ?? 'unavailable', body.message ?? `Request failed: ${response.status}`, { rebuild: body.rebuild === true || response.status === 404 });
}

/**
 * Sends numbered changes one at a time. A refused change stops the queue and reports `onRebuild`; the
 * page then starts a new sequence from 0 after the Host's content reload.
 */
export function createChangeQueue({ send, onAccepted = () => {}, onRebuild = () => {} }) {
  let seq = 0, chain = Promise.resolve(), stopped = false, generation = 0;
  return {
    push(change, tag) {
      if (stopped) return;
      const mine = generation, number = seq++;
      chain = chain.then(async () => {
        if (stopped || mine !== generation) return;
        try { await send(number, change, tag); onAccepted(number, tag); }
        catch (error) { if (!stopped) { stopped = true; onRebuild(error); } }
      });
    },
    /** Resolves when every change pushed so far has its Host result. */
    idle: () => chain,
    get sent() { return seq; },
    get stopped() { return stopped; },
    restart() { generation++; seq = 0; stopped = false; chain = Promise.resolve(); },
  };
}

// The embedding host selects the UI language independently of the document's content.
export function pageLocale(params, document) {
  const lang = params?.get?.('lang') || document?.documentElement?.lang || document?.defaultView?.navigator.language || 'en';
  return /^zh(?:[-_]|$)/i.test(lang) ? 'zh' : 'en';
}

export async function startKitPage({ window, document, fetch: fetchImpl = window.fetch.bind(window), loadEditor, createAgent }) {
  quietModals(window);
  const params = new URL(window.location.href).searchParams;
  const playbackFrame = params.get('playback') === '1' ? window.frameElement : null;
  const loadingScreen = document.querySelector?.('#office-editor-loading');
  const setLoading = visible => { if (loadingScreen) loadingScreen.hidden = !visible; };
  if (params.get('playback') === '1' && !playbackFrame?.hasAttribute('data-officesdk-playback')) { setLoading(false); return; }
  const viewId = params.get('view');
  const revision = Number(params.get('revision') ?? 0);
  const locale = pageLocale(params, document);
  if(document.documentElement) document.documentElement.lang=locale;
  if (!viewId) { setLoading(false); throw new Error('The page needs a view'); }
  loadingScreen?.setAttribute('aria-label', locale === 'en' ? 'Loading document…' : '正在加载文档…');
  setLoading(true);
  const base = new URL(`../../v/${encodeURIComponent(viewId)}/`, window.location.href);
  const staticRoot = new URL('../', window.location.href);
  const lifetime = new AbortController();
  // The desktop can choose a different scheme from the OS. Only its embedding window may update the chrome.
  if (!playbackFrame && document.documentElement?.dataset) {
    const root = document.documentElement;
    const parentOrigin = params.get('parentOrigin') || window.location.origin;
    const embeddingFrame = window.frameElement;
    const initial = embeddingFrame && embeddingFrame.ownerDocument.defaultView.getComputedStyle(embeddingFrame).getPropertyValue('--office-scheme').trim();
    root.dataset.officeTheme = initial || (window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
    window.addEventListener('message', event => {
      if (event.source !== window.parent || event.origin !== parentOrigin || event.data?.type !== 'officesdk:workspace-theme') return;
      const scheme = event.data.scheme;
      if (scheme === 'light' || scheme === 'dark') root.dataset.officeTheme = scheme;
    }, { signal: lifetime.signal });
  }
  const channel = createFrameChannel({ window, id: viewId, revision, parentOrigin: params.get('parentOrigin'), signal: lifetime.signal });
  try {
    const editorModule = await loadEditor(new URL('editor/bundle/offline-editor.js', staticRoot).href);
    const meta = await (await call(fetchImpl, new URL('meta', base))).json();
    const rulers = meta.suite === 'document' && writerRulerPreference(window, meta.writerRulers, visible => {
      void call(fetchImpl, new URL('writer-rulers', base), {
        method: 'POST', body: JSON.stringify({visible}), keepalive: true,
      }).catch(() => console.warn('officesdk: could not store the ruler setting'));
    });
    const reviewUrl = new URL('reviews', base);
    const reviews = meta.reviewHistory && createPendingReviews(
      await (await call(fetchImpl, reviewUrl)).json(),
      async patch => (await call(fetchImpl, reviewUrl, {method:'POST', headers:{'content-type':'application/json'}, body:JSON.stringify(patch)})).json(),
      reviewSaveFailed => channel.notify('document-ui', {reviewSaveFailed}),
    ) || undefined;
    if (meta.suite === 'sheet') {
      // The Sheet SDK reads pictures by their raw reference and needs the icon faces the resources stripped.
      installSheetMediaBridge(window, async (reference, purpose) => {
        const response = await fetchImpl(new URL(`media/${encodeURIComponent(reference)}?purpose=${purpose}`, base), { credentials: 'same-origin' });
        return { ok: response.ok, status: response.status, contentType: response.headers.get('content-type') ?? undefined, bytes: response.ok ? await response.arrayBuffer() : undefined };
      });
      const fonts = document.createElement('link');
      fonts.rel = 'stylesheet';
      fonts.href = new URL('fonts/sheet-host-fonts.css', staticRoot).href;
      document.head.append(fonts);
    }
    const resourcesBase = new URL('resources/', staticRoot).href;
    const rawCatalog = await (await call(fetchImpl, new URL('catalog.json', resourcesBase))).json();
    const catalog = meta.hostEditor && usesSharedCatalog(meta.hostEditor, editorModule.getReleaseInfo?.())
      ? editorModule.parseSharedResourceCatalog(rawCatalog)
      : editorModule.parseResourceCatalog(rawCatalog);
    const sheetLanguage = locale === 'en' ? 'en-US' : 'zh-CN';
    const sheetCatalog = meta.suite === 'sheet' && catalog.sharedLocales?.[sheetLanguage];
    const sheetDictionary = 'sdk-sheet/locales/lizard-service-excel-sdk/' + sheetLanguage + '.js';
    if (window.MutationObserver) officeRibbonTerms(document, sheetLanguage);
    const root = document.getElementById('editor-root');
    if (meta.suite === 'pdf' && meta.mode === 'view') {
      // PDF previews have no edit mode. Keep native search, navigation and zoom.
      const style = document.createElement('style');
      style.textContent = '#editor-root .pdf-ribbon .toolbar-ribbon-header__mode-button{display:none!important}';
      document.head.append(style);
    }
    const preparingPresentation = (meta.preparingPresentation === true || !!meta.qaPreview) && meta.suite === 'presentation' && meta.mode === 'view';
    // Mount the same native slide sorter used during generation, while the host
    // holds only a read lease on its blank template. Input belongs to the output
    // document once its own file resource replaces this view.
    const displayMode = preparingPresentation ? 'edit' : meta.mode;
    if (preparingPresentation) {
      root.inert = true;
      root.setAttribute('aria-busy','true');
    }
    const generationMode = params.get('generation');
    const initiallyBlank = ['project','meeting','proposal','template','letter'].includes(generationMode) && meta.suite === 'document' && meta.mode === 'edit';
    const initiallyBlankDeck = ['ppt-template','ppt-resume'].includes(generationMode) && meta.suite === 'presentation' && meta.mode === 'edit';
    if (initiallyBlank || initiallyBlankDeck) root.style.visibility = 'hidden';
    // The editor only reads resources under `assets.baseUrl`, so each reference becomes one path segment there.
    // The editor's asset proxy resolves every URL the SDK requests, including one it already resolved and
    // extended (Sheet adds `?sm_xform=` for thumbnails): a URL under this view's media/ stays as it is.
    let writerImages;
    const mediaBase = new URL('media/', base);
    const mediaUrl = reference => {
      if (typeof reference === 'string' && reference.startsWith(mediaBase.href)) return reference;
      const kitReference = meta.suite === 'sheet' ? sheetMediaReference(reference) ?? reference : reference;
      return new URL(encodeURIComponent(kitReference), mediaBase).href;
    };

    const fontProvider = {
      async getSystemCatalog(options) {
        try { return editorModule.parseSystemFontCatalog(await (await call(fetchImpl, new URL('../../fonts/catalog', base), { signal: options?.signal })).json()); }
        catch (error) { options?.signal?.throwIfAborted(); return { status: 'unavailable', reason: 'query-failed' }; }
      },
      async readResource(resourceId, options) {
        const response = await call(fetchImpl, new URL(`../../fonts/file?resourceId=${encodeURIComponent(resourceId)}`, base), { signal: options?.signal });
        return new Uint8Array(await response.arrayBuffer());
      },
    };
    const attachmentStore = {
      async store({ bucket, name, mime, file, signal }) {
        const suffix = /\.([a-z0-9]{1,8})$/i.exec(name ?? '')?.[1]?.toLowerCase();
        // Kit's DOCX exporter registers JPEG content types under .jpeg.
        const extension = meta.suite === 'document' && bucket === 'images' && suffix === 'jpg' ? 'jpeg' : suffix;
        if (!extension) throw new Error('This file type cannot be inserted.');
        const kind = attachmentKind(editorModule, meta.suite, bucket, mime);
        const response = await call(fetchImpl, new URL(`media?extension=${extension}${kind ? `&kind=${kind}` : ''}`, base), { method: 'POST', body: await file.arrayBuffer(), signal, headers: { 'content-type': 'application/octet-stream' } });
        return { resourceRef: (await response.json()).reference };
      },
      async cancel(resourceRef) { await call(fetchImpl, new URL(`media?reference=${encodeURIComponent(resourceRef)}`, base), { method: 'DELETE' }); },
    };

    // Some native shells own persistence. Those hosts have no Kit zoom endpoint.
    const hostZoom = params.get('zoomOwner') === 'host';
    let initialZoom;
    const writerTaskMode=meta.suite==='document' && meta.mode==='edit' && meta.writerMenuZoom && !hostZoom;
    const creatingWriter=writerTaskMode && (initiallyBlank || params.get('writerGeneration')==='1');
    let writerTask, changingZoom=false;
    const zoomControl=()=>root.querySelector('.editor-statusbar__zoom-value');
    const percent=()=>parseFloat(zoomControl()?.textContent);
    const viewport=()=>root.querySelector('.writer-document-preview__scroll');
    const painted=()=>new Promise(resolve=>window.requestAnimationFrame(()=>window.requestAnimationFrame(resolve)));
    // A temporary whole-page view belongs to this editor and turn, not the
    // file's saved preference. A user zoom during the turn takes precedence.
    async function automaticZoom(work){
      changingZoom=true;
      try { return await work(); }
      finally { changingZoom=false; }
    }
    // Fit-page is live: resizes and review panels can change its percentage.
    // Only a real zoom gesture may turn a transient fit into a file preference.
    if(writerTaskMode){
      const zoomIntent=event=>{
        if(!writerTask || !event.isTrusted || changingZoom)return;
        const modifier=event.ctrlKey || event.metaKey;
        const controls=event.target?.closest?.('.editor-statusbar__zoom,.writer-statusbar__zoom-dropdown,[class*="editor-statusbar__zoom-"],[data-menu-binding-token^="root:fit-"],[data-menu-binding-token^="root:zoom"]');
        if(controls || (modifier && (event.type==='wheel' || ['+','=','-','0'].includes(event.key))) || event.type==='gesturechange')
          writerTask.inputAt=window.performance.now();
      };
      for(const type of ['pointerdown','input','keydown','wheel','gesturechange'])
        window.addEventListener(type,zoomIntent,{capture:true,passive:true,signal:lifetime.signal});
    }
    async function startWriterTask(creating=false){
      if(!writerTaskMode || writerTask || lifetime.signal.aborted)return;
      releaseWriterOrigin(document);
      const scroll=viewport();
      const task=writerTask={previous:creating?meta.previousZoom:percent(),
        left:scroll?.scrollLeft??0,top:scroll?.scrollTop??0};
      task.fitting=automaticZoom(async()=>{
        if(!zoomControl() || zoomControl().disabled)return false;
        const applied=await fitWholeWriterPage(document,{timeoutMs:300});
        await painted();
        if(applied && creating)viewport()?.scrollTo({left:0,top:0,behavior:'instant'});
        return applied;
      }).catch(()=>false);
      await task.fitting;
    }
    async function finishWriterTask(revisionEdit){
      const task=writerTask;
      if(!task)return revisionEdit?true:undefined;
      await task.fitting;
      if(task.manual){writerTask=undefined;return true;}
      if(lifetime.signal.aborted)return false;
      if(task.previous>0){
        const ok=await automaticZoom(async()=>{
          const control=zoomControl();
          if(!control||control.disabled)return false;
          if(percent()!==task.previous&&!await restoreFileZoom(document,control,task.previous))return false;
          await painted();
          if(revisionEdit)viewport()?.scrollTo({left:task.left,top:task.top,behavior:'instant'});
          else alignFirstWriterPage(document);
          return percent()===task.previous;
        });
        if(ok)writerTask=undefined;
        return ok;
      }
      return undefined;
    }
    let editor, agent, selection, chrome, rebuilding = null, dirtyNotified = false, printing = false, historyOff, lastHistory;
    let writerOutline, hostFocus = false;
    // Until someone acts on the document — the user's input in the page, or an AI or toolbar operation — a change is
    // the editor's own load-time housekeeping (the Sheet SDK clears its calc-csr data after the first render). Kit
    // takes it to stay in step with the editor, but it is no edit: nothing turns unsaved and nothing is written back.
    let acted = false;
    const act = event => { if (event?.isTrusted !== false) acted = true; };
    for (const type of ACT_EVENTS) window.addEventListener?.(type, act, { capture: true, signal: lifetime.signal });
    // A press in the editor (its ribbon keeps focus, so the parent sees no blur) closes the P area's open menus and
    // the update bubble: the parent cannot listen inside this cross-origin page, so the page says so. Nothing is held.
    window.addEventListener?.('pointerdown', event => { if (event?.isTrusted !== false) channel.notify('press'); }, { capture: true, signal: lifetime.signal });
    // PPT's editor history, for the toolbar's undo/redo (Writer and Sheet do not expose theirs). The availability
    // getters are the editor's own, read after each state change; without them nothing is announced.
    const presentationInternals = () => { try { return meta.suite === 'presentation' ? editor?.api?.presentation?.editorInternals?.() : undefined; } catch { return undefined; } };
    const pushHistory = () => {
      const document = presentationInternals()?.getDocument?.();
      if (!document || !('canUndo' in document)) return;
      const next = { canUndo: meta.mode === 'edit' && document.canUndo === true, canRedo: meta.mode === 'edit' && document.canRedo === true };
      if (lastHistory?.canUndo === next.canUndo && lastHistory?.canRedo === next.canRedo) return;
      lastHistory = next;
      channel.notify('history', next);
    };
    const watchHistory = () => {
      historyOff?.();
      historyOff = undefined;
      lastHistory = undefined;
      const internals = presentationInternals();
      if (typeof internals?.on !== 'function') return;
      const offs = ['state-change', 'commit'].map(event => internals.on(event, pushHistory));
      historyOff = () => { for (const off of offs) off?.(); };
      pushHistory();
    };
    const queue = createChangeQueue({
      send: (seq, change, tag) => call(fetchImpl, new URL('change', base), { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ seq, format: change.format, body: change.body, ...(tag?.inert && { inert: true }) }) }),
      // The editor's own load-time change is in Kit now, but the document is no more edited than before.
      onAccepted: (number, tag) => { if (tag?.inert) return; void selection?.contentChanged(); channel.notify('dirty', { dirty: true, editRevision: queue.sent, ...(tag?.manual && { manual: true }) }); dirtyNotified = true; },
      onRebuild: error => { void rebuild(error); },
    });

    async function createEditor(container, mode, editableFile, store = attachmentStore) {
      const content = await call(fetchImpl, new URL('content', base));
      const nextChangeSetRevision = Number(content.headers.get('x-next-change-set-revision'));
      const text = await content.text();
      const { runtimeScripts, ...suiteOptions } = suiteMountOptions({ suite: meta.suite, mode, user: meta.user, nextChangeSetRevision,
        language: locale === 'en' ? 'en-US' : 'zh-CN' });
      return editorModule.createOfflineEditor({
        container, suite: meta.suite, content: text, mode: mode === 'edit' ? 'edit' : 'readonly', ...suiteOptions,
        // The pinned offline adapter takes zh-CN for Sheet. The native Sheet SDK
        // selects the host language when it starts, using the same signed catalog.
        ...(meta.suite === 'sheet' && { language: 'zh-CN' }),
        file: { name: meta.name }, direction: 'ltr', fontProvider,
        resources: { baseUrl: resourcesBase, catalog, ...(runtimeScripts && { runtimeScripts }),
          ...(sheetCatalog && sheetLanguage !== 'zh-CN' && { sharedLocaleScripts: [sheetCatalog.path, sheetDictionary] }), signal: lifetime.signal },
        assets: { baseUrl: mediaBase.href, resolveReadUrl: mediaUrl },
        ...(editableFile && { attachment: { store } }),
      });
    }

    // Playback uses the native workbench in its own iframe. Closing the frame releases
    // the SDK's global listeners without disturbing the reader or its scroll position.
    if (playbackFrame) {
      if (meta.mode !== 'view' || meta.suite !== 'presentation') throw new PageError('unsupported-operation', 'Slide show requires a presentation in read mode.');
      root.inert = true;
      root.style.visibility = 'hidden';
      const player = await createEditor(root, 'edit', false);
      await player.start();
      // This copy has no change or save handlers and receives no attachment store.
      const end = () => playbackFrame.dispatchEvent(new Event('officesdk-playback-end'));
      document.addEventListener('fullscreenchange', () => {
        if (!document.fullscreenElement) end();
      });
      window.addEventListener('keydown', event => {
        if (event.key === 'Escape') end();
      }, true);
      await player.api.presentation.getJsApi().PowerPoint.Presentation.start();
      root.inert = false;
      root.style.visibility = '';
      window.focus();
      setLoading(false);
      playbackFrame.dispatchEvent(new Event('officesdk-playback-ready'));
      return;
    }

    let readingShow;
    async function playReadOnly() {
      if (readingShow) return;
      const player = document.createElement('iframe');
      const url = new URL(window.location.href);
      url.searchParams.set('playback', '1');
      player.src = url.href;
      player.title = locale === 'en' ? 'Slide show' : '幻灯片放映';
      player.allowFullscreen = true;
      player.dataset.officesdkPlayback = '';
      player.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;border:0;background:black;z-index:2147483647';
      readingShow = player;
      const events = new AbortController();
      let settle;
      const ready = new Promise(resolve => { settle = resolve; });
      const close = () => {
        if (readingShow !== player) return;
        events.abort();
        player.remove();
        readingShow = undefined;
        settle();
      };
      document.addEventListener('fullscreenchange', () => {
        if (!document.fullscreenElement) close();
      }, { signal: events.signal });
      player.addEventListener('officesdk-playback-end', close, { signal: events.signal });
      player.addEventListener('officesdk-playback-ready', () => settle(), { signal: events.signal });
      player.addEventListener('officesdk-playback-error', e => settle(e.detail), { signal: events.signal });
      const unavailable = locale === 'en' ? 'Could not open the slide show. Try again.' : '放映未能打开，请重试。';
      player.addEventListener('error', () => settle(unavailable), { signal: events.signal });
      const timeout = window.setTimeout(() => settle(unavailable), 30_000);
      document.body.append(player);
      try {
        await player.requestFullscreen();
        const error = await ready;
        if (error) throw new PageError('unavailable', error);
      } catch (error) {
        close();
        throw error;
      } finally {
        window.clearTimeout(timeout);
      }
    }

    async function mount(writerPosition) {
      const images = meta.suite === 'document' && meta.mode === 'edit' ? createWriterImages(attachmentStore, async () => {
        await queue.idle();
        if (queue.stopped || rebuilding || writerImages !== images) throw new PageError('stage-failed', 'The picture did not reach the document service.');
      }) : undefined;
      writerImages = images;
      const created = await createEditor(root, displayMode, meta.mode === 'edit', images?.attachmentStore);
      // Whether a change is the user's is decided when the editor makes it, not when the Host accepts it.
      let viewportBody;
      created.on('change', change => {
        if (preparingPresentation) return;
        const applying = agent?.applying === true;
        if (applying) acted = true;
        const inert = !acted || (viewportBody !== undefined && viewportBody === change.body);
        const manual = !applying && !inert;
        if (manual) agent?.handOff?.();
        queue.push(images ? images.change(change) : change, { manual, ...(inert && { inert: true }) });
      });
      // A fault while the editor is still mounting fails the mount itself (start() rejects); only a mounted editor rebuilds.
      created.on('transferFault', () => { if (editor === created) void rebuild(new PageError('unavailable', 'A change could not be delivered.', { rebuild: true })); });
      created.on('saveIntent', () => channel.notify('save-request', { editRevision: queue.sent }));
      if (meta.suite === 'sheet') await startSheetEditor(window, created, sheetLanguage, sheetCatalog?.namespaces, {
        root, signal: lifetime.signal, editable: meta.mode === 'edit',
        publish(body, notify) {
          viewportBody = body;
          try { notify(); } finally { viewportBody = undefined; }
        },
      });
      else if (meta.suite === 'document' && window.MutationObserver) {
        const collapseComments = meta.ribbonComments === true && (!writerPosition || writerPosition.commentsHidden);
        await startWriter(created, root, lifetime.signal, rulers.visible, collapseComments);
      }
      else await created.start();
      editor = created;
      if (meta.mode === 'edit' && window.MutationObserver) {
        chrome?.dispose();
        chrome = installEditorChrome({ root, window, document, suite: meta.suite, ribbonComments: meta.ribbonComments,
          commentUser:meta.ribbonComments === true && meta.suite === 'document' ? meta.user : undefined, locale, signal: lifetime.signal, onWebsite:()=>channel.notify('open-website'), onGeometry:()=>selection?.layoutChanged(), onStatusInset: dockBottom => channel.notify('document-ui', { dockBottom }) });
        // Restore the ribbon before locking slide input or measuring the Writer page.
        if (meta.suite === 'presentation' || (meta.suite === 'document' && meta.ribbonComments === true)) await chrome.ready;
      }
      if (meta.suite === 'document') {
        if (window.MutationObserver) {
          writerOutline = installWriterOutline({root, window, document, locale, rulers,
            onOutlineOpen:()=>channel.notify('document-ui',{outlineOpened:true}),
            documentName: meta.writerOutlineTree === true ? meta.name : undefined, signal: lifetime.signal});
          writerOutline.focusMode(hostFocus);
        }
        // Limit the font correction to our meeting template; it survives opening an already saved file.
        try {
          await editor.api.writer.Word.run(async ctx => {
            const styles = ctx.document.getStyles(); styles.load('items/nameLocal'); await ctx.sync();
            if (Array.from(styles.items).some(item => String(item.nameLocal) === 'OfficeSDK Meeting Font'))
              root.setAttribute('data-meeting-font-fix', '');
          });
        } catch (error) { console.warn('officesdk: meeting font detection unavailable', error); }
        // Reflowing revisions after hiding comment balloons briefly disables zoom.
        // A click during that interval silently loses the user's saved percentage.
        if (meta.ribbonComments === true) {
          for (let i = 0; i < 30 && !lifetime.signal.aborted && root.querySelector('.editor-statusbar__zoom-value')?.disabled; i++) {
            await new Promise(resolve => setTimeout(resolve, 16));
          }
        }
        if(creatingWriter && !writerPosition){
          initialZoom=startWriterTask(true);
        }else if(!writerPosition && !meta.previousZoom && !(hostZoom && params.has('previousZoom'))){
          initialZoom=meta.writerMenuZoom ? applyCompletedView(document,'document',undefined,undefined,true,editor.api?.writer?.Word) : fitWholeWriterPage(document);
        }
      }
      if(!preparingPresentation&&!playbackFrame&&(!hostZoom||writerPosition)){
        // Observe the new automatic scale without recording it as a manual choice.
        initialZoom=Promise.resolve(initialZoom).then(()=>rememberFileZoom(document,meta.suite,writerPosition?.zoom ?? (creatingWriter ? percent() : meta.previousZoom) ??
          (meta.writerMenuZoom ? parseFloat(root.querySelector('.editor-statusbar__zoom-value')?.textContent) : undefined),
          value=>{
            if(hostZoom||changingZoom)return;
            if(writerTask && !writerTask.manual){
              if(writerTask.inputAt===undefined || window.performance.now()-writerTask.inputAt>800)return;
              writerTask.manual=true;
            }
            return call(fetchImpl,new URL('zoom',base),{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({value})});
          })).catch(()=>{});
      }
      if(creatingWriter)await initialZoom;
      if (writerPosition || (!creatingWriter && meta.suite === 'document' && meta.previousZoom)) {
        await initialZoom;
        await new Promise(resolve => window.requestAnimationFrame(() => window.requestAnimationFrame(resolve)));
        // Writer centers a restored zoom. Only a live recovery has a reading position to preserve.
        if (writerPosition) {
          releaseWriterOrigin(document);
          root.querySelector('.writer-document-preview__scroll')?.scrollTo({...writerPosition.offset, behavior:'instant'});
        } else alignFirstWriterPage(document);
      }
      watchHistory();
      agent = createAgent?.({ editor, document, channel, view: base, locale, writerImages: images });
      if (meta.mode === 'edit' && document.body && agent && (meta.suite === 'presentation' || typeof agent.readSelection === 'function')) {
        selection = createSelectionFeature({ ui: createSelectionUi(document, { locale }), agent, window, document, reviews,
          allowSelection: typeof agent.readSelection === 'function', notify: (event, payload) => channel.notify(event, payload) });
      }
    }

    /** The Host refused a change or Kit restarted: reload from the Host and mount a new editor. */
    function rebuild(cause) {
      rebuilding ??= (async () => {
        setLoading(true);
        try {
          // Recover the same live Writer view at the user's reading position.
          const scroll = meta.suite === 'document' && root.querySelector('.writer-document-preview__scroll');
          const zoom = scroll && parseFloat(root.querySelector('.editor-statusbar__zoom-value')?.textContent);
          const writerPosition = scroll && zoom > 0 ? {zoom,
            commentsHidden: !!root.querySelector('.toolbar-ribbon-header__comment-button[aria-pressed="false"]'),
            offset:{left:scroll.scrollLeft, top:scroll.scrollTop}} : undefined;
          selection?.dispose();
          selection = undefined;
          chrome?.dispose();
          chrome = undefined;
          writerOutline?.dispose();
          writerOutline = undefined;
          agent?.dispose?.();
          agent = undefined;
          historyOff?.();
          historyOff = undefined;
          await editor?.destroy().catch(() => {});
          editor = undefined;
          root.replaceChildren();
          // A change still on its way must land (or fail) before the Host restarts the sequence at 0.
          await Promise.race([queue.idle(), new Promise(resolve => setTimeout(resolve, 5000))]);
          queue.restart();
          await mount(writerPosition);
          // Untouched, the reloaded editor holds no edit of anyone's: the document stays clean.
          if (acted || dirtyNotified) channel.notify('dirty', { dirty: true, editRevision: 0, manual: true, recovered: true });
        } catch (error) {
          // The view itself is gone (Kit restarted): the parent reopens the document.
          channel.notify('failed', { message: error?.message ?? 'The editor could not recover.', rebuild: true });
        } finally { setLoading(false); rebuilding = null; }
      })();
      return rebuilding;
    }

    const delivered = async running => {
      const result = await running;
      await queue.idle();
      if (queue.stopped) throw new PageError('stage-failed', 'The edit did not reach the document service; the editor is reloading.');
      // The edit has already reached Kit. Report storage errors in the review
      // sidebar without making the model repeat an applied document mutation.
      await reviews?.flush().catch(() => {});
      return { ...result, editRevision: queue.sent };
    };

    // Model calls can overlap. Mutations of a single live document are validated and committed in order of arrival.
    let writes=Promise.resolve();
    const commit=(signal,run)=>{
      const result=writes.then(()=>{
        if(signal?.aborted) throw new PageError('cancelled','This edit was cancelled.');
        return run();
      });
      writes=result.catch(()=>{});
      return result;
    };
    serveAgent(channel, {
      // Save and export first take what the editor still holds: settle input, then every change reaches the Host.
      // `settle: false` (autosave) only waits for what was already sent: an IME composition or a cell being
      // edited stays with the user.
      async flush(args) {
        // A save can arrive while a multi-cell edit is still recalculating its formulas.
        await writes;
        if (rebuilding) await rebuilding;
        if (!editor) throw new PageError('no-editor', 'The editor is not ready.');
        if (meta.mode === 'edit' && args?.settle !== false) {
          if (meta.suite === 'sheet' && args?.retryFormulaCache === true) await recalculateSheet(editor);
          await editor.prepare();
        }
        await queue.idle();
        await reviews?.flush();
        if (queue.stopped) throw new PageError('stage-failed', 'The latest changes did not reach the document service; the editor is reloading.');
        return { editRevision: queue.sent };
      },
      // The page's own model, to compare with what Kit composed from the forwarded changes.
      async snapshot() {
        if (!editor) throw new PageError('no-editor', 'The editor is not ready.');
        const api = meta.suite === 'presentation' ? editor.api.presentation : meta.suite === 'document' ? editor.api.writer : undefined;
        if (!api?.exportSnapshot) throw new PageError('unsupported-operation', 'This editor has no model snapshot.');
        const content = await api.exportSnapshot();
        return { content: writerImages?.snapshot(content) ?? content };
      },
      async inspect(args, abort) {
        if (!agent) throw new PageError('unsupported-operation', 'This editor has no AI support.');
        if (args?.editTarget && meta.suite === 'document') {
          if (!selection) throw new PageError('read-only', 'Open this document for editing.');
          return selection.inspectEditTarget(args.editTarget, abort);
        }
        return agent.inspect(args);
      },
      // An AI edit or undo returns once its changes reached the Host, with the page's change count.
      apply: async (args, abort) => {
        acted = true;
        if(writerTaskMode){await initialZoom;await startWriterTask();abort?.throwIfAborted();}
        return meta.mode !== 'edit' ? Promise.reject(new PageError('read-only', `This ${SUITE_NOUN[meta.suite] ?? 'document'} is open read only.`))
          : agent ? commit(abort,async()=>{
              if (args?.workspaceRevision !== undefined) {
                // The approval card may have stayed open while the user edited a cell or composed text.
                await editor.prepare();
                await queue.idle();
                if (queue.stopped || queue.sent !== args.workspaceRevision)
                  throw new PageError('source-changed','TARGET_CHANGED during review. Read the live view again.');
              }
              return delivered(agent.apply(args, abort, undefined, selection?.takeChatPreview()));
            }) : Promise.reject(new PageError('unsupported-operation', 'This editor has no AI support.'));
      },
      // Selection rewrite: the conversation's state, the answer to a request, and the model's replacement.
      composer: async args => selection ? selection.composer(args) : { ok: false },
      documentUi: async args => {
        if(typeof args?.reviewSpace?.single==='boolean'){
          writerOutline?.reviewSpace(args.reviewSpace);
          return {ok:true};
        }
        if(args?.readingView){
          await initialZoom;
          if(meta.previousZoom&&!args.readingView.generated)return {applied:true};
          const {fontPx,points}=args.readingView;
          const restore=()=>applyCompletedView(document,meta.suite,fontPx,points,meta.writerMenuZoom,editor.api?.writer?.Word);
          if(!writerTaskMode)return {applied:await restore()};
          const completed=await finishWriterTask(args.readingView.revisionEdit);
          if(completed!==undefined)return {applied:completed};
          const applied=await automaticZoom(restore);
          if(applied)writerTask=undefined;
          return {applied};
        }
        if (args?.beginTableStage && meta.mode === 'edit' && agent?.beginTableStage) { await agent.beginTableStage(); return {ok:true}; }
        if (args?.fillProjectTable && meta.mode === 'edit' && agent?.fillProjectTable) { await agent.fillProjectTable(args.fillProjectTable, args.tableKind); return {ok:true}; }
        if (args?.freezeTableStage && meta.mode === 'edit' && agent?.freezeTableStage) { await agent.freezeTableStage(); return {ok:true}; }
        if (args?.endTableStage && agent?.endTableStage) { agent.endTableStage(); return {ok:true}; }
        if (args?.beginCreation && meta.mode === 'edit' && agent?.beginCreation) {
          if(writerTaskMode){await initialZoom;await startWriterTask(true);}
          const start = agent.beginCreation(args.beginCreation);
          await selection?.refresh?.();
          await start;
          return {ok:true};
        }
        if (args?.deliverNewDeck && meta.suite === 'presentation' && meta.mode === 'edit') {
          return {applied: await agent?.deliverNewDeck?.() ?? false};
        }
        if (args?.endGeneration) {
          if (meta.suite === 'presentation' || agent?.creating) await commit(undefined, () => agent?.endGeneration?.());
          return {ok:true};
        }
        if (args?.retryReviews) await reviews?.flush();
        if (typeof args?.focusMode === 'boolean') {
          hostFocus = args.focusMode;
          writerOutline?.focusMode(hostFocus);
          if (meta.suite === 'presentation') await commit(undefined, () => chrome?.focusMode(args.focusMode));
          else chrome?.focusMode(args.focusMode);
        }
        return selection?.hydrate(args) ?? { ok: false };
      },
      changeDetail: async (args, abort) => {
        if (meta.mode !== 'edit' || !selection) throw new PageError('read-only', 'Open this document for editing.');
        if (args.action === 'remove') { acted = true; return delivered(selection.changeDetail(args, abort)); }
        const result = await selection.changeDetail(args, abort);
        if (result?.accepted) await reviews?.flush().catch(() => {});
        return result;
      },
      readSelection: async () => {
        const selected = meta.mode === 'edit' ? await agent?.readSelection?.() : undefined;
        return selected ? { original: selected.original, unsupported: selected.unsupported } : null;
      },
      submitChatRegion: args => selection?.submitChatRegion(args) ?? {handled:false},
      selectionStatus: async args => selection ? selection.status(args) : { ok: false },
      rewrite: async (args, abort) => {
        acted = true;
        if(writerTaskMode){await initialZoom;await startWriterTask();abort?.throwIfAborted();}
        return meta.mode !== 'edit' ? Promise.reject(new PageError('read-only', `This ${SUITE_NOUN[meta.suite] ?? 'document'} is open read only.`))
          : selection && typeof agent?.rewriteSelection === 'function' ? commit(abort,()=>delivered(selection.rewrite(args, abort)))
            : typeof agent?.rewriteSelection === 'function' ? delivered(agent.rewriteSelection(args, abort).then(outcome => outcome.reply))
              : Promise.reject(new PageError('unsupported-operation', 'This editor cannot rewrite a selection.'));
      },
      undo: args => {
        acted = true;
        return meta.mode !== 'edit' ? Promise.reject(new PageError('read-only', `This ${SUITE_NOUN[meta.suite] ?? 'document'} is open read only.`))
          : agent ? delivered(agent.undo(args)) : Promise.reject(new PageError('unsupported-operation', 'This editor has no AI support.'));
      },
      // The toolbar's undo/redo: the editor's own history, never while an AI edit is writing (its rollback needs a
      // stable baseline). Returns once the resulting changes reached the Host.
      history: args => {
        acted = true;
        if (meta.mode !== 'edit') return Promise.reject(new PageError('read-only', 'This document is open read only.'));
        if (agent?.applying) return Promise.reject(new PageError('busy', 'An AI edit is still running.'));
        const action = args?.action;
        if (['document', 'sheet'].includes(meta.suite) && ['undo', 'redo'].includes(action)) {
          return delivered(executeRibbonAction(document, meta.suite, action).then(() => ({})));
        }
        const internals = presentationInternals();
        if (!['undo', 'redo'].includes(action) || typeof internals?.[action] !== 'function') return Promise.reject(new PageError('unsupported-operation', 'This editor cannot do that.'));
        return delivered(Promise.resolve().then(() => { internals[action](); return {}; }));
      },
      async slideshow() {
        if (meta.suite !== 'presentation' || preparingPresentation) throw new PageError('unsupported-operation', 'Open a presentation to start a slide show.');
        const presentation = editor?.api?.presentation?.getJsApi()?.PowerPoint?.Presentation;
        if (typeof presentation?.start !== 'function') throw new PageError('unsupported-operation', 'Slide show is unavailable in this editor.');
        window.focus();
        if (meta.mode === 'view') await playReadOnly();
        else await presentation.start();
        return {};
      },
      // The browser's print dialog for the page, opened after replying: it blocks the page until it closes. One at a
      // time. Writer keeps print-ready pages; spreadsheets use the sheet print settings.
      print: async () => {
        if (!editor) throw new PageError('no-editor', 'The editor is not ready.');
        if (meta.suite === 'sheet') {
          await executeRibbonAction(document, 'sheet', 'print');
          return {};
        }
        if (meta.suite !== 'document') throw new PageError('unsupported-operation', 'Printing is unavailable.');
        if (printing) return { ignored: true };
        // Done when the dialog closes (afterprint), whether or not print() blocked; a minute at most.
        printing = true;
        let timer;
        const done = () => { printing = false; clearTimeout(timer); window.removeEventListener('afterprint', done); };
        window.addEventListener('afterprint', done, { once: true });
        timer = setTimeout(done, 60_000);
        setTimeout(() => { try { window.print(); } catch (error) { console.error('print failed', error); done(); } });
        return {};
      },
    }, { signal: lifetime.signal });

    await mount();
    if (initiallyBlank) {
      await agent.beginCreation('page');
      if (['project','meeting','proposal'].includes(generationMode)) { await agent.beginTableStage(); if(generationMode === 'meeting') agent.beginMeetingCreation(); if(generationMode==='proposal') agent.beginProposalCreation(); }
      else agent.beginTemplateCreation(generationMode);
      root.style.visibility = '';
    }
    if (preparingPresentation && !meta.qaPreview) await agent.beginExistingTemplate();
    if (initiallyBlankDeck) {
      const plan = JSON.parse(params.get('slidePlan') || 'null');
      if (plan && !(await agent.inspect()).slides.length) {
        await agent.apply({prepareSlideCount: plan.slideCount, slideLayouts: plan.slideLayouts}, lifetime.signal);
      } else if (generationMode !== 'ppt-resume') {
        await agent.beginExistingTemplate(JSON.parse(params.get('slideProgress') || '{}'));
      }
      root.style.visibility = '';
    }
    setLoading(false);
    const previewPages=meta.qaPreview && meta.mode==='view'
      ? await measureOfficePreview(document,editor,meta.suite,meta.qaPreview.expected,lifetime.signal) : undefined;
    channel.notify('ready', { mode: meta.mode, ...(previewPages && {previewPages}), ...(meta.diskChanged && { diskChanged: true }) });
    // Unloading tears the editor down with the page; destroying it during pagehide only trips the SDK's own disposal.
    window.addEventListener('pagehide', () => lifetime.abort(), { once: true });
    return { get editor() { return editor; }, queue, rebuild, channel, get dirty() { return dirtyNotified; } };
  } catch (error) {
    setLoading(false);
    // The nested player borrows the reader's view. Only its owner may abandon that view.
    if (playbackFrame) {
      playbackFrame.dispatchEvent(new CustomEvent('officesdk-playback-error', { detail: error?.message || 'Slide show unavailable' }));
      return;
    }
    // No editor for a live view (bundle, resources, meta or mount failed): close the view without autosaving so
    // the tab can fall back to a read-only preview. A gone view (rebuild) is the parent's to reopen.
    let unsaved;
    if (!error?.rebuild) unsaved = await call(fetchImpl, new URL('abandon', base), { method: 'POST' }).then(response => response.json(), () => undefined).then(result => result?.unsaved);
    channel.notify('failed', { message: error?.message ?? 'The editor could not open.', ...(error?.rebuild && { rebuild: true }), ...(unsaved && { unsaved: true }) });
    throw error;
  }
}
