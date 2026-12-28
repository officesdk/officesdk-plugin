import { localScope, workspaceLocation } from './workspace-scope.mjs';
import { DocumentWindows } from './document-window.mjs';
import {workbookFontPoints} from '../../../workspace/workbook-font.mjs';
import { pptTemplate } from './template-match.mjs';
import { finishProjectTable } from './project-plan-stage.mjs';
import { blankExistingDeck } from './existing-deck.mjs';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { lstat, mkdir, realpath } from 'node:fs/promises';
import {fileZoomPreference} from '../../../workspace/stored-zoom.mjs';
import { createHash, randomUUID } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { basename, join, relative, isAbsolute, sep, resolve as resolvePath } from 'node:path';
import { userInfo } from 'node:os';
import z from '@deepseek-ai/schemastery';
import { Remote, RemoteError, TypertRemoteService } from '@deepseek-ai/dsh-typert-protocol';
import { withFileLock, writeFileAtomic } from '@deepseek-ai/dsh-atomic-write';
import { writableRoots } from '@deepseek-ai/dsh-sandbox';
import { dshHomePath } from '@deepseek-ai/dsh-home-paths';
import { DEFAULT_LIMITS, NEW_SLIDES_MESSAGE, PPTX_LIMITS, SuiteError, checkRewriteText, checkRewriteValues, countNewSlides, SuiteService, createHttpHandler, parallelEditMessage, selectionMessage, validateSelectionRequest } from '../../../core/src/index.mjs';
import { KitDocuments, KitProcess, createKitHttpHandler } from '../../../kit-host/src/index.mjs';
import { createOfficeWorkspace } from './office-workspace.mjs';
import { createQAPreview } from './qa-preview.mjs';
import { AgentHub } from './agent.mjs';
import { createDocument, createSpreadsheet, nounOf } from './document.mjs';
import { prepareLiveGongwen } from './live-gongwen.mjs';
import { createAuthorizer } from './authorizer.mjs';
import { fromKit, principalKey, toRemote } from './errors.mjs';
import { createSource } from './source.mjs';
import { liveLayouts, readLayouts } from './style-layouts.mjs';
import { createBlankOfficeFile, copyFeedbackEmail, revealOriginal } from '../../../workspace/native-file-actions.mjs';
import { createWriter, isLocalFileSystem } from './writer.mjs';
import { PluginUpdater, redactCredentials, updateWithKit } from './updater.mjs';
import { SharedKit, hostEditorVersions, isShimoOfficeHost } from './shared-kit.mjs';
import { OfficeKitRuntime } from './fetch/runtime.mjs';
import { SkillStore } from '../skills/store.mjs';
import { SKILL_NAMES } from '../skills/index.mjs';
import { readManifest } from './fetch/office-kit.mjs';
import { readDownloadSources, selectProfile } from './fetch/download-sources.mjs';
import { NO_CONVERTER, resolveKit, unsupportedError } from './kit-platform.mjs';
import { WhatsNew } from './whats-new.mjs';
import {FileVersions,inspectOfficeFile} from '../../../core/src/file-versions.mjs';
import { ReviewStore } from './review-store.mjs';
import { StyleMemory, styleCard, styleCards } from './style-catalog.mjs';
import { StyleSuggestions, suggestionContext } from './style-suggest.mjs';
import { PARALLEL_EDIT_COMMAND } from '../parallel-message.mjs';
import { generateSelectionReplacement } from './parallel-rewrite.mjs';
import { SelectionStore } from './selection.mjs';

const packageRoot = fileURLToPath(new URL('../../', import.meta.url));
const METHODS = ['open', 'engineStatus', 'release', 'renew', 'access', 'rebind', 'save', 'exportTo', 'fileMenuAction', 'revealDelivery', 'probe', 'resolveDiskChange', 'listDrafts', 'discardDraft', 'exportDraft', 'agentNext', 'agentAlive', 'agentReply', 'agentStop', 'updateStatus', 'updatePlugin', 'listStyles', 'styleSuggestion', 'dismissStyleSuggestion', 'whatsNew', 'whatsNewSeen', 'selectionCreate', 'selectionUpdate', 'selectionParallel'];
const initializers = [];
for (const name of METHODS) Remote(undefined, {
  kind: 'method', name, private: false, static: false,
  addInitializer: initializer => initializers.push(initializer),
});
const scalar = Object.fromEntries(Object.entries(DEFAULT_LIMITS).filter(([, value]) => typeof value === 'number'));
export const Config = z.object(Object.fromEntries(Object.entries(scalar).map(([key, value]) => [key, z.number().step(1).min(1).max(Number.MAX_SAFE_INTEGER - 1).default(value)])));

// Only acknowledged batches advance a fixed template's restored sorter.
const slideSnapshot = generation => generation?.slideProgress && !generation.stopped
  ? { done: [...generation.slideProgress.done], partial: [...generation.slideProgress.partial] } : undefined;

const readJson = path => JSON.parse(readFileSync(path, 'utf8'));
/**
 * Style packs of the bundled shimo-pptx skill (`skills/shimo-pptx/styles/<name>/`): `style.json` and the
 * `template.pptx` its scripts/build_template.py makes from it. presentation_create starts from a pack's template;
 * adding a style is adding a pack, the Host lists whatever packs are there.
 */
export const DEFAULT_STYLE = 'default';
const STYLE_CACHE_MS = 10_000;
const STYLE_NAME = /^[a-z0-9]+(?:-[a-z0-9]+)*$/;
/**
 * A pack is a folder with all three — loadStyle needs layouts.json too, so a pack without it is not offered (the picker
 * would otherwise list and remember a style presentation_create then rejects). scripts/brand_deck.py uses the same rule.
 */
function sidebarPath(scope, path) {
  if (!scope.workspaceRoot || !isAbsolute(path)) return path;
  const local = relative(scope.workspaceRoot,path);
  return local && local !== '..' && !local.startsWith('..'+sep) && !isAbsolute(local) ? local : path;
}

const PACK_FILES = ['style.json', 'template.pptx', 'layouts.json'];
export function styleNames(root) {
  try { return readdirSync(root, { withFileTypes: true }).filter(entry => entry.isDirectory() && STYLE_NAME.test(entry.name) && PACK_FILES.every(file => existsSync(join(root, entry.name, file)))).map(entry => entry.name).sort(); }
  catch { return []; }
}
/**
 * The pack a user-facing value names: its pack name, else its display name (Chinese or English) or an alias, ignoring
 * case and surrounding spaces. The model may supply
 * one. Undefined when nothing matches.
 */
export function resolveStyle(root, value, ids = styleNames(root)) {
  if (typeof value !== 'string' || !value.trim()) return undefined;
  const wanted = value.trim();
  if (ids.includes(wanted)) return wanted;
  const key = wanted.toLowerCase();
  for (const id of ids) {
    let card;
    try { card = styleCard(root, id, { thumb: false }); } catch { continue; }
    if ([card.name?.zh, card.name?.en, ...(card.aliases ?? [])].some(name => typeof name === 'string' && name.trim().toLowerCase() === key)) return id;
  }
  return undefined;
}
/** The packs for an error message: `id（中文名）` each, so a model that passed a name can see which id is meant. */
export function styleList(root, ids = styleNames(root)) {
  if (!ids.length) return 'none';
  return ids.map(id => { try { const name = styleCard(root, id, { thumb: false }).name?.zh; return name && name !== id ? `${id}（${name}）` : id; } catch { return id; } }).join(', ');
}
/** A pack's template bytes and the values the model needs to build pages in it (colours, fonts, sizes in pt). */
export function loadStyle(root, name = DEFAULT_STYLE, slideCount, preferFlexible = false) {
  const available = styleNames(root);
  if (typeof name !== 'string' || !available.includes(name)) throw new SuiteError('invalid-edit', `Unknown style ${JSON.stringify(name)}; available: ${styleList(root, available)}.`);
  let style, template, flexible;
  try {
    style = readJson(join(root, name, 'style.json'));
    flexible = style.fixed_deck?.flexible && (preferFlexible || (slideCount !== undefined && slideCount !== style.fixed_deck.slideCount));
    template = readFileSync(join(root, name, flexible ? 'flexible.pptx' : 'template.pptx'));
  }
  catch (error) { throw new SuiteError('invalid-edit', `Style ${name} cannot be read (${error?.name ?? 'error'}); its style.json or template.pptx is broken.`); }
  const palette = style?.palettes?.[style.default_palette];
  if (!palette) throw new SuiteError('invalid-edit', `Style ${name} has no default palette.`);
  // The live layouts and slot geometry (pt) come from the pack's layouts.json, the same file the offline renderer draws.
  let layouts;
  try { layouts = liveLayouts(readLayouts(root, flexible ? DEFAULT_STYLE : name)); }
  catch (error) { throw new SuiteError('invalid-edit', `Style ${name} has a broken layouts.json: ${error.message}`); }
  const { primary, onPrimary, ink, paper, secondary, lineOnPaper } = palette;
  return {
    template,
    summary: {
      name, palette: { primary, onPrimary, ink, paper, secondary, lineOnPaper },
      fonts: { cjk: style.fonts?.cjk, latin: style.fonts?.latin }, layouts,
      ...(style.template?.sizes_pt !== undefined && { sizesPt: style.template.sizes_pt }),
      ...(flexible && { layoutStyle: DEFAULT_STYLE }),
      ...(!flexible && style.fixed_deck && { fixedDeck: style.fixed_deck }),
    },
  };
}
/**
 * A file presentation_create made is the model's own while it generates it: its edits apply without a card per
 * batch, within this budget per file. Past it, or once the user stops it, each batch asks again.
 */
export const GENERATION_LIMITS = Object.freeze({ maxSteps: 400, maxImageBytes: 50 * 1024 * 1024 });
const IMAGE_SIGNATURES = [['image/png', [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]], ['image/jpeg', [0xff, 0xd8, 0xff]]];
const imageTypeOf = bytes => IMAGE_SIGNATURES.find(([, magic]) => magic.every((value, index) => bytes[index] === value))?.[0];
// `preview` is the Client's fallback when the Kit editor cannot mount (spec §13.4); this package ships no converter, so it reports Core as unavailable.
const MODES = new Set(['view', 'edit', 'preview']);
const KIT_FORMATS = /\.(docx|xlsx|pptx)$/i;
/**
 * The author the editors record (Writer comments, Sheet edit mode), per DSH principal: the owner is this
 * machine's account, as Word names authors; any other principal gets a stable anonymous identity.
 */
function editorUser(principal) {
  if (principal === 'owner') { let name = 'DSH'; try { name = userInfo().username || name; } catch {} return { uid: `local:${name}`, name }; }
  return { uid: `guest:${createHash('sha256').update(String(principal)).digest('hex').slice(0, 16)}`, name: 'Guest' };
}

// An avatar belongs to this open view, including its detached window. Keep
// Writer's protection identity unchanged. Never accept a uid from the client.
function wordAuthor(principal, input) {
  const user = editorUser(principal);
  const name = typeof input.name === 'string' ? input.name.replace(/[\x00-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]/g,'').trim() : '';
  const avatar = typeof input.avatar==='string' && input.avatar.length<=32768 &&
    /^data:image\/png;base64,iVBORw0KGgo[A-Za-z0-9+/]*={0,2}$/.test(input.avatar) ? input.avatar : undefined;
  return { uid:user.uid, name:Array.from(name).slice(0,64).join('') || '访客' + Math.floor(1000+Math.random()*9000),
    color:Number.isInteger(input.color) && input.color>=0 && input.color<6 ? input.color : 0, ...(avatar && {avatar}) };
}

/**
 * The Kit page's static roots. `resources` (office-kit's SDKs) is read per request: with the universal package it is
 * the downloaded editor resources once the engine is ready, the package's own copy (offline package) before that.
 */
function staticRootsOf(packageRoot, officeKit) {
  const bundled = join(packageRoot, 'resources', 'office-kit');
  return { page: join(packageRoot, 'resources', 'kit-page'), editor: join(packageRoot, 'resources', 'editor'), fonts: join(packageRoot, 'resources', 'host-fonts'),
    get resources() { return officeKit?.editorDir ?? bundled; } };
}

/** Host-owned service; reads go through WorkspaceFiles, writes through the Session's sandbox policy. */
export default class ShimoPreview extends TypertRemoteService {
  static inject = ['workspaceFiles', 'webServer', 'connection', 'typert'];
  static Config = Config;
  constructor(ctx, config = {}, environment = {}) {
    super(ctx, 'shimoPreview');
    this.nativeWorkspaceFiles = environment.localFileActions === true;
    this.wordAuthors = new WeakMap();
    for (const initialize of initializers) initialize.call(this);
    // Office documents open through office-kit's Kit only: the package ships no converter of its own, so Core converts
    // nothing (tests may inject one to exercise Core's service).
    const converter = environment.converter ?? NO_CONVERTER;
    // ~/.dsh/plugins/officesdk.
    const dataRoot = environment.dataRoot ?? join(dshHomePath('plugins'), 'officesdk');
    this.dataRoot = dataRoot;
    this.versions=new FileVersions(join(dataRoot,'file-versions'),environment.atomic ?? {withFileLock,writeFileAtomic});
    this.updater = environment.updater ?? new PluginUpdater({ packageRoot, dataRoot });
    this.whatsNewNotes = environment.whatsNew ?? new WhatsNew({ packageRoot, file: join(dataRoot, 'whats-new-seen.json'), atomic: environment.atomic ?? { withFileLock, writeFileAtomic } });
    this.writer = environment.writer ?? createWriter({ ctx, workspaceFiles: ctx.workspaceFiles, dataRoot, writableRoots: environment.writableRoots ?? writableRoots, atomic: environment.atomic ?? { withFileLock, writeFileAtomic } });
    // Write capability is decided per call; a composition without sandbox/sessions/local fs still previews.
    const writer = this.writer;
    const source = createSource(ctx.workspaceFiles);
    this.suite = new SuiteService({
      source, writer, authorizer: createAuthorizer(ctx), converter,
      runtimeRoot: environment.runtimeRoot ?? join(packageRoot, 'resources', 'runtime'), tempRoot: environment.tempRoot, dataRoot, routePrefix: '/shimo', limits: config,
    });
    Object.defineProperty(this.suite, 'hostCapabilities', { get: () => writer.canWrite() ? {} : { edit: false, save: false } });
    // DSH 0.3 resolves authentication in the caller's Cordis scope. A hard dependency
    // would prevent 0.2 from starting. Both paths must go through the host's admit().
    let admissionContext = ctx;
    ctx.inject?.(['connection.authentication'], scoped => {
      admissionContext = scoped;
      scoped.effect(() => () => { if (admissionContext === scoped) admissionContext = ctx; });
    });
    const admit = req => {
      const admission = admissionContext.connection.admit(req);
      return 'rejection' in admission ? admission : { peer: this.peerOf(admission.peer) };
    };
    const allowedOrigin = (origin, req) => environment.allowedOrigin?.(origin, req) ?? sameOrigin(origin, req);
    const coreHandler = createHttpHandler({ service: this.suite, admit, allowedOrigin });
    // DOCX, XLSX and PPTX go through office-kit's Kit (spec §12, §13).
    const kitRoot = environment.kitRoot ?? join(packageRoot, 'resources', 'kit');
    const logger = ctx.logger?.('officesdk/kit');
    // The universal package (spec 261110-universal-package) carries kit-manifest.json instead of a Kit: the engine is
    // downloaded into the data directory when first needed (an offline package carries it and uses it in place).
    const shared = isShimoOfficeHost(environment.host?.id);
    this.pdfPreview = !shared && !this.nativeWorkspaceFiles;
    if (!shared) this.prepareLiveGongwen = prepareLiveGongwen;
    const manifest = !shared && (environment.kitDocuments || environment.kitProcess || environment.kitRoot) ? undefined : environment.kitManifest ?? readManifest(packageRoot);
    // Which sources each download tries (download-sources.json).
    this.sources = environment.sources ?? selectProfile(readDownloadSources(packageRoot, (level, text) => logger?.[level]?.(text)));
    if (manifest && (!shared || !environment.kitStaticRoots?.resources)) {
      this.officeKit = (shared ? undefined : environment.officeKit) ?? new OfficeKitRuntime({ manifest, dataRoot, packageRoot, editorOnly: Boolean(shared), host: environment.host, profile: this.sources,
        mirror: process.env.OFFICESDK_KIT_MIRROR || undefined, npm: process.env.OFFICESDK_EDITOR_NPM || undefined, log: (level, text) => logger?.[level]?.(text) });
    }
    // This machine's Kit executable (`.exe` on Windows); a missing or other platform's Kit is never launched.
    const located = shared || environment.kitDocuments || environment.kitProcess ? {}
      : this.officeKit ? (this.officeKit.unsupported ? { unsupported: this.officeKit.unsupported } : { binary: () => this.officeKit.binary() })
      : resolveKit(kitRoot, environment.host);
    this.kitUnsupported = located.unsupported;
    // Leases tell the Client which path rules apply (`C:\\…` on win32); the Client never guesses the platform.
    this.platform = environment.host?.platform ?? process.platform;
    if (located.unsupported) logger?.warn?.(`document service unavailable on ${located.unsupported.platform}: ${located.unsupported.reason}${located.unsupported.file ? ` (${located.unsupported.file})` : ''}`);
    let kitHandler;
    if (!located.unsupported) {
      this.kit = shared ? new SharedKit(environment.kitProcess, { manifest, platform: this.platform + '-' + (environment.host?.arch ?? process.arch),
        ensureEditor: this.officeKit && (() => this.officeKit.ensureEditor()) })
        : environment.kitProcess ?? new KitProcess({ binary: located.binary, work: join(dataRoot, 'kit') });
      this.kit.on?.('log', text => logger?.debug?.(text.trimEnd()));
      this.kit.on?.('down', ({ error }) => logger?.warn?.(`document service stopped: ${error?.message}`));
      // A Kit that started and opened its work directory moves the downgrade record up (§4.3); a failed start never does.
      if (!shared && this.officeKit) this.kit.on?.('ready', () => { void this.officeKit.markStarted(); });
      this.kitDocs = (shared ? undefined : environment.kitDocuments) ?? new KitDocuments({
        pdfPreview: this.pdfPreview,
        kit: this.kit, exportRoot: join(dataRoot, 'kit-exports'),
        authorize: (peer, scope, signal, { action, path }) => this.suite.authorize(peer, scope, signal, action, path ?? '', 0),
        stat: (scope, path, signal) => source.stat(scope, path, signal),
        writeAccess: (scope, realPath) => writer.accessFor(scope, realPath),
        warn: text => logger?.warn?.(text),
      });
      const hostResources = shared && environment.kitStaticRoots?.resources;
      const hostEditor = hostResources && hostEditorVersions(hostResources, environment.host?.editorVersion);
      const staticRoots = hostResources
        ? { ...staticRootsOf(packageRoot), ...environment.kitStaticRoots }
        : environment.kitStaticRoots ?? staticRootsOf(packageRoot, this.officeKit);
      const rulerFile = join(dataRoot, 'writer-rulers.json');
      const atomic = environment.atomic ?? {withFileLock, writeFileAtomic};
      // Earlier Writer opens persisted automatic fit-page percentages as if
      // the user had chosen them. Keep those files intact for rollback.
      const menuZoom=view=>!shared && !this.nativeWorkspaceFiles && view.suite==='document';
      const zoomId=view=>menuZoom(view)&&view.realPath?'writer-menu-v1:'+view.realPath:view.realPath;
      const pageOptions = { documents: this.kitDocs, admit, allowedOrigin, prefix: '/shimo',
        writerRulers: {
          read() {
            try { return JSON.parse(readFileSync(rulerFile, 'utf8'))?.visible !== false; }
            catch { return true; }
          },
          async write(visible) {
            await mkdir(dataRoot, {recursive:true, mode:0o700});
            await atomic.withFileLock(rulerFile, () => atomic.writeFileAtomic(rulerFile, JSON.stringify({visible}), {mode:0o600}));
          },
        },
        zoom:(view,value)=>fileZoomPreference(dataRoot,zoomId(view),value),
        reviews:new ReviewStore(join(dataRoot,'pending-reviews'),atomic),
        staticRoots,
        meta: view => ({ v: 1, ...(hostEditor && { hostEditor }),
          ...(!shared && !this.nativeWorkspaceFiles && view.suite === 'document' && { writerOutlineTree: true }),
          ...(!shared && !this.nativeWorkspaceFiles && ['document','presentation'].includes(view.suite) && { ribbonComments: view.suite === 'document' }),
          ...(menuZoom(view) && { writerMenuZoom:true }),
          previousZoom:fileZoomPreference(dataRoot,zoomId(view)), id: view.id, suite: view.suite, mode: view.writer ? 'edit' : 'view', ...(view.preparingPresentation && {preparingPresentation:true}), ...(view.qaPreview && {qaPreview:view.qaPreview}), name: basename(view.path), diskChanged: view.diskChanged, user: this.wordAuthors.get(view) ?? editorUser(view.principal) }) };
      kitHandler=createKitHttpHandler(pageOptions);
      if (!shared && !environment.localFileActions) this.documentWindows = new DocumentWindows(dataRoot, pageOptions);
      // Start the engine download soon after start-up, and drop other versions not used for 30 days.
      if (!shared) {
        this.officeKit?.prefetch();
        void this.officeKit?.prune({ kitWork: join(dataRoot, 'kit') }).catch(() => {});
      }
      this.kitSweeper = setInterval(() => { void this.kitDocs.expire().catch(() => {}); }, 60_000);
      this.kitSweeper.unref?.();
    }
    const handler = async (req, res) => { if (kitHandler && await kitHandler(req, res)) return; return coreHandler(req, res); };
    this.officeWorkspace = createOfficeWorkspace(this,environment.atomic ?? {withFileLock,writeFileAtomic});
    this.agents = new AgentHub({ platform: this.platform, ...environment.agentHub });
    this.qaPreview = createQAPreview(this);
    // Skill resources (style packs, templates) download on first use in the universal package (spec 261110-universal-package
    // §4.5); the roots below then follow the skill's effective version. The repository and tests keep fixed directories.
    this.skills = environment.skills ?? (environment.styleRoot || !existsSync(join(packageRoot, 'skills-catalog.json')) ? undefined
      : new SkillStore({ packageRoot, dataRoot, names: SKILL_NAMES, pluginVersion: this.updater.current, sources: this.sources.skills, log: text => ctx.logger?.('officesdk/skills')?.warn?.(text) }));
    const skillDir = (name, fallback) => () => (this.skills ? join(this.skills.resolveNow(name) ?? join(packageRoot, 'skills', name), fallback) : undefined);
    if (this.skills) {
      for (const [field, name, sub] of [['styleRoot', 'shimo-pptx', 'styles'], ['docTemplateRoot', 'shimo-docx', 'templates'], ['sheetTemplateRoot', 'shimo-xlsx', 'templates']]) {
        Object.defineProperty(this, field, { get: skillDir(name, sub), configurable: true });
      }
    } else this.styleRoot = environment.styleRoot ?? join(packageRoot, 'skills', 'shimo-pptx', 'styles');
    const styleLogger = ctx.logger?.('officesdk/styles');
    this.styleMemory = environment.styleMemory ?? new StyleMemory({ file: join(dataRoot, 'style-defaults.json'), atomic: environment.atomic ?? { withFileLock, writeFileAtomic }, warn: text => styleLogger?.warn?.(text) });
    this.styleCache = undefined;
    if (!this.skills) {
      this.docTemplateRoot = environment.docTemplateRoot ?? join(packageRoot, 'skills', 'shimo-docx', 'templates');
      this.sheetTemplateRoot = environment.sheetTemplateRoot ?? join(packageRoot, 'skills', 'shimo-xlsx', 'templates');
    }
    this.styleSuggestions = environment.styleSuggestions ?? new StyleSuggestions();
    /** Selections the user asked to rewrite, until selection_rewrite uses them (spec 261109-selection-ai-edit). */
    this.selections = environment.selections ?? new SelectionStore();
    /** Generation windows: `${sessionId}\0${realPath}` → { steps, imageBytes, stopped }. */
    this.generations = new Map();
    const unregister = ctx.webServer.register({ kind: 'prefix', path: '/shimo', handler });
    this.skills?.startLease?.();
    ctx.effect(() => async () => { await this.skills?.dispose?.(); this.officeKit?.dispose(); unregister(); clearInterval(this.kitSweeper); this.documentWindows?.dispose(); this.agents.dispose(); await this.kitDocs?.dispose(); await this.suite.dispose(); });
  }

  /** Core sees a stable principal key for drafts and the original peer for remoteAccess. */
  peerOf(remote) {
    if (!remote?.id) throw new SuiteError('forbidden', 'Documents require an authenticated Remote invocation.');
    return { id: remote.id, principal: principalKey(remote.principal), signal: remote.signal, remote };
  }
  remotePeer() { return this.peerOf(this.ctx.invocation?.peer); }
  async remote(operation, signal) {
    try { return await operation(this.remotePeer()); }
    catch (error) { throw toRemote(error, signal, RemoteError); }
  }

  /** Parameter names are the installed Typert source-mode lookup contract; keep them unmangled. */
  async open(workspaceFileScope, path, revision, mode, commentAuthor, signal) {
    // Typert injects cancellation last. Older direct callers pass just five arguments.
    if (signal === undefined && commentAuthor instanceof AbortSignal) {
      signal = commentAuthor;
      commentAuthor = undefined;
    }
    return this.remote(async peer => {
      workspaceFileScope = localScope(workspaceFileScope);
      const pdf = this.pdfPreview && /\.pdf$/i.test(path ?? '');
      const selected = mode ?? 'view';
      if (selected === 'qa-preview') return this.qaPreview.open(workspaceFileScope,path,peer,revision,signal);
      if (selected === 'ppt-preparation') {
        if (!this.kitDocs) throw unsupportedError(this.kitUnsupported ?? {platform:this.platform,reason:'missing'});
        const bundledPreview = join(packageRoot,'skills','shimo-pptx','styles','slide-000','template.pptx');
        const view = await this.kitDocs.open(workspaceFileScope, 'Untitled.pptx', peer, {mode:'view', signal, bundledPreview});
        return this.kitHandle(view, revision, 'denied');
      }
      if (!MODES.has(selected)) throw new SuiteError('unsupported-operation', 'Mode must be view or edit.');
      // No Kit can open it here: say so plainly instead of a generic failure (spec §4.1).
      if (!this.kitDocs && (pdf || KIT_FORMATS.test(path ?? ''))) throw unsupportedError(this.kitUnsupported ?? { platform: 'unknown', reason: 'missing', file: 'offline-kit-runtime' });
      if (!pdf && selected === 'preview') return this.suite.open(workspaceFileScope, path, revision, signal, peer, { mode: 'view' });
      if (this.kitDocs && (pdf || KIT_FORMATS.test(path ?? ''))) {
        let view;
        try {
          view = await this.kitDocs.open(workspaceFileScope, path, peer, { mode: pdf ? 'view' : selected, signal });
          const handle = this.kitHandle(view, revision, await this.kitAccess(view));
          if (pdf) return handle;
          // Only the local DSH owner can choose to save an external original.
          // Kit still rechecks the principal, write policy and version at save time.
          if (handle.mode === 'edit' && !this.nativeWorkspaceFiles && peer.principal === 'owner' &&
              peer.remote?.principal?.kind === 'owner') handle.localOwner = true;
          if (view.suite === 'document' && handle.localOwner && commentAuthor) {
            const kept = this.kitDocs.views.get(view.id);
            if (kept) this.wordAuthors.set(kept, wordAuthor(peer.principal,commentAuthor));
          }
          const generation=await this.generationOf(workspaceFileScope.sessionId,workspaceFileScope,path);
          if(generation && !generation.layoutFinished && !generation.stopped)handle.creating=true;
          else if(view.suite!=='document'){
            const kept=this.kitDocs.views.get(view.id);
            handle.readingView={points:await workbookFontPoints(kept?.realPath)};
          }
          if (view.suite === 'presentation' && view.mode === 'edit') {
            const progress = slideSnapshot(generation);
            if (progress) {
              handle.slideProgress = progress;
              if (generation.slideProgress.plan) handle.slidePlan = generation.slideProgress.plan;
            }
          }
          return handle;
        }
        catch (error) {
          // A lease that never reached the tab cannot be released by its controller.
          if (view) await this.kitDocs.close(view.id, peer, { autosave: false });
          if (!view && this.kit instanceof SharedKit && error.details?.kitCode === 'target-in-use') {
            throw new SuiteError('target-busy', '这份文件已在石墨 Office 中打开。请先关闭对应标签页，再重试。');
          }
          throw fromKit(error);
        }
      }
      // Core edits presentations only (§11); its DOCX/XLSX stay the read-only preview they were.
      return this.suite.open(workspaceFileScope, path, revision, signal, peer, { mode: /\.pptx$/i.test(path ?? '') ? selected : 'view' });
    }, signal);
  }
  /** A Kit view as the Client's lease: same fields, `backend: 'kit'`, and the editor page as entry. */
  kitHandle(view, revision, access) {
    const editing = view.mode === 'edit';
    return { id: view.id, backend: 'kit', format: { document: 'docx', sheet: 'xlsx', presentation: 'pptx', pdf: 'pdf' }[view.suite], mode: view.mode, revision, version: view.version, editRevision: 0, unsaved: view.unsaved, diskChanged: view.diskChanged, access,
      capabilities: { import: true, preview: true, edit: editing, save: editing, export: view.suite !== 'pdf' }, expiresInMs: this.kitDocs.viewTtlMs, platform: this.platform,
      entry: `/shimo/kit/static/page/index.html?view=${encodeURIComponent(view.id)}` };
  }
  /** Whether the Session may write an editing view's file ('allowed' | 'outside' | 'denied'); unknown when it cannot tell. */
  async kitAccess(view) {
    // `open` answers with a summary; the scope and real path live on the view Kit documents keep.
    const kept = this.kitDocs.views.get(view.id);
    if (view.mode !== 'edit' || !kept) return undefined;
    try { return await this.writer.accessFor(kept.scope, kept.realPath); } catch { return undefined; }
  }
  isKit(id) { return Boolean(this.kitDocs?.views.has(id)); }
  /** `autosave: false` when the tab falls back to a preview (spec §13.4): the Kit view closes without saving. */
  async release(workspaceFileScope, id, autosave, signal) {
    return this.remote(peer => {
      if(!this.isKit(id))return this.suite.release(localScope(workspaceFileScope),id,signal,peer);
      // A successful import invalidates the editor. Its owner still needs to
      // retire the obsolete lease, without renewing it or reviving a dead Kit.
      const view = this.kitDocs.views.get(id);
      if (view.peerId !== peer.id || view.principal !== peer.principal || view.scope.sessionId !== workspaceFileScope.sessionId) {
        throw new SuiteError('lease-unavailable', 'The document view belongs to another tab.');
      }
      this.documentWindows?.close(id);
      return this.kitDocs.close(id,peer,{autosave:autosave!==false});
    },signal);
  }
  async renew(workspaceFileScope, id, signal) {
    return this.remote(peer => {
      if (!this.isKit(id)) return this.suite.renew(localScope(workspaceFileScope), id, signal, peer);
      try { this.kitDocs.view(id, peer); } catch (error) { throw fromKit(error); }
      return { expiresInMs: this.kitDocs.viewTtlMs };
    }, signal);
  }
  /**
   * Whether the Session may write an editing Kit view's file now ('allowed' | 'outside' | 'denied'): the conversation's
   * permission can change while the tab is open. `{}` for other documents or when it cannot tell. Writes nothing.
   */
  async access(workspaceFileScope, id, signal) {
    return this.remote(async peer => {
      if (!this.isKit(id)) return {};
      let view;
      try { view = this.kitDocs.view(id, peer); } catch (error) { throw fromKit(error); }
      // Kit keeps `writer` on its own view; only the editing tab may write.
      const access = await this.kitAccess({ id: view.id, mode: view.writer ? 'edit' : 'view' });
      return access ? { access } : {};
    }, signal);
  }
  async revealDelivery(workspaceFileScope,path,signal) {
    return this.remote(async peer=>{
      if(peer.principal!=='owner'||!(this.nativeWorkspaceFiles || isLocalFileSystem(this.ctx.get('fs')))||!KIT_FORMATS.test(path))
        throw new SuiteError('forbidden','This action requires a local Office file.');
      const request=signal??peer.signal;
      await this.suite.authorize(peer,workspaceFileScope,request,'open',path,0);
      const file=await this.ctx.workspaceFiles.stat(workspaceFileScope,workspaceLocation(workspaceFileScope,path),request);
      return revealOriginal(file.absolutePath);
    },signal);
  }
  async fileMenuAction(workspaceFileScope, id, action, signal) {
    return this.remote(async peer => {
      if (peer.principal !== 'owner' || !(this.nativeWorkspaceFiles || isLocalFileSystem(this.ctx.get('fs')))) {
        throw new SuiteError('forbidden', 'This action requires the local workspace owner.');
      }
      if (!this.isKit(id)) throw new SuiteError('unsupported-operation', 'Open a local file to use this action.');
      const view = this.kitDocs.view(id, peer);
      if (view.scope.sessionId !== workspaceFileScope.sessionId) throw new SuiteError('forbidden', 'This file belongs to another session.');
      if(typeof action?.float==='string'){
        if(!this.documentWindows)return {unsupported:true};
        if(localScope(workspaceFileScope).workspaceRoot!==view.scope.workspaceRoot || peer.remote?.principal?.kind!=='owner')
          throw new SuiteError('forbidden','This window belongs to a different workspace.');
        if(action.float==='open')await this.suite.authorize(peer,workspaceFileScope,signal ?? peer.signal,'open',view.path,0);
        return this.documentWindows.handle(view,peer,action,signal ?? peer.signal);
      }
      if(action==='audit'){
        const confirm=async()=>{
          await this.suite.authorize(peer,workspaceFileScope,signal ?? peer.signal,'open',view.path,0);
          if(this.kitDocs.view(id,peer)!==view || view.stale || view.unknown || view.fault || view.unsaved || view.writing || view.aiActive)
            throw new SuiteError('busy','Finish saving the document first.');
          await this.kitDocs.checkDisk(id,peer,signal);
          if(await realpath(view.realPath)!==view.realPath)throw new SuiteError('source-changed','Reopen the original before checking it.');
        };
        await confirm();
        const report=await inspectOfficeFile(view.realPath);
        await confirm();
        return report;
      }
      if(action==='health'){
        await this.suite.authorize(peer,workspaceFileScope,signal ?? peer.signal,'open',view.path,0);
        const tools = this.officeToolHealth?.() ?? null;
        const access=await this.kitAccess({id,mode:view.writer?'edit':'view'});
        const diskCurrent=await this.kitDocs.checkDisk(id,peer,signal).then(()=>true,()=>false);
        return {tools,access:access??'denied',diskCurrent,unsaved:view.unsaved,
          ready:!view.unknown && !view.fault && !view.stale};
      }
      if (action==='versions' || action==='checkpoint' || (typeof action==='string' && action.startsWith('restore:'))) {
        const check=async target=>{
          const current=this.kitDocs.view(id,peer);
          if(current!==view || !view.writer || view.stale || view.unknown)
            throw new SuiteError('read-only','Reopen the original in its editing session.');
          if(action==='checkpoint' && (view.unsaved || view.aiActive || view.writing || view.fault))
            throw new SuiteError('busy','Finish saving the document first.');
          await this.suite.authorize(peer,workspaceFileScope,signal ?? peer.signal,'save',target ?? view.path,0);
          if(await this.writer.accessFor(view.scope,target ?? view.realPath)!=='allowed')
            throw new SuiteError('sandbox-denied','Version history requires a writable local document.');
          if(!target)await this.kitDocs.checkDisk(id,peer,signal);
        };
        return this.versions.run({principal:peer.principal,workspaceRoot:view.scope.workspaceRoot,
          file:view.realPath,action,check,signal});
      }
      if (['docx','xlsx','pptx'].includes(action)) {
        return createBlankOfficeFile(action, {folder:view.scope.workspaceRoot,
          templateDir:join(packageRoot,'templates'), wordTemplate:join(packageRoot,'skills/shimo-docx/templates/blank.docx'),
          publish:(target,bytes) => this.writer.create(view.scope,target,bytes,signal ?? AbortSignal.timeout(30000))});
      }
      if (action === 'reveal') return revealOriginal(view.realPath);
      if (action === 'copyFeedbackEmail') return copyFeedbackEmail();
      throw new SuiteError('unsupported-operation', 'Unknown file action.');
    }, signal);
  }
  async rebind(workspaceFileScope, id, revision, diverged, signal) {
    return this.remote(async peer => {
      if (!this.isKit(id)) return this.suite.rebind(localScope(workspaceFileScope), id, revision, { diverged: diverged === true }, signal, peer);
      // The file is still what this view opened or saved, or the tab reopens (source-changed).
      try { return { revision, state: 'active', ...(await this.kitDocs.checkDisk(id, peer, signal)) }; }
      catch (error) { throw fromKit(error); }
    }, signal);
  }
  /**
   * `approved`: the owner confirmed in the panel that this file may be written outside the workspace.
   * `overwrite`: the user chose to replace a file that changed on disk (Kit views only).
   */
  async save(workspaceFileScope, id, editRevision, approved, overwrite, signal) {
    return this.remote(async peer => {
      if (approved === true && peer.principal !== 'owner') throw new SuiteError('forbidden', 'Only the owner can approve writing outside the workspace.');
      if (this.isKit(id)) {
        try { return { ...(await this.kitDocs.save(id, peer, { approved: approved === true, overwrite: overwrite === true, signal })), editRevision }; }
        catch (error) { throw fromKit(error); }
      }
      return this.suite.save(localScope(workspaceFileScope), id, { editRevision, approved: approved === true }, signal, peer);
    }, signal);
  }
  async exportTo(workspaceFileScope, id, editRevision, target, signal) {
    return this.remote(async peer => {
      // Save As: the owner's choice of place allows writing outside the workspace, as approving a save does.
      if (target?.approved === true && peer.principal !== 'owner') throw new SuiteError('forbidden', 'Only the owner can approve writing outside the workspace.');
      if (!this.isKit(id)) return this.suite.exportTo(localScope(workspaceFileScope), id, { editRevision, target }, signal, peer);
      try {
        if (target === 'download') {
          const { token, name } = await this.kitDocs.exportDownload(id, peer, { signal });
          return { url: `/shimo/kit/v/${encodeURIComponent(id)}/download/${token}`, name };
        }
        const { file } = await this.kitDocs.export(id, peer, { target, signal });
        return { path: file };
      } catch (error) { throw fromKit(error); }
    }, signal);
  }
  /**
   * A picked file or folder before the tab opens or writes it: canonical path, real path, and for a folder whether
   * this Session may write there. Same read authorization as `open`; no file content.
   */
  async probe(workspaceFileScope, path, kind, signal) {
    return this.remote(async peer => {
      if (!this.kitDocs) throw new SuiteError('unsupported-operation', 'Picking files needs the document service.');
      try {
        const scope = localScope(workspaceFileScope);
        const picked = await this.kitDocs.probe(scope, path, peer, { kind: kind === 'folder' ? 'folder' : 'file', signal });
        return scope.roots ? { ...picked, resourcePath: workspaceLocation(scope, path).path } : picked;
      }
      catch (error) { throw fromKit(error); }
    }, signal);
  }
  /** One workspace folder's subfolders and Office files, for the picker used where the desktop's own is missing. */
  async resolveDiskChange(workspaceFileScope, id, useDisk, signal) {
    return this.remote(async peer => {
      if (!this.isKit(id)) throw new SuiteError('unsupported-operation', 'This document has no disk change to resolve.');
      try { return await this.kitDocs.resolveDiskChange(id, peer, { useDisk: useDisk === true, signal }); }
      catch (error) { throw fromKit(error); }
    }, signal);
  }
  /**
   * Whether the install branch has a newer release; `installed` is a newer copy waiting for a DSH restart.
   * `canUpdate`: whether this caller may install it (owner only, as updatePlugin checks).
   */
  /** Skills settings (spec 261110-universal-package §4.5): one row per skill; only the owner may change anything. */
  skillNames() { return this.skills?.names ?? SKILL_NAMES; }
  /** Whether this copy includes the named skill. */
  skillIncluded(name) { return this.skillNames().includes(name); }
  async engineStatus(workspaceFileScope, signal) {
    return this.remote(async () => this.officeKit?.status() ?? { state: 'ready' }, signal);
  }
  async updateStatus(workspaceFileScope, refresh, signal) {
    return this.remote(async peer => ({ ...await this.updater.status({ refresh: refresh === true }), canUpdate: peer.principal === 'owner' }), signal);
  }
  /**
   * Owner only: installs the npm channel's newest release into the profile through `dsh plugin add`; HMR or a restart
   * loads it. Refused while any Kit view in any window has unsaved changes; on Windows Kit stops for it (updateWithKit).
   */
  async updatePlugin(workspaceFileScope, version, signal) {
    return this.remote(async peer => {
      if (peer.principal !== 'owner') throw new SuiteError('forbidden', 'Only the owner can update the plugin.');
      const offered = this.updater.checked?.latest;
      if (!offered || (version !== undefined && version !== offered)) throw new SuiteError('unavailable', 'The available version changed. Review the update details again.');
      // Older clients omit version. New clients pass the exact version whose notes they displayed.
      try { return await updateWithKit({ updater: this.updater, views: this.kitDocs?.views.values() ?? [], kit: this.kit, platform: this.platform, target: offered }); }
      catch (error) {
        if (error?.code === 'unsupported-operation' || error?.code === 'unsaved-changes') throw new SuiteError(error.code, error.message);
        throw new SuiteError('unavailable', `The plugin could not be updated: ${redactCredentials(error?.stderr || error?.message).trim().split('\n').slice(-2).join(' ')}`);
      }
    }, signal);
  }
  /**
   * 「本次更新」 for the owner: `{ current, previous?, entries: [{ version, highlights }] }` when this plugin version has
   * notes not shown yet on this machine, else null. Other principals never see it.
   */
  async whatsNew(workspaceFileScope, signal) {
    return this.remote(async peer => peer.principal === 'owner' ? await this.whatsNewNotes.pending() : null, signal);
  }
  /** Owner only: the card for `version` (this plugin's own) appeared, so it is not shown again. */
  async whatsNewSeen(workspaceFileScope, version, signal) {
    return this.remote(async peer => {
      if (peer.principal !== 'owner') throw new SuiteError('forbidden', 'Only the owner can dismiss the update notes.');
      try { await this.whatsNewNotes.markSeen(version); }
      catch (error) { throw new SuiteError('unavailable', `The update notes could not be marked as seen (${error?.code ?? error?.message ?? 'error'}).`); }
      return { seen: true };
    }, signal);
  }
  /**
   * A skill's resource directory for a tool call: downloaded first when needed and pinned to the session (spec
   * 261110-universal-package §4.5). Without the universal package's skills (the repository, tests): the fixed roots.
   */
  async skillRoot(name, sessionId, sub, { signal } = {}) {
    const fixed = { 'shimo-pptx': this.styleRoot, 'shimo-docx': this.docTemplateRoot, 'shimo-xlsx': this.sheetTemplateRoot }[name];
    if (!this.skills) return fixed;
    if (!this.skills.names.includes(name)) throw new SuiteError('unsupported-operation', `此版本插件未包含 ${name}，没有它的样式包或模板。This build of the plugin does not include ${name}; its style packs and templates are not available.`);
    try { return join(await this.skills.resolve(name, sessionId, { signal }), sub); }
    catch (error) { throw new SuiteError('unavailable', `${name} 的样式包/模板还没下载好（${error?.message ?? error}），请稍后重试。The ${name} resources are not downloaded yet; try again shortly.`); }
  }
  /** Style packs and templates the input box shows: fetched first when the package ships the light layer only. */
  async skillsForUi(names, signal) {
    if (!this.skills) return;
    // Not pinned (only a session's tool calls pin): the picker follows the effective version as it moves.
    await Promise.all(names.map(name => (this.skills.effective(name).ready ? undefined : this.skills.ensure(name, { version: this.skills.effective(name).selected, budgetMs: 120_000, signal }))?.catch(error => this.ctx.logger?.('officesdk/skills')?.warn?.(`${name}: ${error?.message}`))));
    this.styleCache = undefined;
  }
  /** Style packs there are now; cached briefly because the model's runtime context asks on every step. */
  styleIds({ refresh = false } = {}) {
    const now = Date.now();
    if (refresh || !this.styleCache || now - this.styleCache.at > STYLE_CACHE_MS) this.styleCache = { at: now, ids: styleNames(this.styleRoot) };
    return this.styleCache.ids;
  }
  /**
   * The style a presentation in `path` (workspace root or a folder in it) gets when the model names none: the one the
   * user remembered for that workspace while its pack still exists, else default.
   */
  defaultStyleFor(path, options) {
    const remembered = this.styleMemory.rememberedFor(path);
    return remembered && this.styleIds(options).includes(remembered) ? { style: remembered, source: 'workspace' } : { style: DEFAULT_STYLE, source: 'default' };
  }
  /**
   * Runtime context for the model: the workspace's remembered style, only when there is one besides default, and the
   * recommendation the user is answering in this Session (style-suggest.mjs); else ''.
   */
  styleContext(cwd, sessionId) {
    const answered = sessionId ? suggestionContext(this.styleSuggestions.forStep(sessionId), id => this.styleName(id)) : '';
    const workspace = this.workspaceStyleContext(cwd);
    return [workspace, answered].filter(Boolean).join('\n');
  }
  /** A pack's Chinese display name (the English one too when it differs), or '' when it cannot be read. */
  styleName(id) {
    try { const card = styleCard(this.styleRoot, id, { thumb: false }); return card.name.zh + (card.name.en !== card.name.zh ? ` / ${card.name.en}` : ''); }
    catch { return ''; }
  }
  workspaceStyleContext(cwd) {
    const { style, source } = this.defaultStyleFor(cwd);
    if (source !== 'workspace' || style === DEFAULT_STYLE) return '';
    // Only the name: no thumbnail is read on this per-step path.
    let card;
    try { card = styleCard(this.styleRoot, style, { thumb: false }); } catch {}
    const title = card ? ` (${card.name.zh}${card.name.en !== card.name.zh ? ` / ${card.name.en}` : ''})` : '';
    return `Workspace default PPT style (officesdk-pptx): ${style}${title}. Use this pack only when the user requests the workspace default. Otherwise use content design.`;
  }
  /** The input box's style picker: every pack's card, and this workspace's default. */
  async listStyles(workspaceFileScope, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'open', '', 0);
      await this.skillsForUi(['shimo-pptx'], signal);
      const ids = this.styleIds({ refresh: true });
      const styles = styleCards(this.styleRoot, ids, text => this.ctx.logger?.('officesdk/styles')?.warn?.(text));
      return { styles, defaultStyle: this.defaultStyleFor(localScope(workspaceFileScope).workspaceRoot).style };
    }, signal);
  }
  /** The recommendation strip: this Session's open recommendation as cards with reasons (marking it shown), or null. */
  async styleSuggestion(workspaceFileScope, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'open', '', 0);
      const suggestion = this.styleSuggestions.show(workspaceFileScope.sessionId);
      if (!suggestion) return null;
      await this.skillsForUi(['shimo-pptx'], signal);
      const ids = this.styleIds({ refresh: true });
      const warn = text => this.ctx.logger?.('officesdk/styles')?.warn?.(text);
      const cards = styleCards(this.styleRoot, suggestion.candidates.map(item => item.style).filter(id => ids.includes(id)), warn);
      const reasons = new Map(suggestion.candidates.map(item => [item.style, item.reason]));
      const fallback = this.defaultStyleFor(localScope(workspaceFileScope).workspaceRoot).style;
      let defaultCard = null;
      try { defaultCard = styleCard(this.styleRoot, fallback, { thumb: false }); } catch {}
      return { id: suggestion.id, topic: suggestion.topic, candidates: cards.map(card => ({ ...card, reason: reasons.get(card.id) ?? '' })), defaultStyle: defaultCard ?? { id: fallback, name: { zh: fallback, en: fallback } } };
    }, signal);
  }
  /** The user picked, closed the strip, or a new turn began: end that recommendation (only if it is still current). */
  async dismissStyleSuggestion(workspaceFileScope, id, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'open', '', 0);
      return { dismissed: this.styleSuggestions.dismiss(workspaceFileScope.sessionId, typeof id === 'string' ? id : undefined) };
    }, signal);
  }
  async aiPlanStyles(sessionId, signal) {
    const root = await this.skillRoot('shimo-pptx', sessionId, 'styles', { signal });
    const warn = message => this.ctx.logger?.('officesdk/styles')?.warn?.(message);
    return styleCards(root, styleNames(root), warn, { forPlan: true });
  }
  /** AI tool: record the model's recommended packs for the strip above the input box. */
  async aiSuggestStyles(sessionId, { candidates, topic } = {}) {
    const scope = await this.scopeOf(sessionId);
    if (this.skills) await this.skillRoot('shimo-pptx', sessionId, 'styles');
    const ids = this.styleIds({ refresh: true });
    let proposed;
    const named = Array.isArray(candidates) ? candidates.map(item => (item && typeof item.style === 'string' ? { ...item, style: resolveStyle(this.styleRoot, item.style, ids) ?? item.style } : item)) : candidates;
    try { proposed = this.styleSuggestions.propose(sessionId, { candidates: named, topic }, ids); }
    catch (error) { throw new SuiteError('invalid-edit', error.message); }
    const { suggestion, dropped } = proposed;
    const fallback = this.defaultStyleFor(scope.workspaceRoot).style;
    return {
      suggestionId: suggestion.id, shown: true,
      candidates: suggestion.candidates.map((item, index) => ({ index: index + 1, style: item.style, name: this.styleName(item.style), reason: item.reason })),
      ...(dropped.length ? { dropped } : {}),
      defaultStyle: fallback,
      next: 'The user now sees these as cards above the input box, with "use the default" and "see all styles". End your turn here with one short sentence asking them to pick (do not list the styles again). Their choice arrives as their next message.',
    };
  }
  /**
   * The user selected text (or cells) in this tab's document and wrote what to change: record the selection for
   * selection_rewrite and return the message that carries the request into the conversation. The Session is the tab's
   * (its workspaceFileScope), never one the page names.
   */
  async selectionCreate(workspaceFileScope, path, selectionRequest, selectionLanguage, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      if (typeof path !== 'string' || !path) throw new SuiteError('invalid-path', 'path is required.');
      const request = validateSelectionRequest(selectionRequest);
      if (/\.([A-Za-z0-9]+)$/.exec(path)?.[1]?.toLowerCase() !== request.kind) throw new SuiteError('invalid-edit', 'The selection does not match the document type.');
      const record = this.selections.create(workspaceFileScope.sessionId, { path, realPath: await this.realPathOf(localScope(workspaceFileScope), path), name: basename(path), request, lang: selectionLanguage === 'en' ? 'en' : 'zh' });
      record.tracked = selectionRequest.trackRange===true;
      return { id: record.id, message: selectionMessage(record) };
    }, signal);
  }
  async selectionParallel(workspaceFileScope, id, signal) {
    return this.remote(async peer => {
      const sessionId = workspaceFileScope.sessionId;
      const stop = AbortSignal.any([signal, peer.signal].filter(Boolean));
      await this.suite.authorize(peer, workspaceFileScope, stop, 'edit', '', 0);
      const record = this.selections.get(sessionId, id);
      if (record.state !== 'pending' || record.generating) throw new SuiteError('busy', '这处修改已经提交。');
      const lifetime = new AbortController();
      record.generating = lifetime;
      const workerSignal = AbortSignal.any([stop, lifetime.signal]);
      try {
        const agent = await this.ctx.typert.lookups.get('agent')?.resolve(sessionId);
        if (!agent?.session?.append) throw new SuiteError('unavailable', '无法连接当前对话，请重新打开会话后再发送。');
        // One editor command, one durable transcript row. Log-only command events leave the
        // main turn's model history and inbox intact while the selection worker runs.
        const commandId = 'cmd-officesdk-' + id;
        agent.session.append('command/run', { commandId, name: PARALLEL_EDIT_COMMAND, args: parallelEditMessage(record), source: { kind: 'user' } });
        try {
          const replacement = await generateSelectionReplacement(agent, record, workerSignal);
          if (!replacement) {
            this.selections.report(sessionId, id, 'cancelled');
            agent.session.append('command/done', { commandId, kind:'success' });
            return { recorded:true, skipped:true };
          }
          workerSignal.throwIfAborted();
          await this.aiRewriteSelection(sessionId, {selection:id, ...replacement}, workerSignal);
        } catch (error) {
          const text = error.message || String(error);
          agent.session.append('command/done', { commandId, kind:'error', text });
          return { recorded:true, error:text };
        }
        agent.session.append('command/done', { commandId, kind:'success' });
        return { recorded:true };
      } finally { record.generating = false; }
    }, signal);
  }
  /** The user cancelled a waiting selection, or kept / undid a rewritten one, in the tab. */
  async selectionUpdate(workspaceFileScope, id, selectionState, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      return this.selections.report(workspaceFileScope.sessionId, id, selectionState);
    }, signal);
  }
  /**
   * AI tool selection_rewrite: replace the user's selection with `text` (Word) or `values` (spreadsheet), in the editor,
   * without an approval card (the user asked for it there), once per selection.
   */
  async aiRewriteSelection(sessionId, { selection, text, values } = {}, signal) {
    await this.scopeOf(sessionId);
    const record = this.selections.take(sessionId, selection);
    const { kind, anchor, original, cells } = record.request;
    let payload;
    try {
      if (kind !== 'xlsx') {
        if (values !== undefined) throw new SuiteError('invalid-edit', 'This selection is a text range: give text, not values.');
        payload = { text: checkRewriteText(text) };
      } else {
        if (values === undefined) throw new SuiteError('invalid-edit', `This selection is ${anchor.rowCount}×${anchor.columnCount} spreadsheet cells: give values (rows of cell values), not text.`);
        payload = { values: checkRewriteValues(values, anchor) };
      }
    } catch (error) { record.state = 'pending'; throw error; }
    try {
      const result = await this.whileAiWrites(sessionId, record.path, () => this.agents.request(sessionId, { kind: 'rewrite', path: record.path, selection: { id: record.id, kind, anchor, original, ...(cells && { cells }) }, ...payload }, signal));
      record.state = 'used';
      return { ...result, selection: record.id, path: record.path, unsaved: !result.pendingReview && result.applied !== false };
    } catch (error) {
      if (error?.code === 'source-changed') {
        record.state = 'stale';
        throw new SuiteError('selection-stale', `The selected text changed since the user selected it, so nothing was replaced. Ask them to select it again and send the request from the editor. (${error.message})`);
      }
      // Stopped while writing: what was written stays (no rollback), so the selection cannot be applied again.
      record.state = error?.code === 'cancelled' ? 'used' : 'pending';
      throw error;
    }
  }
  async listDrafts(workspaceFileScope, signal) { return this.remote(peer => this.suite.listDrafts(localScope(workspaceFileScope), signal, peer), signal); }
  async discardDraft(workspaceFileScope, draftId, signal) { return this.remote(peer => this.suite.discardDraft(localScope(workspaceFileScope), draftId, signal, peer), signal); }
  async exportDraft(workspaceFileScope, draftId, target, signal) { return this.remote(peer => this.suite.exportDraft(localScope(workspaceFileScope), draftId, { target }, signal, peer), signal); }

  /** Client long poll for AI document commands addressed to this Session. */
  async agentNext(workspaceFileScope, confirmDelivery, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      const command = await this.agents.next(workspaceFileScope.sessionId, AbortSignal.any([signal, peer.signal].filter(Boolean)), confirmDelivery === true);
      // The 0.4 sidebar also stats the resource itself. Keep the tool's path
      // unchanged, but give the tab the absolute spelling used by the file tree.
      if (!command?.path || !workspaceFileScope.roots) return command;
      return { ...command, resourcePath: workspaceLocation(workspaceFileScope, command.path).path };
    }, signal);
  }
  async agentAlive(workspaceFileScope, requestId, deliveryToken, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      return { alive: this.agents.alive(workspaceFileScope.sessionId, requestId, deliveryToken) };
    }, signal);
  }
  async agentReply(workspaceFileScope, requestId, ok, result, code, message, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      return { accepted: this.agents.reply(workspaceFileScope.sessionId, requestId, { ok: ok === true, result, code, message }) };
    }, signal);
  }

  /** The tab's Stop: the model's generation of this file asks for each batch again from now on. */
  async agentStop(workspaceFileScope, path, signal) {
    return this.remote(async peer => {
      await this.suite.authorize(peer, workspaceFileScope, signal ?? peer.signal, 'edit', '', 0);
      const generation = await this.generationOf(workspaceFileScope.sessionId, workspaceFileScope, path);
      if (generation) generation.stopped = true;
      return { stopped: Boolean(generation) };
    }, signal);
  }

  /** The real path a Session path names, for matching generation windows; undefined if it cannot be resolved. */
  async realPathOf(scope, path) {
    try { return await realpath(resolvePath(scope.workspaceRoot, path)); } catch { return undefined; }
  }
  /**
   * The window for the file `path` names, if this Session created that very file: the same real path and the same
   * file identity (device and inode) as right after presentation_create wrote it. A file swapped in later does not inherit it.
   * Kit saves in place and keeps the inode; a save that renames a new file over it (Core's writer.replace) ends the
   * window, so later batches ask again: it fails closed.
   */
  async generationOf(sessionId, scope, path) {
    const real = await this.realPathOf(scope, path);
    const key = real && `${sessionId}\0${real}`;
    const generation = key && this.generations.get(key);
    if (!generation) return undefined;
    const now = await lstat(real).catch(() => undefined);
    if (!now || now.dev !== generation.dev || now.ino !== generation.ino) { this.generations.delete(key); return undefined; }
    return generation;
  }

  async creationTemplate(sessionId, scope, { path, style, intent, slideCount, slideLayouts, reportingData }, signal) {
    // No style named: the workspace's remembered one (the input box's PPT style picker), else default.
    // A named style may be a display name or alias; unknown ones fail in loadStyle.
    let styleRoot = await this.skillRoot('shimo-pptx', sessionId, 'styles', { signal });
    // A style the session's pinned version lacks but the newer effective one has (a skill update mid-session, §4.5 J1).
    if (this.skills && style !== undefined && style !== null && !resolveStyle(styleRoot, style)) {
      const current = this.skills.repin('shimo-pptx', sessionId);
      if (current && resolveStyle(join(current, 'styles'), style)) { styleRoot = join(current, 'styles'); this.ctx.logger?.('officesdk/skills')?.info?.(`shimo-pptx: moved session to ${current} for style ${style}`); }
    }
    let chosen;
    if (style != null) chosen = { style: resolveStyle(styleRoot, style) ?? style, source: 'given' };
    else {
      const ids = styleNames(styleRoot);
      const packs = ids.flatMap(id => {
        try {
          const spec = readJson(join(styleRoot,id,'style.json'));
          const meta = spec.meta ?? {};
          const terms = [meta.name?.zh,meta.name?.en,...(meta.aliases ?? []),...Object.values(meta.scenarios ?? {}).flat()].filter(term => typeof term === 'string');
          return [{ id, terms, count:spec.fixed_deck?.flexible ? undefined : spec.fixed_deck?.slideCount }];
        } catch { return []; }
      });
      const match = pptTemplate(intent,path,packs,slideCount);
      chosen = match ? {style:match,source:'scenario'} : this.defaultStyleFor(scope.workspaceRoot,{refresh:true});
      const fallback = packs.find(pack => pack.id === chosen.style);
      if (!match && fallback?.count && (slideCount && slideCount !== fallback.count || chosen.style === 'slide-000')) chosen = {style:DEFAULT_STYLE,source:'default'};
    }
    const preferFlexible = (slideLayouts !== undefined && reportingData === undefined) || (slideCount === undefined && style == null && reportingData === undefined);
    return { ...loadStyle(styleRoot, chosen.style, slideCount, preferFlexible), source: chosen.source, styleRoot };
  }

  /**
   * AI tool: a new presentation from a style pack's template, written where the Session may write (outside the
   * workspace only with `approve`), then opened beside the conversation. The file is the model's to generate:
   * its edits apply without a card per batch until the user stops it or the budget runs out.
   */
  async aiCreate(sessionId, { path, style, intent, slideCount, slideLayouts, reportingData, designMode }, { approve, signal, uniquePath = false } = {}) {
    const scope = await this.scopeOf(sessionId);
    if (typeof path !== 'string' || !/\.pptx$/i.test(path)) throw new SuiteError('invalid-path', 'presentation_create makes .pptx files; give a path ending in .pptx.');
    if (slideCount === undefined && Array.isArray(slideLayouts)) slideCount = slideLayouts.length;
    if (slideCount !== undefined && (!Number.isInteger(slideCount) || slideCount < 1 || slideCount > PPTX_LIMITS.maxPlannedSlides)) {
      throw new SuiteError('invalid-edit', `slideCount must be between 1 and ${PPTX_LIMITS.maxPlannedSlides}.`);
    }
    if (slideLayouts !== undefined && (!Array.isArray(slideLayouts) || slideLayouts.length !== slideCount || slideLayouts.some(role => !['cover','content','title','closing','blank'].includes(role)))) {
      throw new SuiteError('invalid-edit', 'Provide one valid slide layout role for each planned slide.');
    }
    const content = designMode === 'content';
    if (content) {
      if (style != null || reportingData != null || !slideCount) throw new SuiteError('invalid-edit', 'Content design needs a slide count without template arguments.');
      slideLayouts = Array(slideCount).fill('blank');
    }
    // The zero-slide container supplies the engine's blank layout only. Do not inherit a pack palette or slots.
    const { template, summary, source, styleRoot } = content ? {
      template: readFileSync(join(packageRoot, 'skills', 'shimo-pptx', 'styles', DEFAULT_STYLE, 'template.pptx')),
      summary: { designMode: 'content', layout: 'blank', instruction: 'Compose each slide from the material with editable text, shapes and images. Choose a consistent palette and typography.' },
      source: 'content',
    } : await this.creationTemplate(sessionId, scope, { path, style, intent, slideCount, slideLayouts, reportingData }, signal);
    const fixed=summary.fixedDeck;
    if (fixed && slideCount !== undefined && slideCount !== fixed.slideCount) throw new SuiteError('invalid-edit', `This template has ${fixed.slideCount} fixed pages. Keep the planned content and choose a flexible layout, or use the original if its structure was requested.`);
    if (reportingData !== undefined && (!fixed || summary.name !== 'slide-002' || !reportingData || typeof reportingData !== 'object' || Array.isArray(reportingData) || Object.keys(reportingData).some(key => !['chart', 'bars', 'statuses'].includes(key)))) {
      throw new SuiteError('invalid-edit', 'reportingData applies to the original eight-page report only. Keep the planned slide count and use editable content on flexible pages.');
    }
    // Flexible layouts retain the original placeholders for callers that chose them.
    // A new scenario-guided deck gives the writer space for independent editable objects.
    if (!fixed && intent && !slideLayouts && slideCount >= 3) {
      slideLayouts = Array.from({length:slideCount},(_,i) =>
        i === 0 ? 'cover' : i === slideCount-1 ? 'closing' : i === 1 ? 'content' : 'title');
    }
    const data = fixed ? await blankExistingDeck({ stylesRoot: styleRoot, style: summary.name, dataRoot: this.dataRoot, signal, reportingData }) : template;
    if (fixed && fixed.textSlots === 'text-slots.json') summary.textSlots=readJson(join(styleRoot,summary.name,'text-slots.json'));
    let created;
    const requestedPath = path;
    for (let number = 1; !created; number++) {
      if (number > 1) path = requestedPath.replace(/\.pptx$/i, ext => ` (${number})${ext}`);
      const writeSignal = signal ?? AbortSignal.timeout(30_000);
      try {
        created = await this.writer.create(scope, path, data, writeSignal);
      } catch (error) {
        if (error?.code === 'exists' && uniquePath && number < 1000) continue;
        if (error?.code !== 'sandbox-denied' || !error.details?.outside) throw error;
        const outcome = await approve?.(`Create ${path} (outside the workspace) for a new presentation`);
        if (outcome !== 'allowed-once') throw new SuiteError('sandbox-denied', `The user did not allow creating ${path} outside the workspace (${outcome ?? 'no approval channel'}). Create it inside the workspace instead.`, { outside: true });
        created = await this.writer.create(scope, path, data, writeSignal, { approved: true });
      }
    }
    // The writer resolved the target before writing; the window is that path, as long as it stays this regular file.
    const real = created.absolutePath;
    const identity = await lstat(real).catch(() => undefined);
    const windowed = Boolean(identity?.isFile() && await this.realPathOf(scope, real) === real);
    const plannedCount = fixed?.slideCount ?? slideCount;
    const slideProgress = plannedCount && { count: plannedCount, done: new Set(), partial: new Set(),
      ...(!fixed && { plan: { slideCount, slideLayouts } }) };
    if (windowed) this.generations.set(`${sessionId}\0${real}`, { slideProgress, steps: slideCount ?? 0, imageBytes: 0, reserved: { steps: 0, imageBytes: 0 }, stopped: false, dev: identity.dev, ino: identity.ino });
    // A style is settled once a deck exists: the recommendation strip has nothing left to ask.
    this.styleSuggestions.dismiss(sessionId);
    const read = await this.agents.request(sessionId, { kind: 'read', path:sidebarPath(scope,path), ...(fixed ? {initialBlank:'ppt-template'} : slideCount ? {slideCount, slideLayouts} : {}) }, signal);
    return { created: true, style: summary, styleSource: source, ...read, path: sidebarPath(scope, path), generating: windowed };
  }

  /** AI tool: a new Word document from a shimo-docx template, generated live like presentation_create (host/document.mjs). */
  async aiCreateDocument(sessionId, args, options) { return createDocument(this, sessionId, args, options); }
  async aiFinishProjectTable(sessionId, args, signal) { return finishProjectTable(this, sessionId, args, signal); }
  async aiFinishMeetingTable(sessionId, args, signal) { return finishProjectTable(this, sessionId, {path:args.path,milestones:args.decisions}, signal, 'meeting'); }
  async aiFinishProposalTable(sessionId, args, signal) { return finishProjectTable(this, sessionId, {path:args.path,milestones:args.rows}, signal, 'proposal'); }
  /** AI tool: a new workbook from a shimo-xlsx template, generated live the same way. */
  async aiCreateSpreadsheet(sessionId, args, options) { return createSpreadsheet(this, sessionId, args, options); }

  /**
   * The model names images by path; the Host reads each one the Session can read and passes its bytes on. Sizes are
   * checked for the whole batch before any file is read, and files are read one at a time. A whole-file read is
   * capped by WorkspaceFiles (`maxFileBytes`); a ranged read cannot be used, its window is at most `maxBytes` (2 MB).
   */
  async loadImages(scope, ops, signal) {
    const list = Array.isArray(ops) ? ops : [];
    if (list.length > PPTX_LIMITS.maxOps) throw new SuiteError('invalid-edit', `At most ${PPTX_LIMITS.maxOps} operations per edit.`);
    const max = PPTX_LIMITS.maxImageBytes, mb = bytes => bytes / 1024 / 1024;
    const images = [];
    let total = 0;
    for (const [index, op] of list.entries()) {
      if (!op || typeof op !== 'object' || op.op !== 'addImage') continue;
      if (typeof op.path !== 'string' || !op.path) throw new SuiteError('invalid-edit', `Operation ${index + 1}: addImage needs the path of a PNG or JPEG file.`, { index });
      let info;
      try { info = await this.suite.source.stat(scope, op.path, signal); }
      catch (error) { throw new SuiteError('invalid-edit', `Operation ${index + 1}: cannot read ${op.path}: ${error?.message ?? error}`, { index }); }
      const size = Number(info?.size ?? info?.bytes ?? 0);
      if (size > max) throw new SuiteError('invalid-edit', `Operation ${index + 1}: the image is larger than ${mb(max)} MB.`, { index });
      total += size;
      if (total > PPTX_LIMITS.maxBatchImageBytes) throw new SuiteError('invalid-edit', `Operation ${index + 1}: images in one edit add up to more than ${mb(PPTX_LIMITS.maxBatchImageBytes)} MB; split the edit.`, { index });
      images.push(index);
    }
    const loaded = [...list];
    let imageBytes = 0;
    for (const index of images) {
      const { imageBase64: _bytes, imageType: _type, ...rest } = list[index];
      let bytes;
      try {
        const read = await this.suite.source.readBytes(scope, rest.path, {}, signal);
        bytes = new Uint8Array(read?.data ?? read);
      } catch (error) { throw new SuiteError('invalid-edit', `Operation ${index + 1}: cannot read ${rest.path}: ${error?.message ?? error}`, { index }); }
      // A file that grew after the size check is still capped.
      if (bytes.byteLength > max) throw new SuiteError('invalid-edit', `Operation ${index + 1}: the image is larger than ${mb(max)} MB.`, { index });
      const imageType = imageTypeOf(bytes);
      if (!imageType) throw new SuiteError('invalid-edit', `Operation ${index + 1}: ${rest.path} is not a PNG or JPEG image.`, { index });
      imageBytes += bytes.byteLength;
      if (imageBytes > PPTX_LIMITS.maxBatchImageBytes) throw new SuiteError('invalid-edit', `Operation ${index + 1}: images in one edit add up to more than ${mb(PPTX_LIMITS.maxBatchImageBytes)} MB; split the edit.`, { index });
      loaded[index] = { ...rest, imageType, imageBase64: Buffer.from(bytes).toString('base64') };
    }
    return { ops: loaded, imageBytes };
  }

  /** The Session's file scope, as WorkspaceFiles and the writer expect it. */
  async scopeOf(sessionId) {
    const scope = await this.ctx.typert.lookups.get('workspaceFileScope')?.resolve(sessionId);
    if (!scope || scope.sessionId !== sessionId) throw new SuiteError('forbidden', 'The Session is no longer available.');
    return localScope(scope);
  }

  /** AI tool: open the document beside the conversation and describe it. `callId` lets the Client label the chat row. */
  async vacantPresentationTarget(sessionId, path, signal) {
    const scope = await this.scopeOf(sessionId);
    try { await this.ctx.workspaceFiles.stat(scope, workspaceLocation(scope, path), signal); }
    catch (error) { return ['ENOENT','workspace-file/not-found'].includes(error?.code); }
    return false;
  }

  async aiRead(sessionId, path, signal,  { callId, editTarget, previewPhase, resumeCount } = {}) {
    const scope = await this.scopeOf(sessionId);
    if (previewPhase) {
      if (!['prepare','ready'].includes(previewPhase) || typeof path !== 'string' || !/\.pptx$/i.test(path)) throw new SuiteError('invalid-path','Presentation preview requires a .pptx target.');
      if (previewPhase === 'ready') await this.suite.source.stat(scope,path,signal);
      return this.agents.request(sessionId,{kind:'read',path:sidebarPath(scope,path),previewPhase},signal);
    }
    if (Number.isInteger(resumeCount) && resumeCount > 0 && resumeCount <= PPTX_LIMITS.maxPlannedSlides && /\.pptx$/i.test(path)) {
      // Only a cancelled create with its untouched zero-slide seed can reinitialize the live canvas.
      const seed = readFileSync(join(packageRoot, 'skills', 'shimo-pptx', 'styles', DEFAULT_STYLE, 'template.pptx'));
      const original = await this.suite.source.readBytes(scope, path, {range:{offset:0, length:seed.length + 1}}, signal);
      if (Buffer.from(original.data).equals(seed) && original.eof) {
        return this.agents.request(sessionId, { kind:'read', path, callId, resumePlan:{slideCount:resumeCount, slideLayouts:Array(resumeCount).fill('blank')} }, signal);
      }
    }
    return this.agents.request(sessionId, { kind: 'read', path, ...(callId && { callId }), ...(editTarget && { editTarget }) }, signal);
  }

  /** The editing Kit view of `path` in this Session, if the document is open through Kit. */
  kitViewFor(sessionId, path) {
    for (const view of this.kitDocs?.views.values() ?? []) {
      if (view.closed || view.stale || !view.writer || view.scope.sessionId !== sessionId) continue;
      if (resolvePath(view.scope.workspaceRoot, path) === resolvePath(view.scope.workspaceRoot, view.path) || resolvePath(view.scope.workspaceRoot, path) === view.realPath) return view;
    }
    return undefined;
  }

  /** While the AI writes into a Kit view, saving and exporting it wait (spec §12.5). */
  async whileAiWrites(sessionId, path, run, reservation) {
    const view = this.kitViewFor(sessionId, path);
    if (view?.workspaceReservation && view.workspaceReservation!==reservation)
      throw new SuiteError('busy','WORKSPACE_PROTECTED. Use the confirmed Office Workspace plan.');
    const done = view ? this.kitDocs.aiBegin(view.id) : () => {};
    try { return await run(); } finally { done(); }
  }

  /** AI tool: show the change for confirmation, apply it in the editor. The file is untouched until a save. */
  async aiEdit(sessionId, { path, ops, summary, callId, readToken, completedSlideIds, requireReview=false }, signal, workspaceEdit) {
    const scope = await this.scopeOf(sessionId);
    const editId = randomUUID();
    // Too many new slides fails before images are read or the editor is asked; the editor checks again.
    if (countNewSlides(ops) > PPTX_LIMITS.maxNewSlides) throw new SuiteError('invalid-edit', NEW_SLIDES_MESSAGE);
    const loaded = await this.loadImages(scope, ops, signal);
    // A file the model created and is still generating applies without a card, within its budget.
    const generation = await this.generationOf(sessionId, scope, path);
    if (generation?.tableFrozen) throw new SuiteError('busy', 'The project table is being committed; wait until it completes.');
    const steps = Array.isArray(ops) ? ops.length : 0;
    // The budget counts batches still running too, so parallel edits cannot overshoot it.
    const used = generation && { steps: generation.steps + generation.reserved.steps, imageBytes: generation.imageBytes + generation.reserved.imageBytes };
    const auto = !requireReview && Boolean(generation && !generation.stopped && used.steps + steps <= GENERATION_LIMITS.maxSteps && used.imageBytes + loaded.imageBytes <= GENERATION_LIMITS.maxImageBytes);
    if (auto) { generation.reserved.steps += steps; generation.reserved.imageBytes += loaded.imageBytes; }
    let result;
    try { result = await this.whileAiWrites(sessionId, path, () => this.agents.request(sessionId, { kind: 'edit', path, ...(workspaceEdit && {workspaceView:workspaceEdit.id,workspaceEdit:{revision:workspaceEdit.revision,...(workspaceEdit.direct===true && workspaceEdit.reservation && {direct:true,refresh:workspaceEdit.refresh===true,linked:workspaceEdit.linked===true})}}), ops: loaded.ops, summary, editId, ...(completedSlideIds !== undefined && {completedSlideIds}), ...(callId && { callId }), ...(auto && { auto: true }), ...(auto && generation.slideProgress && { slideProgress: slideSnapshot(generation) }), ...(typeof readToken === 'string' && { readToken }) }, signal), workspaceEdit?.reservation); }
    catch (error) {
      // Stopped from the tab while this batch ran: the window is over (a PPT batch is undone; Word keeps the steps it finished).
      if (generation && error?.code === 'cancelled') generation.stopped = true;
      throw error;
    } finally {
      if (auto) { generation.reserved.steps -= steps; generation.reserved.imageBytes -= loaded.imageBytes; }
    }
    if (generation && auto && !result?.declined) { generation.steps += steps; generation.imageBytes += loaded.imageBytes; }
    if (auto && generation.slideProgress && result?.applied > 0 && !result.declined && !result.pendingReview) {
      const pages = generation.slideProgress, finished = new Set(completedSlideIds ?? result.slideIds);
      for (const id of result.slideIds ?? []) {
        pages.done.delete(id);
        pages.partial.delete(id);
        (finished.has(id) ? pages.done : pages.partial).add(id);
      }
      if (pages.done.size === pages.count) delete generation.slideProgress;
    }
    if (result?.declined) return { declined: true };
    if (result?.pendingReview) return { ...result, editId, unsaved: false };
    // Selections still waiting on this file no longer hold what the user selected.
    const real = await this.realPathOf(scope, path);
    if (real) this.selections.staleFor(sessionId, real);
    return { ...result, editId, unsaved: true, ...(generation && { generating: auto && !generation.stopped }) };
  }

  /** AI tool: undo the most recent AI edit inside the editor. */
  async aiUndo(sessionId, { path, editId }, signal) {
    await this.scopeOf(sessionId);
    return this.whileAiWrites(sessionId, path, () => this.agents.request(sessionId, { kind: 'undo', path, editId }, signal));
  }

  /** AI save of a Kit view: the page hands over what it holds, then Kit writes the authorized real path. */
  async aiSaveKit(sessionId, scope, path, view, { approve, signal, workspaceSave }) {
    if (view.workspaceReservation && view.workspaceReservation!==workspaceSave?.reservation)
      throw new SuiteError('busy','WORKSPACE_PROTECTED. Use the confirmed Office Workspace plan.');
    const flushed = await this.agents.request(sessionId, { kind: 'flush', path, ...(workspaceSave && {workspaceView:view.id}) }, signal);
    if (workspaceSave && flushed?.editRevision!==workspaceSave.revision)
      throw new SuiteError('source-changed','TARGET_CHANGED during save.');
    if (!view.unsaved) return { saved: false, unchanged: true, path: view.realPath };
    let approved = false;
    const access = await this.writer.accessFor(scope, view.realPath);
    if (access === 'denied') throw new SuiteError('sandbox-denied', `This Session cannot write ${view.realPath} (read only). The changes stay in the editor; switch the Session to a writable mode, then save.`);
    if (access === 'outside') {
      const outcome = await approve?.(`Write ${view.realPath} (outside the workspace) with the ${nounOf(path)} edits`);
      if (outcome !== 'allowed-once') throw new SuiteError('sandbox-denied', `The user did not allow writing ${view.realPath} outside the workspace (${outcome ?? 'no approval channel'}). The changes stay in the editor; they can save from the panel.`, { outside: true });
      approved = true;
    }
    let saved;
    try { saved = await this.kitDocs.save(view.id, view.peer, { approved, signal, ...(workspaceSave && {reservation:workspaceSave.reservation,expectedSequence:workspaceSave.sequence,beforeWrite:workspaceSave.check}) }); }
    catch (error) { throw fromKit(error); }
    this.agents.notify(sessionId, { kind: 'saved', path, version: saved.version, editRevision: flushed?.editRevision });
    return { saved: true, path: view.realPath, ...(workspaceSave && {version:saved.version}) };
  }

  /**
   * AI tool: write the editor's changes back to the file. A target outside the writable roots needs
   * `approve(reason)` to return 'allowed-once' (DSH approval, asked inside the tool's turn).
   */
  async aiSave(sessionId, path, { approve, signal, workspaceSave } = {}) {
    const scope = await this.scopeOf(sessionId);
    const kitView = this.kitViewFor(sessionId, path);
    if (workspaceSave && kitView?.id!==workspaceSave.id) throw new SuiteError('source-changed','VIEW_CHANGED');
    if (kitView) {
      // Check the generation before saving. A successful atomic write can replace the inode.
      const generation=await this.generationOf(sessionId,scope,path);
      const result = await this.aiSaveKit(sessionId, scope, path, kitView, { approve, signal, workspaceSave });
      if (result.saved || result.unchanged) {
        if(generation && !generation.stopped && !generation.layoutFinished){
          this.agents.notify(sessionId,{kind:'generation-finished',path,points:await workbookFontPoints(kitView.realPath)});
          generation.layoutFinished=true;
        }
        if (generation && kitView.suite==='presentation') delete generation.slideProgress;
      }
      return result;
    }
    const session = await this.suite.find(scope, path, { principal: 'owner' }, signal);
    if (!session) throw new SuiteError('not-found', nounOf(path) === 'presentation' ? 'That presentation is not open, so there is nothing to save. Use presentation_read first.' : `That ${nounOf(path)} is not open, so there is nothing to save. Read it first.`);
    if (!this.suite.dirty(session)) return { saved: false, unchanged: true, version: session.baseVersion, path: session.absolutePath };
    let approved = false;
    const access = await this.suite.writeAccess(session);
    if (access === 'denied') throw new SuiteError('sandbox-denied', `This Session cannot write ${session.absolutePath} (read only). The changes stay in the editor; switch the Session to a writable mode, then save.`);
    if (access === 'outside') {
      const outcome = await approve?.(`Write ${session.absolutePath} (outside the workspace) with the ${nounOf(path)} edits`);
      if (outcome !== 'allowed-once') throw new SuiteError('sandbox-denied', `The user did not allow writing ${session.absolutePath} outside the workspace (${outcome ?? 'no approval channel'}). The changes stay in the editor; they can save from the panel.`, { outside: true });
      approved = true;
    }
    const written = await this.suite.saveSession(session, signal ?? AbortSignal.timeout(300_000), { approved, peer: session.peer, system: !session.peer?.id });
    this.agents.notify(sessionId, { kind: 'saved', path, version: written.version, editRevision: written.editRevision });
    return { saved: true, ...written };
  }
}

/** Same-origin writes only: the Origin header must name the host this request reached. */
export function sameOrigin(origin, req) {
  const host = req.headers.host;
  if (!host) return false;
  try {
    const url = new URL(origin);
    // Browsers never let a web page claim the desktop app scheme as its Origin.
    if (url.protocol === 'dsh-app:') return true;
    return url.host === host && (url.protocol === 'http:' || url.protocol === 'https:');
  } catch { return false; }
}
