import {placement,moveDocument} from './document-actions.mjs';
import {hostInteractions} from '../../../workspace/host-interactions.mjs';
import manifest from '../../package.json' with { type: 'json' };
import { registerPackageDescription } from './package-description.mjs';
import {createFeedbackAddress, fileActionOrder, fileActionPaths, fileIconMetrics} from '../../../workspace/file-actions.mjs';
import {officeIcon, officeWebsite, openOfficeWebsite} from '../../../core/src/browser/office-brand.mjs';
import { registerDeckChat } from './deck-chat.mjs';
import { createEditSurfaces } from './edit-surfaces.mjs';
import { DocumentController } from './controller.mjs';
import { failureKind, fileAddress, parseSource } from './address.mjs';
import { baseName, isAbsolute, joinPath, parentOf, segments } from './paths.mjs';
import { AGENT_FORMATS, AgentBridge, ControllerRegistry, deckOpener } from './agent.mjs';
import { createEditorFrame } from './editor-frame.mjs';
import { createToolViewStore, registerToolViews } from './tool-views.mjs';
import { registerStyleRecommendations } from './style-picker.mjs';
import { registerStyleFlows } from './style-flows.mjs';
import { registerDocumentContext } from './document-context.mjs';
import { fill } from './whats-new.mjs';
import { cursorConfirmation, createComposerRegistry, handleSelectionRequest, pushComposerState, registerSelectionComposer } from './selection-bridge.mjs';
import { anyUnsaved, cancelKey, copyName, createToolbarPrefs, createUpdateWatch, editButtons, menuKey, modeButtons, nameProblem, placeMenu, rovingKey, toolbarBusy, updateEntry, updatePanelView, watchTabEdits } from './toolbar.mjs';
import { mountStyles } from './styles.mjs';

export const inject = ['documentPreviews', 'slots', 'locale', 'connection'];
const NS = 'shimoPreview';
// One literal on purpose: a trimmed test package could narrow it to the suites it ships.
const EXTENSIONS = 'docx,xlsx,pptx'.split(',');
const MESSAGES = {
  en: { fileNew:'New', createWord:'Blank document', createExcel:'Blank workbook', createPpt:'Blank Presentation', undo: 'Undo', redo: 'Redo', fileMore: 'More options', playSlides: 'From Beginning', reveal: 'Open File Location', feedback: 'Feedback', website: 'OfficeSDK website', title: 'OfficeSDK', preparingSlides: 'Preparing {count} slides…', lang: 'en', savedBadge:'Saved', autoSavedBadge:'Saved automatically', missingFile:'This file is unavailable. Check that it is still in the workspace, then retry.', renderTimeout:'The editor took too long to open. Try again.', loading: 'Loading document…', edit: 'Edit', view: 'Read only', save: 'Save', saving: 'Saving…', export: 'Download', drafts: 'Drafts',
    diverged: 'The file changed outside this editor. Discard your edits and reload, or keep them as a copy.', discard: 'Discard and reload', keepCopy: 'Download my version',
    conflict: 'The file changed before saving. Your edits were kept as a draft.', retry: 'Try again', noDrafts: 'No drafts', unsaved: 'Unsaved changes',
    proposalTitle: 'AI wants to change this presentation', apply: 'Apply', decline: 'Discard', danger: 'This edit deletes content or changes many slides. Check it before applying.',
    module_slideshow: 'Slide show', focusMode: 'Focus mode', exitFocus: 'Exit focus mode', generating: 'AI is generating this file', stopGenerating: 'Stop', generationStopped: 'Stopped: AI edits ask first again',
    unsavedBadge: 'Unsaved', unsavedApprovalBadge: 'Unsaved (editing not allowed yet)', unstagedBadge: 'Latest change not handed to DSH yet — retrying', saveOutside: 'Allow editing the original file? Once allowed, changes in this tab are saved to it automatically.', saveConfirm: 'Allow editing', authorize: 'Allow editing', authorizeTitle: 'Changes in this tab will be saved to the original file automatically', authorized: 'Editing allowed', authorizedTitle: 'Changes are saved to the original file automatically', readOnlyTitle: 'This Session is read-only; switch it to a writable mode to edit the original file', authorizeHint: 'You are changing this file, but editing the original file is not allowed yet, so nothing is saved. Once allowed, changes are saved to it automatically.', readOnlyHint: 'This Session is read-only: changes here are not saved to the original file.', later: 'Later', updateTo: 'Update to {version}', updating: 'Updating…', modeEdit: 'Edit mode', modeView: 'Read mode', modeSelected: '{mode} · selected', modeSwitch: '{mode} · click to switch', modeBlocked: 'Some changes are not saved yet, so the document stays in edit mode.', viewBlockedTitle: 'Unsaved changes: allow editing so they are saved, then switch to read mode', updateTitle: 'Plugin update', updateNew: 'New version', updateAvailable: 'View changes in v{version}', updateCurrent: 'Current version', updateLatest: 'New version', updateNow: 'Update', updateUnsaved: 'Some documents have unsaved changes. Save them before updating.', updateKeeps: 'Open documents reload with the new version.', updateInstalled: 'Updated to {version}', updateInstalledTitle: 'Restart DSH if the new version does not load by itself', updateFailed: 'Update failed', updatingLabel: 'Updating plugin', updateReadyLabel: 'Plugin update ready', updateProduct: 'OfficeSDK v{version}', updatePreparing: 'Updating', updatePreparingNote: 'Preparing the update…', updateGotIt: 'Got it', updateReadyRestart: 'The update is ready. Save your files, then restart DSH to use it.', updateReadyLoaded: 'The update is ready; the new version is loading.', updateNotes: 'What’s new', updateNotesFallback: 'Could not load the release notes for this version.', toolbar: 'Quick access', customize: 'Customize Quick Access Toolbar', module_save: 'Save', module_saveAs: 'Save As', module_print: 'Print', module_layout: 'Ribbon layout', module_mode: 'Edit / view mode', module_update: 'Plugin update', busyTitle: 'Wait until the current save finishes', saveViewTitle: 'Nothing to save in read mode', saveAsTitle: 'Save As', saveAsName: 'Save as', saveAsFormat: 'Format', saveAsWhere: 'Where', saveAsChoose: 'Choose…', saveAsOutside: 'This place is outside the workspace; saving allows writing here.', saveAsSave: 'Save', copySuffix: ' copy', nameEmpty: 'Enter a file name.', nameCharacters: 'A file name cannot contain / \\ : * ? " < > |', nameDot: 'A file name cannot start with a dot.', nameSame: 'That is this document itself; use Save instead.', targetBusy: 'Another program has that file open. Close it there, then save again.', replacePrompt: '“{name}” already exists. Replace it?', replace: 'Replace', saveAsFailed: 'Not saved: ', saveAsAction: 'Save As…', openUnsupported: 'Only Word, Excel and PowerPoint files open here.', workspace: 'Workspace', keptEditing: 'New edits kept arriving while saving; try again.', saveAsKept: 'The copy is saved; the original kept its unsaved edits in the editor record: ', savedLabel: 'Saved', autosaveFailed: 'Not saved', cancel: 'Cancel', saveFailed: 'Not saved: ', diskChanged: 'The file changed on disk since your unsaved edits.', useDisk: 'Use the disk version', keepEdits: 'Keep my edits', overwritePrompt: 'Another program changed the file. Replace it with this version?', overwriteConfirm: 'Replace', engineDownloading: 'Downloading the document engine (first use) {received}/{total} MB…', engineFallback: ' The npm registry is unreachable; downloading from another source.', engineTesting: ' (this platform is in test)', fallbackPreview: 'The editor is unavailable; showing a read-only preview.', fallbackUnsaved: 'The editor is unavailable; showing a read-only preview of the file on disk. Your unsaved edits are still kept in the edit record.',
    op_setText: 'Text', op_setFont: 'Font', op_setAlignment: 'Alignment', op_setFill: 'Fill', op_setGeometry: 'Position/size', op_addTextBox: 'New text box',
    op_deleteShape: 'Delete shape', op_addSlide: 'New slide', op_deleteSlide: 'Delete slide', op_moveSlide: 'Move slide',
    proposalTitleDocument: 'AI wants to change this document', dangerDocument: 'This edit deletes paragraphs, and AI edits to Word cannot be undone automatically. Check it before applying.',
    op_insertParagraph: 'New paragraph', op_replaceText: 'Replace text', op_formatParagraph: 'Format', op_deleteParagraph: 'Delete paragraph', op_insertTable: 'New table', op_setCell: 'Cell', op_insertPageBreak: 'Page break',
    proposalTitleSpreadsheet: 'AI wants to change this spreadsheet', dangerSpreadsheet: 'This edit clears cells or deletes rows or columns, and AI edits to spreadsheets cannot be undone automatically. Check it before applying.',
    op_setValues: 'Values', op_setFormula: 'Formula', op_formatRange: 'Format', op_clearRange: 'Clear', op_addSheet: 'New sheet', op_renameSheet: 'Rename sheet', op_activateSheet: 'Switch sheet', op_insertRows: 'Insert rows', op_deleteRows: 'Delete rows', op_insertColumns: 'Insert columns', op_deleteColumns: 'Delete columns', op_setColumnWidth: 'Column width', op_freezeRows: 'Freeze rows', op_addChart: 'New chart' },
  zh: { fileNew:'新建', createWord:'新建 Word', createExcel:'新建 Excel', createPpt:'新建 PPT', undo: '上一步', redo: '下一步', fileMore: '更多', playSlides: '播放幻灯片', reveal: '打开所在文件夹', feedback: '提交反馈', website: 'OfficeSDK 官网', title: 'OfficeSDK', preparingSlides: '正在准备 {count} 页幻灯片…', lang: 'zh', savedBadge:'已保存', autoSavedBadge:'已自动保存', missingFile:'暂时无法读取此文件，请确认它仍在工作区后重试。', renderTimeout:'编辑器打开超时，可重试。', loading: '正在加载文档…', edit: '编辑', view: '只读', save: '保存', saving: '正在保存…', export: '下载', drafts: '草稿',
    diverged: '文件已在外部修改。可以放弃修改并重新加载，或保留你的版本。', discard: '放弃修改并重新加载', keepCopy: '下载我的版本',
    conflict: '保存前文件已变化，你的修改已保存为草稿。', retry: '重试', noDrafts: '没有草稿', unsaved: '有未保存的修改',
    proposalTitle: 'AI 想修改这份演示文稿', apply: '应用', decline: '放弃', danger: '这次修改会删除内容或改动大量页面，请确认后再应用。',
    module_slideshow: '幻灯片放映', focusMode: '专注模式', exitFocus: '退出专注模式', generating: 'AI 生成中', stopGenerating: '停止', generationStopped: '已停止，之后 AI 的修改会先问你',
    unsavedBadge: '未保存', unsavedApprovalBadge: '未保存（未授权修改）', unstagedBadge: '最新修改还没交给 DSH，正在重试', saveOutside: '允许修改原文件吗？允许后，这个标签里的修改会自动保存到原文件。', saveConfirm: '允许修改', authorize: '授权修改', authorizeTitle: '授权后，这个标签里的修改会自动保存到原文件', authorized: '已授权修改', authorizedTitle: '修改会自动保存到原文件', readOnlyTitle: '当前会话是只读的，切换为可写模式后才能修改原文件', authorizeHint: '你已经修改了这个文件，但还没有授权修改原文件，修改不会保存。授权后会自动保存到原文件。', readOnlyHint: '当前会话是只读的，这里的修改不会保存到原文件。', later: '稍后', updateTo: '更新到 {version}', updating: '更新中…', modeEdit: '编辑模式', modeView: '阅读模式', modeSelected: '{mode} · 已选中', modeSwitch: '{mode} · 点击切换', modeBlocked: '还有修改没保存，暂不能切到阅读。', viewBlockedTitle: '有未保存修改，授权保存后才能切到阅读', updateTitle: '插件更新', updateNew: '有新版本', updateAvailable: '查看 v{version} 更新内容', updateCurrent: '当前版本', updateLatest: '新版本', updateNow: '更新', updateUnsaved: '仍有未保存修改，请先保存后更新。', updateKeeps: '更新后打开的文档会用新版本重新加载。', updateInstalled: '已更新到 {version}', updateInstalledTitle: '如未自动生效，请重启 DSH', updateFailed: '更新失败', updatingLabel: '正在更新插件', updateReadyLabel: '插件更新已准备就绪', updateProduct: 'OfficeSDK v{version}', updatePreparing: '正在更新', updatePreparingNote: '正在准备更新…', updateGotIt: '知道了', updateReadyRestart: '更新已准备就绪，保存文件后重启 DSH 生效。', updateReadyLoaded: '更新已准备就绪，新版本正在加载。', updateNotes: '更新内容', updateNotesFallback: '暂时无法读取这个版本的更新说明。', toolbar: '快速访问', customize: '自定义快速访问工具栏', module_save: '保存', module_saveAs: '另存为', module_print: '打印', module_layout: '功能区模式', module_mode: '编辑 / 查看模式', module_update: '插件更新', busyTitle: '请等当前保存完成', saveViewTitle: '阅读模式下没有要保存的修改', saveAsTitle: '另存为', saveAsName: '保存为', saveAsFormat: '文件格式', saveAsWhere: '位置', saveAsChoose: '选择…', saveAsOutside: '位置在工作区外，保存即允许写入此位置。', saveAsSave: '保存', copySuffix: ' - 副本', nameEmpty: '请输入文件名。', nameCharacters: '文件名不能包含 / \\ : * ? " < > |', nameDot: '文件名不能以 . 开头。', nameSame: '这是当前文件本身，请直接保存。', targetBusy: '该文件正被其他程序占用，请先在那个程序中关闭它，再重新保存。', replacePrompt: '「{name}」已存在，要替换吗？', replace: '替换', saveAsFailed: '未能另存：', saveAsAction: '另存为…', openUnsupported: '只能打开 Word、Excel、PowerPoint 文件。', workspace: '工作区', keptEditing: '保存时仍有新的修改，请再试一次。', saveAsKept: '副本已保存；原文件未写入，但未保存的修改仍留在编辑记录中：', savedLabel: '已保存', autosaveFailed: '未能自动保存', cancel: '取消', saveFailed: '未保存：', diskChanged: '磁盘上的文件在你未保存期间被修改过。', useDisk: '使用磁盘版本', keepEdits: '保留我的修改', overwritePrompt: '文件已被其他程序修改，用当前内容覆盖吗？', overwriteConfirm: '覆盖', engineDownloading: '首次使用，正在下载文档引擎 {received}/{total} MB…', engineFallback: 'npm 源连不上，已改用其他来源下载。', engineTesting: '（此平台测试中）', fallbackPreview: '编辑器不可用，已切换为只读预览。', fallbackUnsaved: '编辑器不可用，已切换为只读预览。未保存的修改仍保留在编辑记录中，预览显示的是磁盘版本。',
    op_setText: '文字', op_setFont: '字体', op_setAlignment: '对齐', op_setFill: '填充', op_setGeometry: '位置/大小', op_addTextBox: '新增文本框',
    op_deleteShape: '删除形状', op_addSlide: '新增页面', op_deleteSlide: '删除页面', op_moveSlide: '移动页面',
    proposalTitleDocument: 'AI 想修改这份文档', dangerDocument: '这次修改会删除段落，Word 的 AI 修改不能自动撤销，请确认后再应用。',
    op_insertParagraph: '新增段落', op_replaceText: '替换文字', op_formatParagraph: '格式', op_deleteParagraph: '删除段落', op_insertTable: '新增表格', op_setCell: '单元格', op_insertPageBreak: '分页',
    proposalTitleSpreadsheet: 'AI 想修改这份表格', dangerSpreadsheet: '这次修改会清空单元格或删除行列，表格的 AI 修改不能自动撤销，请确认后再应用。',
    op_setValues: '写入数值', op_setFormula: '公式', op_formatRange: '格式', op_clearRange: '清空', op_addSheet: '新建工作表', op_renameSheet: '重命名工作表', op_activateSheet: '切换工作表', op_insertRows: '插入行', op_deleteRows: '删除行', op_insertColumns: '插入列', op_deleteColumns: '删除列', op_setColumnWidth: '列宽', op_freezeRows: '冻结行', op_addChart: '新增图表' },
};

/** Body and header action share one controller per tab; AI commands find it by address. */
const controllers = new Map();
// A header that renders before its tab's controller exists (or after a new one replaces it) waits for this.
const controllerWatchers = new Set();
const setController = (tabId, controller) => { controller ? controllers.set(tabId, controller) : controllers.delete(tabId); for (const watcher of controllerWatchers) watcher(); };
const subscribeToTabEdits = notify => watchTabEdits(controllers, controllerWatchers, notify);
const updateHasUnsavedEdits = () => anyUnsaved(controllers);
const registry = new ControllerRegistry();
// Every format asks for an editor; the Host answers with a read-only view where it has none (Core DOCX/XLSX, no write access).
const EDIT_FORMATS = new Set(['docx', 'xlsx', 'pptx', ...Object.keys(AGENT_FORMATS)]);
/** The format a tab's address names, before any lease says it: the frame's sandbox is fixed from its first load. */
export const sandboxFormat = address => { try { return /\.([A-Za-z0-9]+)$/.exec(parseSource(address).path)?.[1]?.toLowerCase(); } catch { return undefined; } };
const initialMode = address => { try { return EDIT_FORMATS.has(/\.([A-Za-z0-9]+)$/.exec(parseSource(address).path)?.[1]?.toLowerCase()) ? 'edit' : 'view'; } catch { return 'view'; } };

/** Download from the parent document: the sandboxed frame cannot. */
function anchorDownload(document) {
  return (url, name) => { const a = document.createElement('a'); a.href = url; a.download = name ?? ''; a.rel = 'noopener'; document.body.appendChild(a); a.click(); a.remove(); };
}

/** Host React stays external to avoid a second renderer/hooks instance. */
export function install(ctx, React, environment = {}) {
  const { createElement: h, useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore } = React;
  const doc = environment.document ?? globalThis.document;
  const sidebarOf = () => environment.sidebarRight ?? ctx.get?.('sidebarRight');
  const openResource=(sidebar,...args)=>{
    const open=sidebar.openResource.bind(sidebar);
    return hostInteractions(environment.panelOwnsFileTabs ? {openPanelFile:open} : {openFileTab:open}).openFile(...args);
  };
  const toolViews = environment.toolViews ?? createToolViewStore();
  // One background release check for all open tabs, through any tab's session (owner check included).
  const updates = environment.updates ?? createUpdateWatch({ fetch: ({ refresh }) => {
    const controller = [...controllers.values()].find(candidate => candidate.lease) ?? [...controllers.values()][0];
    return controller ? controller.call('updateStatus', { refresh }) : Promise.resolve(undefined);
  } });
  // Shown/hidden toolbar modules, shared by every tab and suite.
  const prefs = environment.toolbarPrefs ?? createToolbarPrefs();
  // The input boxes by Session, for the selection rewrite's message (selection-bridge.mjs).
  const composers = environment.composers ?? createComposerRegistry();
  const { ChangeRail, FocusChat, FocusDecision } = createEditSurfaces(React);
  const documentUis = new Map();
  const tabEditors = new Map();
  ctx.effect(() => () => { for (const editor of tabEditors.values()) editor.dispose(); });
  const useController = tabId => useSyncExternalStore(
    listener => {
      controllerWatchers.add(listener);
      const off = controllers.get(tabId)?.subscribe(listener);
      return () => { controllerWatchers.delete(listener); off?.(); };
    },
    () => controllers.get(tabId)?.state,
  );

  function Document({ resourceAddress, content, useTabInfo, useResource, useSessionStatus, renderFactorySlot, t }) {
    const { tab, sidebar } = useTabInfo();
    const frameContainer = useRef(null);
    const [view, setView] = useState({ loading: true });
    const [frameFullscreen,setFrameFullscreen]=useState(false);
    useEffect(()=>{
      const changed=()=>setFrameFullscreen(Boolean(doc.fullscreenElement && doc.fullscreenElement===controllers.get(tab.id)?.frame));
      changed();
      doc.addEventListener('fullscreenchange',changed);
      return ()=>doc.removeEventListener('fullscreenchange',changed);
    },[resourceAddress,tab.id]);
    const focused=Boolean(sidebar?.fullscreen || frameFullscreen);
    const request = content.kind === 'renderer' ? content : undefined;
    const meta = useResource?.(resourceAddress);
    useLayoutEffect(() => {
      if (!request || !frameContainer.current) return;
      let editor = tabEditors.get(tab.id);
      if (editor && (editor.controller.address !== resourceAddress || editor.controller.signal !== tab.signal)) {
        editor.dispose();
        editor = undefined;
      }
      if (!editor) editor = startEditor(frameContainer.current);
      else editor.surface.attach(frameContainer.current);
      const { controller } = editor;
      setView(controller.state);
      void controller.applyReadingView();
      const unsubscribe = controller.subscribe(setView);
      return () => {
        unsubscribe();
        if (tabEditors.get(tab.id) !== editor) return;
        if (!tab.signal || tab.signal.aborted || !editor.surface.park()) editor.dispose();
        else void controller.saveOnLeave().catch(e=>controller.set({autosaveFailed:e.message}));
      };
    }, [resourceAddress, tab.id, tab.signal, Boolean(request)]);

    function startEditor(container) {
      const surface = createEditorFrame(container, { printable: ['docx', 'xlsx'].includes(sandboxFormat(resourceAddress)), title: t?.('title') || 'OfficeSDK' });
      const controller = new DocumentController({ rpc: ctx.connection.rpc, events: window, base: environment.base || doc.baseURI, address: resourceAddress,
        signal: tab.signal, update: state => surface.update(state), download: anchorDownload(doc), locale: t?.('lang') || undefined });
      const permissionKey = JSON.stringify([controller.source.sessionId, controller.source.path]);
      controller.setAiPermission(environment.initialPermission?.(resourceAddress) || 'always');
      environment.bindController?.(resourceAddress,controller,tab.signal);
      setController(tab.id, controller);
      controller.messages = { keptEditing: t?.('keptEditing'), readOnlyHint: t?.('readOnlyHint') };
      controller.frame = surface.frame;
      controller.setWebsiteLink = surface.setWebsiteLink;
      controller.onOpenWebsite = () => openOfficeWebsite(doc);
      // Selection rewrite: the page learns whether the conversation can take a message, and asks to send one.
      controller.onReady = () => {
        pushComposerState([controller], composers, controller.source.sessionId);
        controller.syncDocumentUi();
        if (controller.state.focusMode && controller.state.mode === 'view' && controller.state.backend === 'kit')
          void controller.agent('documentUi', {focusMode:true}).catch(()=>{});
        void controller.applyReadingView();
      };
      const documentUi = documentUis.get(permissionKey) ?? { draft: '', references: [], pending: [], candidates: [], changes: [], next: 1 };
      documentUis.set(permissionKey, documentUi);
      controller.documentUi = documentUi;
      controller.onSelectionRequest = message => handleSelectionRequest({ controller, message, registry: environment.selectionComposers?.(message,composers) ?? composers, lang: t?.('lang') === 'en' ? 'en' : 'zh' });
      const unregister = registry.add(resourceAddress, controller);
      const dispose = () => {
        tab.signal?.removeEventListener('abort', dispose);
        unregister();
        if (controllers.get(tab.id) === controller) setController(tab.id);
        tabEditors.delete(tab.id);
        controller.stop();
        surface.dispose();
      };
      const editor = { controller, surface, dispose };
      tabEditors.set(tab.id, editor);
      tab.signal?.addEventListener('abort', dispose, { once: true });
      void controller.open(request.revision, { mode: initialMode(resourceAddress), loaded: request.loaded, failed: request.failed });
      return editor;
    }
    useEffect(() => {
      const controller = controllers.get(tab.id);
      if (!controller || !request || controller.revision === undefined || request.revision === controller.revision) return;
      void controller.adopt(request.revision, meta?.value?.version, { loaded: request.loaded, failed: request.failed });
    }, [request?.revision]);
    useEffect(()=>{
      const controller=controllers.get(tab.id);
      if (!controller) return;
      const chat=composers.get(controller.source.sessionId)?.chat;
      const lastSeq=chat?.nodes?.reduce((last,node)=>Math.max(last,node.seq ?? -1),-1) ?? -1;
      controller.set({focusMode:focused,focusPeriod:focused?{since:Date.now(),lastSeq}:undefined});
      if (controller.state.ready) void controller.agent('documentUi',{focusMode:focused}).catch(()=>{});
    },[tab.id,resourceAddress,focused]);
    const pendingInteraction=useSessionStatus?.(statuses=>statuses?.get?.(controllers.get(tab.id)?.source.sessionId)?.pendingInteraction);
    const running = useSessionStatus?.(statuses => statuses?.get?.(controllers.get(tab.id)?.source.sessionId)?.running);
    useLayoutEffect(() => {
      const controller = controllers.get(tab.id);
      if (!controller || !view.ready || view.mode !== 'edit') return;
      // A parked editor can miss the answer. Refresh even an empty status when it reattaches.
      const confirmation = cursorConfirmation(pendingInteraction, controller.source.sessionId, view.proposal);
      void controller.agent('documentUi', { confirmation }).catch(() => {});
    }, [tab.id, resourceAddress, view.ready, view.mode, view.proposal, pendingInteraction]);
    const previousTurn = useRef();
    useEffect(() => {
      const controller = controllers.get(tab.id);
      const sessionId = controller?.source.sessionId;
      if(controller)controller.turnRunning=running;
      if (controller?.awaitingCreationEnd && controller.state.ready && previousTurn.current?.sessionId === sessionId &&
          previousTurn.current.running === true && !running && !pendingInteraction) {
        void controller.finishCreation().catch(() => {});
      } else if (controller?.readingView && !running && !pendingInteraction) void controller.applyReadingView();
      if (!pendingInteraction) previousTurn.current = { sessionId, running };
    }, [tab.id, running, pendingInteraction]);
    if (!request) return null;
    const controller = controllers.get(tab.id);
    // A session can still require an answer while its document is read-only or loading.
    const showFocusChat=controller && focused && view.focusPeriod &&
      ((view.ready && view.mode==='edit') || pendingInteraction || view.proposal || view.diverged);
    const loadingProgress = view.engine?.total ? (t?.('engineDownloading') || 'Downloading the document engine {received}/{total} MB').replace('{received}', String(Math.round(view.engine.received / 1048576))).replace('{total}', String(Math.round(view.engine.total / 1048576))) + (view.engine.testing ? t?.('engineTesting') || ' (this platform is in test)' : '') + (view.engine.fallback ? t?.('engineFallback') || ' The npm registry is unreachable; downloading from another source.' : '') : view.plannedSlides ? (t?.('preparingSlides') || 'Preparing {count} slides…').replace('{count}', view.plannedSlides) : undefined;
    const overlay = view.diverged
      ? h('div', { role: 'alert', style: showFocusChat ? {padding:12} : banner }, t?.('diverged'),
          h('button', { style: button, onClick: () => controller?.open(request.revision, { mode: 'edit', loaded: request.loaded, failed: request.failed }) }, t?.('discard')),
          h('button', { style: button, onClick: () => controller?.exportDownload() }, t?.('keepCopy')))
      : view.error ? h('div', { role: 'alert', style: cover }, ['officesdk/not-found','officesdk/unavailable'].includes(view.errorCode) ? t?.('missingFile') || view.error : view.errorCode === 'officesdk/timeout' ? t?.('renderTimeout') || view.error : view.error,
          (view.errorCode === 'officesdk/not-found' || view.errorCode === 'officesdk/target-busy' || failureKind({ code: view.errorCode }).kind === 'retry') ? h('button', { style: button, onClick: () => request.reload?.() }, t?.('retry')) : null)
      : view.loading ? h('div', { className:'office-editor-loading', role:'status', 'aria-label':t?.('loading') || 'Loading document…' },
          loadingProgress && h('span', {className:'office-loading-progress'}, loadingProgress))
      : null;
    const proposal = view.proposal ? h(Proposal, { proposal: view.proposal, inline:!!showFocusChat, t, decide: approved => controller?.decide(approved), alwaysApply: () => controller?.setAiPermission('always') }) : null;
    return h('div', { style: { position: 'relative', width: '100%', height: '100%', minHeight: 0, overflow: 'hidden', display: 'flex' }, 'data-shimo-document': true },
      h('div', { className:'office-editor-pane' }, h('div', {ref:frameContainer,style:{width:'100%',height:'100%'}}),
      // The last save before switching files: the editor takes no input until it is done.
      view.locked ? h('div', { 'data-shimo-lock': true, style: { position: 'absolute', inset: 0, cursor: 'progress' } }) : null,
      showFocusChat && view.diverged ? h(FocusDecision,{controller},overlay) : overlay, !showFocusChat && proposal,
      showFocusChat && h(FocusChat,{key:resourceAddress,controller,period:view.focusPeriod,frameFullscreen,registry:composers,openDeck:path=>deckOpener(sidebarOf,hostPlatform).openDeck(controller.source.sessionId,path),renderFactorySlot,pendingInteraction,proposal,bottom:view.dockBottom,en:t?.('lang')==='en'})),
      view.ready && view.mode==='edit' && hostInteractions({editorChanges:props=>h(ChangeRail,props)}).showChanges({key:resourceAddress,controller,revealed:view.revealedChange,anchors:view.changeAnchors,records:view.changes ?? controller?.documentUi?.changes,en:t?.('lang')==='en'}));
  }

  /** The AI's change, shown in the tab it applies to: where, what was there, what will be. */
  function Proposal({ proposal, inline, t, decide, alwaysApply }) {
    const apply = useRef(null);
    useEffect(() => { if (!proposal.danger) apply.current?.focus(); }, [proposal]);
    const title = t?.(proposal.kind === 'document' ? 'proposalTitleDocument' : proposal.kind === 'spreadsheet' ? 'proposalTitleSpreadsheet' : 'proposalTitle');
    return h('div', { role: 'dialog', 'aria-modal': false, 'aria-label': title, 'data-shimo-proposal': true, style: inline ? {...card,position:'static',width:'auto',boxShadow:'none'} : card },
      h('div', { style: { fontWeight: 600 } }, title),
      proposal.summary ? h('div', { style: { color: 'var(--dsw-alias-label-secondary,#555)' } }, proposal.summary) : null,
      proposal.danger ? h('div', { role: 'alert', style: { color: '#c02d2e' } }, t?.(proposal.kind === 'document' ? 'dangerDocument' : proposal.kind === 'spreadsheet' ? 'dangerSpreadsheet' : 'danger')) : null,
      h('div', { style: { maxHeight: 220, overflow: 'auto', display: 'grid', gap: 4 } }, proposal.rows.map((row, index) => h('div', { key: index, style: rowStyle },
        h('span', { style: { color: 'var(--dsw-alias-label-secondary,#666)' } }, `${t?.(`op_${row.op}`) ?? row.op}${row.where ? ` · ${row.where}` : ''}`),
        row.before !== undefined ? h('del', { style: { color: '#b42318', whiteSpace: 'pre-wrap' } }, row.before) : null,
        row.after !== undefined ? h('ins', { style: { color: '#067647', textDecoration: 'none', whiteSpace: 'pre-wrap' } }, row.after) : null))),
      h('div', { style: { display: 'flex', gap: 8, justifyContent: 'flex-end' } },
        h('button', { style: button, onClick: () => decide(false) }, t?.('decline')),
        h('button', { ref: apply, style: proposal.danger ? { ...button, borderColor: '#c02d2e', color: '#c02d2e' } : { ...button, background: '#17181a', borderColor: '#17181a', color: '#fff' }, onClick: () => decide(true) }, t?.('apply')),
        h('button', { style: button, onClick: alwaysApply }, t?.('lang') === 'en' ? 'Always apply' : '始终应用')));
  }

  /**
   * The header row: a status area (authorization, save notices, downloads) and the P toolbar — modules in the design
   * package's fixed order, then the three-dot menu that shows or hides them. Colors come from the stylesheet and follow
   * DSH's theme without re-rendering.
   */
  function Action({ useTabInfo, t }) {
    const { tab } = useTabInfo();
    const state = useController(tab.id);
    const [busy, setBusy] = useState(false);
    const [drafts, setDrafts] = useState();
    const [hintClosed, setHintClosed] = useState(false);
    const update = useSyncExternalStore(updates.subscribe, updates.snapshot);
    // One user-opened popover per header: 'more' or 'update'. Dialogs the tab raises itself may sit beside it.
    const [open, setOpen] = useState(null);
    const [stop, setStop] = useState('undo');
    const hidden = useSyncExternalStore(prefs.subscribe, prefs.hidden);
    const root = useRef(null);
    const bar = useRef(null);
    const triggers = { copy: useRef(null), more: useRef(null), update: useRef(null) };
    // A toolbar button that had focus and disappears (its module hidden, the update installed) hands focus to the
    // three-dot button. Read from the DOM at render time, not focus events, which an unfocused window does not fire.
    const focusedBefore = useRef(null);
    focusedBefore.current = bar.current?.contains(doc?.activeElement) ? doc.activeElement : null;
    const controller = controllers.get(tab.id);
    useLayoutEffect(() => {
      const was = focusedBefore.current;
      const active = doc?.activeElement;
      if (was && !was.isConnected && (!active || active === doc.body)) triggers.more.current?.focus();
    });
    // A newer release on the install branch; DSH's HMR loads it right after the install (else on restart). Checked when a
    // tab's controller appears and every ten minutes while tabs are open; it never opens the popover or takes focus.
    useEffect(() => { if (controller) void updates.check(); }, [controller]);
    // A press in the editor page closes the update bubble and the toolbar's menus, as an outside click does (V3.0 P区).
    useEffect(() => controller?.onPress?.(() => setOpen(current => (['update', 'more', 'new'].includes(current) ? null : current))), [controller]);
    if (!controller || !state?.capabilities) return null;
    const close = restore => { const trigger = triggers[open === 'saveAs' ? 'more' : open]?.current; setOpen(null); if (restore) trigger?.focus(); };
    // An update reloads every open tab: it waits until none has edits still to write (checked again on the click).
    // The bubble stays open through the install and shows its progress; closing it (outside click, Esc) does not cancel it.
    const installUpdate = async version => {
      try{await Promise.all([...controllers.values()].map(c=>c.saveOnLeave()));}catch(e){controller.set({notice:e.message});return;}
      if (anyUnsaved(controllers)) return setOpen('update');
      await updates.install(version, () => controller.call('updatePlugin', { version }),
        error => error?.code === 'officesdk/unsaved-changes' ? t?.('updateUnsaved') : error.message);
    };
    const entry = updateEntry(update);
    const pBusy = toolbarBusy(busy, state);
    const edits = editButtons(state, busy);
    const modes = modeButtons(state, pBusy);
    const suite = { docx: 'document', xlsx: 'sheet', pptx: 'presentation' }[state.format];
    const { toolbar: keys, menu: menuKeys } = fileActionOrder(suite);
    const showUpdate = entry !== 'hidden';
    if (showUpdate) keys.splice(keys.indexOf('website'),0,'update');
    if (open === 'update' && !showUpdate) setOpen(null);
    if (open === 'saveAs' && !edits.saveAs) setOpen(null);
    const focusStop = keys.includes(stop) ? stop : keys[0];
    const stopProps = key => ({ 'data-key': key, 'data-office-command': key, tabIndex: key === focusStop ? 0 : -1, onFocus: () => setStop(key) });
    const onBarKey = event => {
      const index = keys.indexOf(event.target?.getAttribute?.('data-key'));
      const next = index < 0 ? undefined : rovingKey(event.key, index, keys.length);
      if (next === undefined) return;
      event.preventDefault();
      bar.current?.querySelector(`[data-key="${keys[next]}"]`)?.focus();
    };
    const run = async operation => { setBusy(true); try { await operation(); } catch (error) { if (failureKind(error).kind === 'conflict') setDrafts(await controller.listDrafts().catch(() => [])); } finally { setBusy(false); } };
    const caps = state.capabilities;
    // Outside the workspace the Host refuses until the user agrees here; the same click then writes.
    const save = async (approved, overwrite = false) => {
      setBusy(true);
      try { await controller.save({ approved, overwrite }); controller.set({ notice: undefined, saveOutside: undefined, overwritePrompt: undefined }); }
      catch (error) {
        if (error?.code === 'officesdk/sandbox-denied' && error.details?.outside && !approved) controller.set({ saveOutside: true });
        // Kit refuses to replace a file that changed on disk until the user agrees here.
        else if (error?.code === 'officesdk/source-changed' && error.details?.overwrite && !overwrite) controller.set({ overwritePrompt: { approved } });
        else controller.set({ saveOutside: undefined, overwritePrompt: undefined, notice: `${t?.('saveFailed') ?? ''}${error.message}` });
      } finally { setBusy(false); }
    };
    // Kit editing autosaves: the tab asks only whether the original file may be edited.
    const authorize = async () => {
      setBusy(true);
      try { await controller.authorize(); controller.set({ notice: undefined }); }
      catch (error) {
        if (error?.code === 'officesdk/source-changed' && error.details?.overwrite) controller.set({ overwritePrompt: { approved: true } });
        else controller.set({ notice: `${t?.('saveFailed') ?? ''}${error.message}` });
      } finally { setBusy(false); }
    };
    // Dialogs the tab raises by itself: beside the toolbar, without taking focus from the editor.
    const dockDecisions=Boolean(state.focusMode && state.ready && state.mode==='edit');
    const prompt = (text,onCancel,actions,alert=false) => {
      const content=[h('span',{role:alert?'alert':undefined,'aria-live':'polite'},text),h('div',{className:'sbp-actions'},...actions)];
      if (dockDecisions) return h(FocusDecision,{controller},h('div',{className:'office-chat-confirm',role:'alertdialog','aria-label':text,
        onKeyDown:e=>{if(cancelKey(e)){e.stopPropagation();onCancel();}}},...content));
      return h(Popover,{kind:'self',anchor:root,root,className:'sbp-dialog',role:'alertdialog',label:text,onCancel},...content);
    };
    const choice = (label, onClick, primary = false, disabled = false) => h('button', { type: 'button', className: primary ? 'sbp-btn sbp-primary' : 'sbp-btn', disabled, onClick }, label);
    const confirm = (text, onCancel, onConfirm, label, cancelLabel = t?.('cancel')) => prompt(text, onCancel, [choice(cancelLabel, onCancel), choice(label, onConfirm, true, busy)]);
    const editing = state.mode === 'edit';
    const kit = state.backend === 'kit';
    // The toolbar's Save and Cmd/Ctrl+S. A Kit tab not yet allowed to write asks first: allowing also starts autosave.
    // Resolves true once the edits are on disk; a prompt it raises (authorize, outside, overwrite) or a failure is false.
    const saveFromToolbar = async (consent = false) => {
      const now = controller.state;
      if (now.backend === 'kit' && !now.authorized) {
        if (now.access === 'denied') controller.set({ saveState: 'failed', saveFailed: t?.('readOnlyHint'), saveFailedSeen: undefined });
        else controller.set({ authorizePrompt: true });
        return false;
      }
      const approved = consent || (now.backend === 'kit' && controller.autosaveApproved === true);
      try {
        await controller.saveNow({ approved });
        controller.set({ notice: undefined, saveOutside: undefined, overwritePrompt: undefined });
        return true;
      } catch (error) {
        if (error?.code === 'officesdk/sandbox-denied' && error.details?.outside) controller.set({ saveOutside: true, saveState: undefined });
        // Kit refuses to replace a file that changed on disk until the user agrees here.
        else if (error?.code === 'officesdk/source-changed' && error.details?.overwrite) controller.set({ overwritePrompt: { approved }, saveState: undefined });
        return false;
      }
    };
    // Save As opens the saved copy in this tab after resolving the original draft.
    const sessionId = controller.source.sessionId;
    const replaceWith = address => {
      const sidebar = sidebarOf();
      if (!sidebar?.openResource) throw new Error(t?.('openUnsupported'));
      return openResource(sidebar,address, { replaceTab: tab.id });
    };
    const afterSaveAs = async path => {
      const copy = await controller.probe(path).catch(() => ({ path }));
      // From here the original is left as it is on disk: autosave stays held (the panel does not resume it) and the
      // tab's release does not autosave. Kit's record of the edits is reset from disk; if Kit refuses, the edits stay
      // only in that record (the original file is still not written) and the tab says so.
      controller.pauseAutosave(true);
      controller.abandoning = true;
      if (controller.lease && controller.state.backend === 'kit' && (controller.state.dirty || controller.state.unstaged)) {
        try { await controller.call('resolveDiskChange', { id: controller.lease.id, useDisk: true }); }
        catch (error) { controller.set({ notice: `${t?.('saveAsKept') ?? ''}${error.message}` }); }
      }
      setOpen(null);
      controller.set({ saveState: undefined, saveFailed: undefined, saveFailedSeen: undefined });
      try { await replaceWith(fileAddress(sessionId, copy.path, controller.platform)); }
      catch (error) {
        // The tab stays on the original after all: its edits are the user's again.
        controller.abandoning = false;
        controller.pauseAutosave(false);
        controller.set({ notice: `${t?.('openFailed') ?? ''}${error.message}` });
      }
    };
    // Cmd/Ctrl+S in the editor: not while a switch, reload or other save is under way.
    controller.onSaveRequest = () => {
      const now = controller.state;
      if (controller.switching || toolbarBusy(false, now)) return;
      if ((now.dirty || now.unstaged) && (now.backend !== 'kit' || now.authorized)) void saveFromToolbar();
    };
    const print = () => controller.print().catch(error => controller.set({ notice: error.message }));
    const status = (className, text, title, id) => h('span', { role: 'status', id, className: `sbp-text ${className}`, title: title ?? text }, text);
    const failedId = `sbp-save-failed-${tab.id}`;
    const reasonTitle = reason => reason === 'busy' ? t?.('busyTitle') : reason === 'view' ? t?.('saveViewTitle') : reason === 'readOnly' ? t?.('readOnlyTitle') : undefined;
    const tool = (key, label, { disabled, reason, onClick, look, describedBy } = {}, ...content) => h('button', { type: 'button', key, className: 'sbp-icon', ...stopProps(key),
      'aria-label': label, title: reasonTitle(reason) ?? label, 'aria-disabled': disabled || undefined, 'aria-busy': look === 'saving' || undefined, 'data-look': look, 'aria-describedby': describedBy,
      onClick: () => { if (!disabled) onClick(); } }, ...content);
    const saveLook = edits.save?.look;
    const saveButton = () => tool('save', t?.('module_save'),
      { disabled: true, ...edits.save, onClick: () => saveFromToolbar(), describedBy: saveLook === 'failed' ? failedId : undefined },
      saveLook === 'saving' ? h('span', { className: 'sbp-spin', 'aria-hidden': true }) : glyph(fileActionPaths.save),
      saveLook === 'dirty' || saveLook === 'failed' ? h('span', { className: 'sbp-dot', 'data-error': saveLook === 'failed' || undefined, 'aria-hidden': true }) : null);
    const report = operation => operation.catch(error => controller.set({ notice: error.message }));
    const native = action => report(controller.call('fileMenuAction', { id: controller.lease.id, action }));
    const placementAction=placement(sidebarOf(),sessionId,tab.id);
    const en=t?.('lang')==='en';
    if (placementAction) menuKeys.splice(menuKeys.indexOf('feedback'), 0, 'float');
    const menuActions = {
      float:{label:placementAction?.kind==='dock'?(en?'Dock document':'放回侧栏'):(en?'Float document':'在浮窗中显示'),
        run:()=>moveDocument(sidebarOf(),sessionId,tab.id,placementAction,root.current)},
      ...Object.fromEntries([['docx','createWord'],['xlsx','createExcel'],['pptx','createPpt']].map(([format,label])=>[format,{
        label:t?.(label),disabled:!kit || !state.ready,run:()=>report((async()=>{
          const sidebar=sidebarOf();
          if (!sidebar?.openResource) throw Error(t?.('openUnsupported'));
          const result=await controller.call('fileMenuAction',{id:controller.lease.id,action:format});
          await openResource(sidebar,fileAddress(sessionId,result.path,controller.platform));
        })())
      }])),
      version:{label:(t?.('lang')==='en'?'Version ':'版本 ')+(update?.current ?? manifest.version),disabled:true},
      copy: { label: t?.('module_saveAs'), disabled: !edits.saveAs || edits.saveAs.disabled, run: () => setOpen('saveAs') },
      print: { label: t?.('module_print'), disabled: !edits.print || edits.print.disabled, run: print },
      reveal: { label: t?.('reveal'), disabled: !kit, run: () => native('reveal') },
      feedback: { label: t?.('feedback'), run: () => controller.call('fileMenuAction',{id:controller.lease.id,action:'copyFeedbackEmail'}) },
    };
    const updateLabel = entry === 'updating' ? t?.('updatingLabel') : entry === 'ready' ? t?.('updateReadyLabel') : t?.('updateAvailable')?.replace('{version}', update?.latest);
    // A busy tab holds back a new install; an install in progress or done can always be looked at.
    const updateBlocked = pBusy && entry === 'available';
    // One row: the status area shrinks and ellipsizes; the toolbar never wraps or squeezes.
    return h('div', { ref: root, className: 'sbp', 'data-shimo-actions': true },
      h('div', { className: 'sbp-status' },


        kit && editing && !state.authorized ? h('button', {type:'button',className:state.access==='denied'?'sbp-btn':'sbp-btn sbp-primary',disabled:busy||state.access==='denied',
          title:t?.(state.access==='denied'?'readOnlyTitle':'authorizeTitle'),onClick:authorize},t?.('authorize')) : null,
        state.connectionLost ? status('sbp-warn',t?.('lang')==='en'?'Connection lost. Retrying…':'连接中断，正在重连…') : null,
        kit && editing && state.autosaveFailed ? status('sbp-error', t?.('autosaveFailed'), state.autosaveFailed) : null,
        kit && editing && state.dirty && state.unstaged ? status('sbp-error', t?.('unstagedBadge'), state.unstaged) : null,
        !kit && editing && state.dirty ? status(state.unstaged ? 'sbp-error' : 'sbp-warn', t?.(state.unstaged ? 'unstagedBadge' : state.saveNeedsApproval ? 'unsavedApprovalBadge' : 'unsavedBadge'), state.unstaged) : null,
        state.saveState === 'failed' ? status('sbp-error', `${t?.('saveFailed') ?? ''}${state.saveFailed ?? ''}`, undefined, failedId) : null,
        state.notice ? status('sbp-error', state.notice) : null,
        state.fallback ? status('sbp-warn', t?.(state.fallback === 'unsaved' ? 'fallbackUnsaved' : 'fallbackPreview')) : null,
        modes?.edit && state.modeBlocked && state.dirty ? status('sbp-warn', t?.('modeBlocked')) : null,
        entry === 'ready' ? status('sbp-ok', t?.('updateInstalled')?.replace('{version}', update.installed), t?.('updateInstalledTitle')) : null,
        entry === 'available' && update.failed ? status('sbp-error', t?.('updateFailed'), update.failed) : null,
        // Save As replaces downloading a copy; Core tabs (no Save As) keep the download.
        caps.export && !edits.saveAs ? h('button', { type: 'button', className: 'sbp-btn', disabled: busy, onClick: () => run(() => controller.exportDownload()) }, t?.('export')) : null,
        // Kit keeps unsaved edits in its own record; drafts belong to the Core documents.
        kit ? null : h('button', { type: 'button', className: 'sbp-btn', onClick: async () => setDrafts(drafts ? undefined : await controller.listDrafts().catch(() => [])) }, t?.('drafts'))),
      h('div', { className: 'sbp-sep', 'aria-hidden': true }),
      h('div', { ref: bar, role: 'toolbar', 'aria-label': t?.('toolbar'), className: 'sbp-bar', onKeyDown: onBarKey },
        h('button', { type: 'button', ref: triggers.more, className: 'sbp-icon', 'data-more': true, ...stopProps('more'), 'aria-haspopup': 'menu', 'aria-expanded': open === 'more',
          'aria-label': t?.('fileMore'), title: t?.('fileMore'),
          onClick: () => setOpen(open === 'more' ? null : 'more'),
          onKeyDown: event => { if (event.key === 'ArrowDown') { event.preventDefault(); setOpen('more'); } } },
          glyph(fileActionPaths.more)),
        tool('reveal',menuActions.reveal.label,{disabled:menuActions.reveal.disabled,onClick:menuActions.reveal.run},glyph(fileActionPaths.reveal)),
        saveButton(),
        keys.includes('print') ? tool('print', t?.('module_print'), { disabled: true, ...edits.print, onClick: print }, glyph(fileActionPaths.print)) : null,
        h('button',{type:'button',ref:triggers.copy,className:'sbp-icon',...stopProps('copy'),title:menuActions.copy.label,'aria-label':menuActions.copy.label,'aria-disabled':menuActions.copy.disabled||undefined,onClick:()=>{if(!menuActions.copy.disabled)setOpen('copyQuick')}},glyph(fileActionPaths.copy)),
        keys.includes('slideshow') ? tool('slideshow', t?.('playSlides'), { disabled: true, ...edits.slideshow,
          onClick: () => report(controller.agent('slideshow')) }, glyph(fileActionPaths.slideshow)) : null,
        showUpdate ? h('button', { type: 'button', ref: triggers.update, className: 'sbp-icon', ...stopProps('update'), 'aria-haspopup': 'dialog', 'aria-expanded': open === 'update',
          'aria-label': updateLabel, title: updateBlocked ? t?.('busyTitle') : updateLabel, 'aria-disabled': updateBlocked || undefined, 'data-update': entry,
          // Opening the bubble on a new release asks again, so the version it shows is current. A second click closes it.
          onClick: async () => { if (updateBlocked) return;try{await Promise.all([...controllers.values()].map(c=>c.saveOnLeave()))}catch(e){controller.set({notice:e.message});return;} if (open !== 'update' && entry === 'available') void updates.check(true); setOpen(open === 'update' ? null : 'update'); } },
          entry === 'updating' ? h('span', { className: 'sbp-spin', 'aria-hidden': true }) : glyph(fileActionPaths.update),
          entry === 'available' || entry === 'ready' ? h('span', { className: 'sbp-badge', 'aria-hidden': true }, '!') : null) : null,
        !state.connectionLost && !state.fallback && !state.autosaveFailed && !state.diskChanged && state.saveState!=='failed' && state.ready && editing && h('span',{role:'status','data-office-save-state':state.dirty?'dirty':state.lastSaveKind??'manual'}, t?.(state.dirty||state.unstaged?'unsavedBadge':state.lastSaveKind==='auto'?'autoSavedBadge':'savedBadge')),
        h('a', { ref: controller.setWebsiteLink, className: 'sbp-website', href: officeWebsite, target: '_blank', rel: 'noopener noreferrer', ...stopProps('website'),
          title: t?.('website'), 'aria-label': t?.('website') }, h('img', { src: officeIcon, alt: '', width: 16, height: 16 }), h('span', null, 'OfficeSDK')),
      ),
      open === 'more' ? h(ToolbarMenu, { english:t?.('lang')==='en', label:t?.('fileMore'), anchor:triggers.more, root, close,
        entries:menuKeys.map(key=>({ ...menuActions[key],icon:key,
          symbol:key==='float'?'M14 5H4v15h15V10M12 12l8-8M14 4h6v6':undefined })) }) : null,
      ['saveAs','copyQuick'].includes(open) ? h(SaveAsPanel, {t,controller,anchor:open==='copyQuick'?triggers.copy:triggers.more,root,close,done:afterSaveAs}) : null,
      open === 'update' && showUpdate ? h(UpdatePanel, { update, entry, t, anchor: triggers.update, root, close, install: installUpdate }) : null,
      // Hand editing before authorization (not an editor's own load-time change): say once that nothing is saved yet.
      kit && editing && !state.authorized && state.dirty && state.handEdited && !hintClosed
        ? prompt(t?.(state.access === 'denied' ? 'readOnlyHint' : 'authorizeHint'), () => setHintClosed(true),
          [choice(t?.('later'), () => setHintClosed(true)), state.access === 'denied' ? null : choice(t?.('authorize'), authorize, true, busy)]) : null,
      state.authorizePrompt ? confirm(t?.('saveOutside'), () => controller.set({ authorizePrompt: undefined }),
        async () => { controller.set({ authorizePrompt: undefined }); await authorize(); }, t?.('saveConfirm')) : null,
      state.saveState === 'failed' && !state.saveFailedSeen
        ? prompt(`${t?.('saveFailed') ?? ''}${state.saveFailed ?? ''}`, () => controller.set({ saveFailedSeen: true }),
          [choice(t?.('cancel'), () => controller.set({ saveFailedSeen: true })),
            edits.saveAs && !edits.saveAs.disabled ? choice(t?.('saveAsAction'), () => { controller.set({ saveFailedSeen: true }); setOpen('saveAs'); }) : null,
            state.access === 'denied' ? null : choice(t?.('retry'), () => saveFromToolbar(), true, pBusy)], true) : null,
      state.saveOutside ? confirm(t?.('saveOutside'), () => controller.set({ saveOutside: undefined }),
        async () => { controller.set({ saveOutside: undefined }); await saveFromToolbar(true); }, t?.('saveConfirm')) : null,
      state.overwritePrompt ? confirm(t?.('overwritePrompt'), () => controller.set({ overwritePrompt: undefined }),
        async () => { await save(state.overwritePrompt.approved, true); }, t?.('overwriteConfirm')) : null,
      state.diskChanged ? confirm(t?.('diskChanged'), () => run(() => controller.resolveDiskChange(false)), () => run(() => controller.resolveDiskChange(true)), t?.('useDisk'), t?.('keepEdits')) : null,
      drafts ? h('div', { role: 'menu', className: 'sbp-light', style: menu }, drafts.length ? drafts.map(draft => h('div', { key: draft.id, style: { display: 'flex', gap: 6, alignItems: 'center' } },
        h('span', { style: { flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' } }, `${draft.name} · ${new Date(draft.createdAt).toLocaleString()}`),
        h('button', { type: 'button', className: 'sbp-btn', onClick: () => controller.downloadDraft(draft.id) }, t?.('export')),
        h('button', { type: 'button', className: 'sbp-btn', onClick: async () => { await controller.discardDraft(draft.id); setDrafts(await controller.listDrafts()); } }, '×'))) : t?.('noDrafts')) : null);
  }

  /**
   * A white popover under its anchor (MENU-01), placed again whenever the window or the header changes size.
   * A user-opened one takes focus, closes on a click outside, a click into the editor frame (window blur) or focus
   * leaving the P area, and gives focus back to its trigger on Esc/⌘.. One the tab raises itself leaves focus where it
   * is; Tab reaches the dialog itself first, where Return runs its main action. Once focus is inside, Tab cycles and
   * Esc/⌘. cancels; however it closes, focus that was inside goes back to where it came from in the header.
   */
  function Popover({ kind, anchor, root, className, role, label, onClose, onCancel, onKey, initial, trap = true, holding, children }) {
    const box = useRef(null);
    const previous = useRef(null);
    const inside = useRef(false);
    const win = doc.defaultView ?? globalThis;
    useLayoutEffect(() => {
      const element = box.current;
      const trigger = anchor.current;
      if (!element || !trigger) return undefined;
      const apply = place => Object.assign(element.style, { left: `${place.left}px`, top: `${place.top}px`, maxWidth: `${place.maxWidth}px`, maxHeight: `${place.maxHeight}px` });
      const measure = () => {
        if (!anchor.current) return;
        Object.assign(element.style, { maxWidth: '', maxHeight: '' });
        const viewport = { width: doc.documentElement.clientWidth, height: doc.documentElement.clientHeight };
        const size = element.getBoundingClientRect();
        const triggerBox = anchor.current.getBoundingClientRect();
        const align = role === 'menu' || className.includes('sbp-update') ? 'start' : 'end';
        const width = size.width;
        const layout = { align, trigger: triggerBox, width, height: size.height, viewport };
        const place = placeMenu(layout);
        apply(place);
        const landed = element.getBoundingClientRect();
        if (Math.abs(landed.left - place.left) > 0.5 || Math.abs(landed.top - place.top) > 0.5)
          apply({ ...placeMenu({ ...layout, target: place, measured: landed }), maxWidth: place.maxWidth });
      };
      measure();
      if (kind === 'user') (initial?.(element) ?? element.querySelector('button:not(:disabled),[tabindex]'))?.focus();
      // Status changes and sidebar drags move the header without resizing the window.
      const observer = typeof ResizeObserver === 'function' && root.current ? new ResizeObserver(measure) : undefined;
      observer?.observe(root.current);
      win.addEventListener('resize', measure);
      return () => { observer?.disconnect(); win.removeEventListener('resize', measure); };
    }, []);
    useEffect(() => {
      const returnFocus = () => {
        const back = previous.current;
        if (inside.current && (!doc.activeElement || doc.activeElement === doc.body) && back && root.current?.contains(back)) back.focus();
      };
      if (kind !== 'user') return returnFocus;
      // A native picker the popover opened blurs the window: the popover stays for its answer.
      const outside = event => { if (!holding?.current && !box.current?.contains(event.target) && !anchor.current?.contains(event.target)) onClose(false); };
      const away = () => { if (!holding?.current) onClose(false); };
      doc.addEventListener('pointerdown', outside, true);
      win.addEventListener('blur', away);
      return () => { doc.removeEventListener('pointerdown', outside, true); win.removeEventListener('blur', away); };
    }, []);
    const onKeyDown = event => {
      if (onKey?.(event)) return;
      if (cancelKey(event)) {
        event.preventDefault();
        event.stopPropagation();
        if (kind === 'user') return onClose(true);
        return onCancel?.();
      }
      if (event.key === 'Enter' && event.target === box.current) {
        event.preventDefault();
        box.current.querySelector('.sbp-primary:not(:disabled)')?.click();
        return;
      }
      if (event.key !== 'Tab' || !trap || !inside.current) return;
      const items = [...box.current.querySelectorAll('button:not(:disabled),a[href],input,select,textarea')];
      if (!items.length) return;
      const at = items.indexOf(doc.activeElement);
      const next = event.shiftKey ? (at <= 0 ? items.length - 1 : at - 1) : (at === items.length - 1 ? 0 : at + 1);
      event.preventDefault();
      items[next].focus();
    };
    const onFocus = event => {
      if (!box.current?.contains(event.relatedTarget)) previous.current = event.relatedTarget;
      inside.current = true;
    };
    const onBlur = event => {
      if (box.current?.contains(event.relatedTarget)) return;
      inside.current = false;
      // Focus moved somewhere else on the page, outside the P area: a user-opened popover closes without taking it back.
      if (kind === 'user' && !holding?.current && event.relatedTarget && !root.current?.contains(event.relatedTarget)) onClose(false);
    };
    return h('div', { ref: box, role, 'aria-label': label, 'aria-modal': false, tabIndex: kind === 'self' ? 0 : -1,
      className: `sbp-pop ${className}`, onKeyDown, onFocus, onBlur }, children);
  }

  /** The three-dot menu: commands for the active file; choosing one closes the menu. */
  function ToolbarMenu({ english, label, anchor, root, entries, close }) {
    const items = useRef([]);
    const feedback = useRef();
    const feedbackIndex=entries.findIndex(entry=>entry.icon==='feedback');
    useLayoutEffect(()=>{
      const trigger=items.current[feedbackIndex];
      if(!trigger)return;
      const address=createFeedbackAddress(trigger,()=>english,entries[feedbackIndex].run);
      feedback.current=address;
      return ()=>address.close();
    },[english,feedbackIndex]);
    const choose=entry=>{
      if(entry.disabled)return;
      if(entry.icon==='feedback'){feedback.current?.toggle();return}
      close(true);entry.run();
    };
    const onKey = event => {
      const index = items.current.indexOf(doc.activeElement);
      if(event.key==='ArrowRight' && index===feedbackIndex){
        event.preventDefault();
        if(items.current[index].getAttribute('aria-expanded')!=='true')feedback.current?.toggle();
        return true;
      }
      const step = menuKey(event.key, Math.max(index, 0), entries.length);
      if (!step) return false;
      if (step.close === 'leave') { close(false); return true; }
      event.preventDefault();
      event.stopPropagation();
      if (step.toggle) { if (index >= 0) choose(entries[index]); return true; }
      if (step.close) { close(true); return true; }
      items.current[step.index]?.focus();
      return true;
    };
    return h(Popover, { kind: 'user', anchor, root, className: 'sbp-menu office-file-menu', role: 'menu', label, onClose: close, onKey, trap: false, initial: element => element.querySelector('[role=menuitem]') },
      entries.flatMap((entry, index) => [['copy','feedback'].includes(entry.icon) ? h('div',{key:'separator-'+entry.icon,role:'separator'}) : null, h('button', { key: entry.label, type: 'button', role: 'menuitem', 'aria-disabled': entry.disabled || undefined, tabIndex: -1, className: 'sbp-item',
        'data-office-version':entry.icon==='version'?'':undefined,
        ref: element => { items.current[index] = element; }, onClick: () => choose(entry) }, h('span',{'data-file-menu-icon':entry.icon,'aria-hidden':true},entry.symbol?glyph(entry.symbol):null), h('span',{className:'office-menu-label'},entry.label))]));

  }

  /**
   * Save As (docs/01 §5): name with its extension apart (only the name is selected), the current format only, and the
   * place — the file's folder, or one chosen with the desktop's folder picker. Autosave waits while it is open.
   * An existing name asks Cancel / Replace in place; a place outside the workspace says that saving allows writing.
   */
  function SaveAsPanel({ t, controller, anchor, root, close, done }) {
    const finished = useRef(false);
    const source = controller.source.path;
    // Paths in the Host's spelling: the picker and the tab's own path may be Windows paths there.
    const { platform } = controller;
    const fileName = baseName(source, platform);
    const ext = fileName.slice(fileName.lastIndexOf('.'));
    const suggested = copyName(fileName, t?.('copySuffix'));
    const [stem, setStem] = useState(suggested.slice(0, suggested.length - ext.length));
    const [folder, setFolder] = useState(parentOf(source, platform));
    const [where, setWhere] = useState();
    const [problem, setProblem] = useState();
    const [replace, setReplace] = useState(false);
    const [working, setWorking] = useState(false);
    const input = useRef(null);
    const chooseButton = useRef(null);
    const holding = useRef(false);
    const picker = (() => { try { const bridge = globalThis.__DSH_DIRECTORY_PICKER__; return typeof bridge?.pick === 'function' ? bridge : undefined; } catch { return undefined; } })();
    useEffect(() => {
      controller.pauseAutosave(true);
      return () => {
        if (finished.current) return;
        controller.pauseAutosave(false);
      };
    }, []);
    useEffect(() => {
      let live = true;
      controller.probe(folder || '.', 'folder').then(result => { if (live) setWhere(result); }, () => { if (live) setWhere(undefined); });
      return () => { live = false; };
    }, [folder]);
    const choose = async () => {
      holding.current = true;
      try { const chosen = await picker.pick(); if (typeof chosen === 'string' && isAbsolute(chosen, platform)) setFolder(chosen); }
      catch {} finally { holding.current = false; chooseButton.current?.focus(); }
    };
    const submit = async (overwrite = false) => {
      const issue = nameProblem(stem);
      if (issue) { setProblem(issue); input.current?.focus(); return; }
      setWorking(true);
      setProblem(undefined);
      try {
        // Choosing the place here is the approval to write it (owner only, checked by the Host).
        const result = await controller.exportCopy(joinPath(folder, `${stem.trim()}${ext}`, platform), { overwrite, approved: true });
        finished.current = true;
        await done(result.path);
      } catch (error) {
        if (error?.code === 'officesdk/exists') setReplace(true);
        else { setReplace(false); setProblem(error?.code === 'officesdk/same-file' ? 'same' : error?.code === 'officesdk/target-busy' ? 'busy' : { message: error?.message }); }
      } finally { setWorking(false); }
    };
    const problemText = problem === 'empty' ? t?.('nameEmpty') : problem === 'characters' ? t?.('nameCharacters') : problem === 'dot' ? t?.('nameDot')
      : problem === 'same' ? t?.('nameSame') : problem === 'busy' ? t?.('targetBusy') : problem?.message ? `${t?.('saveAsFailed') ?? ''}${problem.message}` : undefined;
    const folderLabel = folder ? segments(folder, platform).at(-1) ?? '/' : t?.('workspace');
    return h(Popover, { kind: 'user', anchor, root, className: 'sbp-dialog sbp-save-as', role: 'dialog', label: t?.('saveAsTitle'), onClose: close, holding,
      initial: element => { const field = element.querySelector('input'); field?.select(); return field; } },
      h('label', { className: 'sbp-field' }, h('span', null, t?.('saveAsName')),
        h('input', { ref: input, value: stem, 'aria-invalid': problem && problem !== 'same' ? true : undefined, 'aria-describedby': problemText ? 'sbp-save-as-problem' : undefined,
          onChange: event => { setStem(event.target.value); setProblem(undefined); setReplace(false); },
          onKeyDown: event => { if (event.key === 'Enter') { event.preventDefault(); void submit(); } } })),
      h('div', { className: 'sbp-field' }, h('span', null, t?.('saveAsFormat')), h('span', { className: 'sbp-quiet' }, ext)),
      h('div', { className: 'sbp-field' }, h('span', null, t?.('saveAsWhere')),
        h('span', { className: 'sbp-where', title: folder || t?.('workspace') }, folderLabel),
        picker ? h('button', { type: 'button', ref: chooseButton, className: 'sbp-btn', onClick: choose }, t?.('saveAsChoose')) : null),
      where?.access === 'outside' ? h('span', { className: 'sbp-quiet' }, t?.('saveAsOutside')) : null,
      problemText ? h('span', { id: 'sbp-save-as-problem', role: 'alert', className: 'sbp-problem' }, problemText) : null,
      replace ? h('div', { role: 'alert', className: 'sbp-strong' }, t?.('replacePrompt')?.replace('{name}', `${stem.trim()}${ext}`)) : null,
      h('div', { className: 'sbp-actions' },
        h('button', { type: 'button', className: 'sbp-btn', onClick: () => (replace ? setReplace(false) : close(true)) }, t?.('cancel')),
        h('button', { type: 'button', className: 'sbp-btn sbp-primary', disabled: working, onClick: () => submit(replace) }, t?.(replace ? 'replace' : 'saveAsSave'))));
  }

  /**
   * The update bubble (design package V3.0 P区), on the user's click only: the release's version and date on the left,
   * the action on the right and the release notes below. Update is off while any tab has edits to write;
   * while installing it shows the progress, then that the update is ready. Values all come from the Host's check.
   */
  function UpdatePanel({ update, entry, t, anchor, root, close, install }) {
    const unsaved = useSyncExternalStore(subscribeToTabEdits, updateHasUnsavedEdits);
    const view = updatePanelView(update, entry, unsaved, t?.('lang'));
    const body = useRef(null);
    // A disabled button cannot hold focus: the bubble itself takes it, so Esc still closes it (never the entry's focus).
    useEffect(() => {
      const box = body.current?.closest('.sbp-pop');
      const active = doc.activeElement;
      if (box && (!active || active === doc.body || (box.contains(active) && active.disabled))) box.focus({ preventScroll: true });
    }, [view.action.disabled, entry]);
    const lang = t?.('lang') === 'en' ? 'en-US' : 'zh-CN';
    const date = view.date ? new Intl.DateTimeFormat(lang, { year: 'numeric', month: 'long', day: 'numeric' }).format(new Date(view.date)) : undefined;
    const act = view.action.install ? () => install(view.version) : view.action.close ? () => close(true) : undefined;
    return h(Popover, { kind: 'user', anchor, root, className: 'sbp-update sbp-update-opening', role: 'dialog', label: t?.('updateTitle'), onClose: close,
      initial: element => element },
      h('div', { ref: body, className: 'sbp-update-head' },
        h('div', { className: 'sbp-update-meta' },
          h('div', { className: 'sbp-update-version' }, fill(t?.('updateProduct'), { version: view.version ?? '' })),
          date ? h('time', { className: 'sbp-update-date', dateTime: view.date }, date) : null),
        h('button', { type: 'button', className: 'sbp-update-primary sbp-primary', disabled: view.action.disabled, 'aria-busy': view.action.busy || undefined, onClick: act },
          view.action.busy ? h('span', { className: 'sbp-spin', 'aria-hidden': true }) : null, t?.(view.action.label))),
      view.notes.length || entry === 'available' ? h('section', { className: 'sbp-update-notes' },
        h('h3', null, t?.('updateNotes')),
        view.notes.length ? h('ul', null, view.notes.map((text, index) => h('li', { key: index }, text)))
          : h('div', null, h('p', { className: 'sbp-update-fallback' }, t?.('updateNotesFallback')),
            h('button', { type: 'button', className: 'sbp-btn', onClick: () => void updates.check(true) }, t?.('retry')))) : null,
      view.message ? h('p', { className: `sbp-update-message sbp-update-${view.message.tone}`, role: view.message.tone === 'warning' ? 'alert' : 'status' }, view.message.key ? t?.(view.message.key) : view.message.text) : null);
  }
  const glyph = d => h('svg', { width: 16, height: 16, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: fileIconMetrics.stroke, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, h('path', { d }));

  ctx.effect(() => ctx.locale.register(NS, MESSAGES));
  ctx.effect(() => mountStyles(doc, environment.loadingAsset));
  registerPackageDescription(ctx, React, environment.createPortal);
  ctx.effect(() => {
    const win = doc?.defaultView;
    const changed = event => { if (event.key === prefs.key) prefs.reload(); };
    win?.addEventListener('storage', changed);
    return () => win?.removeEventListener('storage', changed);
  });
  // AI commands need the on-screen Session and the right Sidebar; without them documents only preview.
  // The Host's platform as any open tab's lease said it, else as the last AI command said it; before either, POSIX (see fileAddress).
  let bridge;
  const hostPlatform = () => [...controllers.values()].find(controller => controller.platform)?.platform ?? bridge?.lastPlatform;
  ctx.effect(() => {
    const sidebar = environment.sidebarRight ?? ctx.get?.('sidebarRight');
    if (!sidebar?.mounted || !sidebar.openResource) return () => {};
    const previous = bridge?.lastPlatform;
    bridge = new AgentBridge({ rpc: ctx.connection.rpc, openResource: (...args) => openResource(sidebar,...args), controllers: registry, mounted: sidebar.mounted, views: toolViews, platform: hostPlatform });
    bridge.lastPlatform = previous;
    return bridge.start();
  });
  // Chat rows for the presentation tools. Opening a file uses the AI tab's own address, and only for the Session the
  // right Sidebar (and the bridge) follows.
  registerDeckChat(ctx, React, sidebarOf, id => {
    const view = controllers.get(id)?.state;
    return view?.mode === 'edit' && view.authorized === true && !view.error;
  });
  registerToolViews(ctx, React, { store: toolViews, deck: deckOpener(sidebarOf, hostPlatform) });
  const stores = registerStyleRecommendations(ctx, ctx.connection?.rpc);
  registerDocumentContext(ctx, React, { sidebarOf, controllers, composers, document: doc, createPortal: environment.createPortal, subscribeTabs:subscribeToTabEdits });
  // The model's style recommendation, above the input box.
  registerStyleFlows(ctx, React, { stores, document: doc });
  // Selection rewrite: each input box registers itself, and every open tab of its Session hears when it can send.
  registerSelectionComposer(ctx, React, { registry: composers });
  ctx.effect(() => composers.subscribe(sessionId => pushComposerState(controllers.values(), composers, sessionId)));
  for (const extension of EXTENSIONS) {
    const id = `officesdk/${extension}`;
    ctx.effect(() => ctx.documentPreviews.register({ id, extensions: [extension], binaryExtensions: [extension], priority: 'extension', title: () => ctx.locale.bind(NS)('title'), loading: 'renderer', wrap: false }));
    ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({ name: 'sidebar.right.tab.document', key: id, locale: NS }, Document)));
    ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document.action', () => ctx.slots.register({ name: 'sidebar.right.tab.document.action', key: id, locale: NS }, Action)));
  }
}

const cover = { position: 'absolute', inset: 0, padding: 16, fontSize: 13, background: 'var(--dsw-alias-bg-layer-1,#fff)', color: 'var(--dsw-alias-label-primary,#333)' };
const banner = { position: 'absolute', left: 8, right: 8, top: 8, display: 'flex', gap: 8, alignItems: 'center', padding: '6px 10px', fontSize: 12, background: 'var(--dsw-alias-bg-layer-1,#fff)', border: '1px solid var(--dsw-alias-border,#e5e7eb)', borderRadius: 4 };
// The preview panel around the tab sets a monospace font; the AI's notes in the tab use the interface font.
const uiFont = '-apple-system, system-ui, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif';
const button = { height: 28, padding: '0 10px', fontSize: 12, border: '1px solid var(--dsw-alias-border,#d1d5db)', borderRadius: 4, background: 'transparent', cursor: 'pointer' };
// Line icons (24×24 paths) from the v2.9 design package.
const card = { position: 'absolute', right: 12, bottom: 12, zIndex: 20, width: 'min(420px, calc(100% - 24px))', display: 'grid', gap: 8, padding: 12, fontSize: 12, fontFamily: uiFont,
  background: 'var(--dsw-alias-bg-layer-1,#fff)', color: 'var(--dsw-alias-label-primary,#222)', border: '1px solid var(--dsw-alias-border,#e5e7eb)', borderRadius: 8, boxShadow: '0 8px 24px rgba(0,0,0,.14)' };
const rowStyle = { display: 'grid', gap: 2, padding: '4px 6px', borderRadius: 4, background: 'var(--dsw-alias-bg-layer-2,#f6f7f9)' };
// Core drafts list (not in the Kit package): white like every popover.
const menu = { position: 'absolute', right: 8, top: 32, zIndex: 10, minWidth: 260, maxWidth: 360, padding: 8, whiteSpace: 'normal', display: 'grid', gap: 6, fontSize: 12, background: '#fff', color: '#242424', border: '1px solid #c9c9cc', borderRadius: 10 };
