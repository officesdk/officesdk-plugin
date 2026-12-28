import {renderQAPreview} from './qa-preview.mjs';
import {directSync} from './workspace-approval.mjs';
import { describePptxSteps, summarizeDeck, validatePptxOps } from '../../../core/src/agent/pptx.mjs';
import { fileAddress, unwrapRemote } from './address.mjs';
import { runDocumentCommand } from './document-agent.mjs';
import { runSpreadsheetCommand } from './spreadsheet-agent.mjs';
import { callKey, editContext, editKey, readOutline, settleContext } from './tool-views.mjs';

const NS = 'shimoPreview';
/** Formats the AI edits inside the open editor; the others are not offered yet. */
export const AGENT_FORMATS = Object.freeze({ pptx: 'edit', docx: 'edit', xlsx: 'edit' });

/** The Session file address the document preview opens for `path`: the one tabs use (`fileAddress`). */
export { fileAddress as sessionAddress } from './address.mjs';

/**
 * Opening a Session's file from its chat row: the same address the AI's tab uses (so no second editor for the same
 * file), and only for the Session the right Sidebar shows (the one the bridge serves); `subscribeDeck` follows it.
 */
export function deckOpener(sidebarOf, platform, resolveResource) {
  return {
    // `platform`: the Host's, as a value or a getter, the same one AgentBridge spells the AI tab's address with.
    openDeck: async (sessionId, path) => {
      const sidebar = sidebarOf();
      if (resolveResource) {
        path = await resolveResource(sessionId, path);
        if (sidebar?.mounted?.getSnapshot?.() !== sessionId || sidebarOf() !== sidebar) return;
      }
      return sidebar?.openResource?.(fileAddress(sessionId, path, typeof platform === 'function' ? platform() : platform));
    },
    canOpenDeck: sessionId => { const sidebar = sidebarOf(); return typeof sidebar?.openResource === 'function' && sidebar.mounted?.getSnapshot?.() === sessionId; },
    subscribeDeck: listener => sidebarOf()?.mounted?.subscribe?.(listener) ?? (() => {}),
  };
}

const formatOf = path => /\.([A-Za-z0-9]+)$/.exec(path)?.[1]?.toLowerCase();
const failure = (code, message) => Object.assign(new Error(message), { code: `officesdk/${code}` });

/**
 * Routes AI commands to the document that owns the edit, including when another file is visible.
 * `platform`: the Host's, as a value or a getter (a lease says it); a command that carries its own wins.
 */
export class AgentBridge {
  constructor({ rpc, openResource, controllers, mounted, views, platform, doc, base, scheduler = globalThis, retryMs = 2_000, aliveMs = 15_000, generatingMs = 60_000 }) {
    Object.assign(this, { rpc, openResource, controllers, mounted, views, platform, doc, base, scheduler, retryMs, aliveMs, generatingMs });
    this.running = new Map();
    this.loop = undefined;
  }

  call(sessionId, method, args, signal) {
    return this.rpc.call('/api', `${NS}/${method}`, { args: { workspaceFileScopeId: sessionId, ...args } }, signal).then(unwrapRemote);
  }

  /** Follows the on-screen Session: one long-poll loop at a time, restarted when the Session changes. */
  start() {
    const follow = () => {
      const sessionId = this.mounted.getSnapshot();
      if (this.loop?.sessionId === sessionId) return;
      this.loop?.controller.abort();
      this.loop = sessionId ? { sessionId, controller: new AbortController() } : undefined;
      if (this.loop) void this.poll(this.loop);
    };
    const unsubscribe = this.mounted.subscribe(follow);
    follow();
    return () => { unsubscribe(); this.loop?.controller.abort(); this.loop = undefined; for (const running of this.running.values()) running.abort(); };
  }

  async poll({ sessionId, controller }) {
    while (!controller.signal.aborted) {
      let command;
      try { command = await this.call(sessionId, 'agentNext', { confirmDelivery: true }, controller.signal); }
      catch {
        if (controller.signal.aborted) return;
        await new Promise(resolve => this.scheduler.setTimeout(resolve, this.retryMs));
        continue;
      }
      if (!command) continue;
      if (command.deliveryToken) {
        if (controller.signal.aborted || this.mounted.getSnapshot() !== sessionId) continue;
        const { requestId, deliveryToken } = command;
        const receipt = await this.call(sessionId, 'agentAlive', { requestId, deliveryToken }).catch(() => null);
        if (!receipt?.alive) continue;
      }
      void this.serve(sessionId, command);
    }
  }

  async serve(sessionId, command) {
    if (command.kind === 'cancel') { this.running.get(command.target)?.abort(); return; }
    // One-way: the Host saved this file for the AI, so the tab must not treat the new revision as foreign.
    if (command.kind==='workspace-release') {
      for (const tab of this.controllers.byAddress.values()) if (tab.lease?.id===command.workspaceView)
        tab.workspaceHold=command.keepDraft?'draft':undefined;
      return;
    }
    if(command.kind==='generation-finished'){
      const address=await this.documentAddress(sessionId,command.path,command);
      const c=this.controllers.byAddress.get(address);
      if(c)await c.finishCreation(command.points);
      return;
    }
    if (command.kind === 'saved') {
      const address = await this.documentAddress(sessionId, command.path, command);
      const controller = this.controllers.byAddress.get(address);
      controller?.markSaved(command.version, command.editRevision);
      // A save marks the end of a generation: an idle "generating · Stop" goes now instead of after its spell.
      const idle = controller?.state.generating;
      if (idle && !idle.running && !idle.stopped) { this.scheduler.clearTimeout(idle.timer); controller.set({ generating: undefined }); }
      return;
    }
    const abort = new AbortController();
    this.running.set(command.requestId, abort);
    // The Host gives up on a command whose Client goes quiet; report while the work (or the user) is pending.
    let beat;
    const alive = () => { beat = this.scheduler.setTimeout(() => { void this.call(sessionId, 'agentAlive', { requestId: command.requestId }).then(receipt => { if (receipt?.alive === false) abort.abort(); }, () => {}); alive(); }, this.aliveMs); };
    alive();
    let reply;
    try { reply = { ok: true, result: await this.run(sessionId, command, abort.signal) }; }
    catch (error) {
      const code = typeof error?.code === 'string' && error.code.startsWith('officesdk/') ? error.code.slice('officesdk/'.length) : abort.signal.aborted ? 'cancelled' : 'editor-failed';
      reply = { ok: false, code, message: error instanceof Error ? error.message : String(error) };
      // The chat row may not see this code in the tool's error text (see tool-views failureOf).
      if (command.callId && this.views) this.views.record([callKey(command.callId)], { ...this.views.get(callKey(command.callId)), failure: code });
    } finally { this.scheduler.clearTimeout(beat); this.running.delete(command.requestId); }
    // Retry only the receipt. AgentHub consumes a requestId at most once.
    const receipt={ requestId: command.requestId, ...reply };
    for(const delay of [0,250,750]){
      if(delay){
        if(abort.signal.aborted || this.mounted?.getSnapshot?.()!==sessionId)return;
        await new Promise(resolve=>this.scheduler.setTimeout(resolve,delay));
        if(this.mounted.getSnapshot()!==sessionId)return;
      }
      try{await this.call(sessionId,'agentReply',receipt,AbortSignal.timeout(5000));return;}
      catch(error){if(error?.code?.startsWith?.('officesdk/'))return;}
    }
  }

  address(sessionId, path, command) {
    // Every Host command names its platform; remembered so a chat row opened with no tab left still spells it that way.
    if (command?.platform) this.lastPlatform = command.platform;
    const platform = command?.platform ?? (typeof this.platform === 'function' ? this.platform() : this.platform);
    return fileAddress(sessionId, path, platform);
  }

  /** The picker uses workspace-relative paths; models may name that very tab by its absolute path. */
  async documentAddress(sessionId, path, command) {
    const address = this.address(sessionId, command?.resourcePath ?? path, command);
    const open = this.controllers.byAddress;
    if (open.has(address)) return address;
    const tab = Array.from(open.values()).find(item => item.source?.sessionId === sessionId && item.probe);
    if (!tab) return address;
    try {
      const target = await tab.probe(path);
      for (const alias of [target.path, target.realPath]) {
        if (!alias) continue;
        const existing = this.address(sessionId, alias, command);
        if (open.has(existing)) return existing;
      }
    } catch { /* Opening the requested path will surface missing-file and access errors. */ }
    return address;
  }

  /** The tab for `path`, open in the mode the AI needs and rendered. */
  async document(sessionId, path, signal = new AbortController().signal, command) {
    const format = formatOf(path);
    const mode = AGENT_FORMATS[format];
    if (!mode) throw failure('unsupported-operation', `AI editing supports ${Object.keys(AGENT_FORMATS).join(', ')} files for now.`);
    const address = await this.documentAddress(sessionId, path, command);
    // A conversation switch can unmount the panel even after accepting the
    // command. Wait for that same conversation and retry only the open phase.
    while (true) {
      signal.throwIfAborted();
      if (this.mounted && this.mounted.getSnapshot() !== sessionId) await this.waitForSession(sessionId, signal);
      const switched = new AbortController();
      const follow = () => { if (this.mounted && this.mounted.getSnapshot() !== sessionId) switched.abort(); };
      const unsubscribe = this.mounted?.subscribe(follow);
      const opening = AbortSignal.any([signal, switched.signal]);
      try {
        follow();
        opening.throwIfAborted();
        if (['docx', 'pptx'].includes(format) && command?.kind === 'read' && (command.initialBlank || command.resumePlan) && !this.controllers.byAddress.has(address)) {
          this.controllers.reserveCreation(address, command.resumePlan ?? (command.initialBlank === true ? 'project' : command.initialBlank));
        }
        const creating = format === 'pptx' && (command?.initialBlank || command?.slideCount || command?.resumePlan);
        // Reveal the confirmed target even when another document is currently in front.
        const reveal = () => this.openResource(address, {revealIfOpened:true});
        if ((creating || command?.workspaceEdit) && this.controllers.byAddress.has(address)) await reveal();
        const controller = await this.controllers.wait(address, opening, creating ? reveal : () => this.openResource(address));
        await controller.ensureMode(mode, opening);
        opening.throwIfAborted();
        if (command?.deliveryToken) {
          const receipt = await this.call(sessionId, 'agentAlive', { requestId: command.requestId }, opening);
          if (!receipt?.alive) throw failure('cancelled', 'This command is no longer active.');
          opening.throwIfAborted();
        }
        return { controller, format };
      } catch (error) {
        if (signal.aborted || !switched.signal.aborted) throw error;
      } finally { unsubscribe?.(); }
    }
  }

  waitForSession(sessionId, signal) {
    return new Promise((resolve, reject) => {
      let off;
      const cleanup = () => { off?.(); signal.removeEventListener('abort', cancel); };
      const cancel = () => { cleanup(); reject(signal.reason); };
      const check = () => { if (this.mounted.getSnapshot() === sessionId) { cleanup(); resolve(); } };
      off = this.mounted.subscribe(check);
      signal.addEventListener('abort', cancel, { once: true });
      if (signal.aborted) cancel(); else check();
    });
  }

  async run(sessionId, command, signal) {
    if (command.kind === 'qa-preview') return renderQAPreview(this,sessionId,command,signal);
    if (command.previewPhase) {
      if (command.previewPhase === 'prepare') return {preparing:false};
      if (this.mounted && this.mounted.getSnapshot() !== sessionId) await this.waitForSession(sessionId, signal);
      const address = await this.documentAddress(sessionId, command.path, command);
      signal.throwIfAborted();
      await this.openResource(address, {revealIfOpened:true});
      const controller = await this.controllers.wait(address, signal);
      await controller.whenReady(signal);
      return {opened:true};
    }
    if (command.kind === 'generation-check' || command.kind === 'generation-refresh') {
      // A clean tab can reopen in place. Never reveal a closed tab or discard a local edit.
      const address=await this.documentAddress(sessionId,command.path,command);
      const tab=this.controllers.byAddress.get(address);
      // handEdited is sticky across saves. The current saved revision and the
      // host's edit sequence determine whether there is still unapplied input.
      if (!tab) throw failure('source-changed','The generated tab was closed.');
      const unsafe=()=>['dirty','unstaged','diskChanged','diverged','autoSaving'].find(k=>tab.state[k]) ||
        (tab.workspaceHold?'workspace':tab.stopped?'closed':null);
      if (command.kind==='generation-check') {
        await tab.whenReady(signal);
        await tab.flushEditor();
        if (tab.lease?.id!==command.viewId || tab.savedVersion!==command.version)
          throw failure('source-changed','The generated tab changed before finishing.');
      } else {
        // Harness already adopts the file change. Reopening here as well would
        // abort its in-flight rebind and leave the original tab in an error state.
        const ready=()=>unsafe() || tab.state.error || tab.savedVersion===command.version ||
          (tab.lease?.id===command.viewId && tab.editRevision!==command.editRevision);
        if (!ready()) await new Promise(resolve=>{
          const done=()=>{off();this.scheduler.clearTimeout(timer);signal?.removeEventListener('abort',done);resolve()};
          const off=tab.subscribe(()=>{if(ready())done()});
          const timer=this.scheduler.setTimeout(done,command.recovery?1000:6000);
          signal?.addEventListener('abort',done,{once:true});
        });
        signal?.throwIfAborted();
        // A background tab can miss a workspace revision while a different draft
        // owns the sidebar. Only refresh the same still-clean lease, without revealing it.
        const canAdopt=()=>command.recovery && !unsafe() && tab.savedVersion!==command.version &&
          tab.lease?.id===command.viewId && tab.editRevision===command.editRevision &&
          tab.state.ready && !tab.state.loading && !tab.state.error && !tab.state.unsaved &&
          this.controllers.byAddress.get(address)===tab;
        if(canAdopt()){
          await tab.flushEditor();
          signal.throwIfAborted();
          if(canAdopt())await tab.open(tab.revision,{mode:tab.state.mode,...tab.request,retainPreview:true});
        }
        if (tab.stopped || tab.savedVersion!==command.version)
          throw failure('source-changed','The editor did not adopt the saved revision.');
        await tab.whenReady(signal);
      }
      if (unsafe() || !tab.lease || tab.savedVersion!==command.version || this.controllers.byAddress.get(address)!==tab)
        throw failure('source-changed','The saved version is not visible in this tab.');
      return {viewId:tab.lease.id,editRevision:tab.editRevision,version:tab.savedVersion};
    }
    if (command.kind==='workspace-open') {
      for (const tab of this.controllers.byAddress.values()) if (command.holdViews?.includes(tab.lease?.id))
        tab.workspaceHold='selected';
    }
    const { controller, format } = await this.document(sessionId, command.path, signal, command);
    if (controller.workspaceHold==='selected' && !command.workspaceEdit &&
        (['edit','rewrite','undo'].includes(command.kind) || command.kind.startsWith('table-') ||
          command.initialBlank || command.creationArea || command.slideCount || command.resumePlan))
      throw failure('forbidden','WORKSPACE_PROTECTED. Use the confirmed Office Workspace plan.');
    if (command.workspaceView && command.workspaceView !== controller.lease?.id)
      throw failure('source-changed','VIEW_CHANGED. Select the live files again.');
    if (command.kind === 'workspace-open') {
      controller.workspaceHold='selected';
      return {viewId:controller.lease?.id};
    }
    if (command.kind === 'workspace-read') {
      await controller.flushEditor();
      const revision=controller.editRevision;
      const data=await controller.agent('inspect',{workspace:true,area:command.area},signal);
      if (controller.lease?.id !== command.workspaceView || controller.editRevision !== revision)
        throw failure('source-changed','VIEW_CHANGED during read.');
      return {data,revision};
    }
    if (command.kind === 'read' && (command.creationArea || command.initialBlank || command.slideCount || command.resumePlan)) {
      controller.awaitingCreationEnd = true;
    }
    // selection_rewrite: the user's own request, so no approval card; the page checks the selection still holds.
    if (command.kind === 'read' && command.creationArea && !command.initialBlank && (format === 'docx' || format === 'xlsx')) {
      if (command.initialContentReady) {
        await controller.finishCreation(undefined, signal);
      } else {
        await controller.agent('documentUi', {beginCreation:command.creationArea}, signal);
      }
    }
    if (command.kind === 'rewrite') {
      const { selection, text, values } = command;
      return controller.agent('rewrite', { ...selection, ...(text !== undefined && { text }), ...(values !== undefined && { values }) }, signal);
    }
    // Word has its own operations, card rows and no AI undo (client/document-agent.mjs); below is the presentation path.
    if (format === 'docx' && command.kind === 'table-begin') {
      await controller.agent('documentUi', {beginTableStage:true}, signal); return {ready:true};
    }
    if (format === 'docx' && command.kind === 'table-fill') {
      await controller.agent('documentUi', {fillProjectTable:command.milestones,tableKind:command.tableKind}, signal); await controller.flushEditor(); return {revision:controller.editRevision};
    }
    if (format === 'docx' && command.kind === 'table-freeze') {
      controller.beginTableCommit();
      try { await controller.agent('documentUi', {freezeTableStage:true}, signal); await controller.flushEditor(); return {revision:controller.editRevision}; }
      catch (error) { controller.endTableCommit(); throw error; }
    }
    if (format === 'docx' && command.kind === 'table-release') {
      try { await controller.agent('documentUi', {endTableStage:true}, signal); return {released:true}; }
      finally { controller.endTableCommit(); }
    }
    if (format === 'docx' && command.kind === 'table-mark-saved') {
      controller.markSaved(command.version, command.revision); return {marked:true};
    }
    if (format === 'docx' && command.kind === 'table-refresh') {
      await controller.resolveDiskChange(true); await controller.whenReady(signal); return {ready:true, version:controller.savedVersion};
    }
    if (format === 'docx') return runDocumentCommand(this, sessionId, command, controller, signal);
    if (format === 'xlsx') return runSpreadsheetCommand(this, sessionId, command, controller, signal);
    if (command.kind === 'read') {
      if (command.slideCount && !controller.lease?.slidePlan) await controller.agent('apply', {prepareSlideCount:command.slideCount, slideLayouts:command.slideLayouts}, signal);
      let deck = await controller.agent('inspect', {}, signal);
      if (command.resumePlan && !deck.slides.length) {
        controller.set({loading:true});
        try {
          await controller.agent('apply', {prepareSlideCount:command.resumePlan.slideCount, slideLayouts:command.resumePlan.slideLayouts}, signal);
          deck = await controller.agent('inspect', {}, signal);
        } finally { controller.set({loading:false}); }
      }
      const result = { format, path: command.path, version: controller.savedVersion, unsaved: controller.state.dirty === true, editRevision: controller.editRevision, deck: summarizeDeck(deck) };
      // The chat row reads this when the result it shows was cut short.
      if (command.callId) this.views?.record([callKey(command.callId)], { outline: readOutline(result.deck), unsaved: result.unsaved });
      return result;
    }
    if (command.kind === 'undo') {
      const result = await controller.agent('undo', { editId: command.editId }, signal);
      controller.set({ edits: (controller.state.edits ?? []).filter(edit => edit.editId !== command.editId) });
      return { ...result, unsaved: true };
    }
    // Before the Host saves a Kit document for the AI, the editor hands over what it still holds.
    if (command.kind === 'flush') { await controller.flushEditor(); return { editRevision: controller.editRevision }; }
    if (command.kind !== 'edit') throw failure('unsupported-operation', 'Unknown document command.');
    const deck = await controller.agent('inspect', {}, signal);
    let plan;
    try { plan = validatePptxOps(command.ops, deck); }
    catch (error) { throw failure(error.code ?? 'invalid-edit', error.message); }
    // Kit exposes a group's combined text, but a Group cannot own a text frame.
    // Reject the batch before approval or auto-apply. replaceText is now a setText.
    for (const step of plan.steps) {
      if (!step.shapeId || !['setText', 'setFont', 'setAlignment'].includes(step.op)) continue;
      const slide = deck.slides.find(item => item.id === step.slideId);
      if (slide?.shapes.some(item => item.id === step.shapeId && item.type === 'Group')) {
        throw failure('invalid-edit', 'Cannot edit text on a Group. Read the slide again and target an individual text box or ask the user to edit it in the canvas.');
      }
    }
    // A file the model is generating (the Host decides): no card, the tab says so and offers Stop instead. After the
    // user pressed Stop in this tab the card is back even if the Host has not heard of it yet.
    const direct=directSync(command,plan,controller,'pptx');
    const auto = command.auto === true && !controller.state.generating?.stopped;
    // For the chat row: the slides this call names, at their pages before the edit, until the edit settles them.
    const record = this.recorder(command, deck);
    if (auto) this.generating(sessionId, command, controller);
    else if (!direct) {
      record?.({ awaiting: true });
      let approved;
      try { approved = await controller.propose({ ...(command.workspaceEdit && {workspace:true}), summary: command.summary, rows: describePptxSteps(plan.steps, deck), danger: plan.danger, reasons: plan.reasons }, signal); }
      finally { record?.({ awaiting: false }); }
      if (!approved) return { declined: true };
    }
    try {
      const result = await controller.agent('apply', { ...(command.workspaceEdit && { workspaceRevision: command.workspaceEdit.revision }), ops: command.ops, editId: command.editId, ...(command.slideProgress && { slideProgress: command.slideProgress }), ...(command.completedSlideIds !== undefined && {completedSlideIds:command.completedSlideIds}) }, signal);
      controller.set({ edits: [...(controller.state.edits ?? []), { editId: command.editId, summary: command.summary }].slice(-20) });
      record?.settle(controller, result);
      return direct?{...result,workspaceApproval:'user_request'}:result;
    } finally { if (auto) this.generating(sessionId, command, controller, { idle: true }); }
  }

  /**
   * Records an edit for its chat row (by call id) and for an undo naming it (by edit id): pages before the edit at
   * once, then — without holding up the result — the pages as they are after it. Images stay out of the record.
   */
  recorder(command, deck) {
    const keys = [command.callId && callKey(command.callId), command.editId && editKey(command.editId)];
    if (!this.views || !keys.some(Boolean)) return undefined;
    const ops = (Array.isArray(command.ops) ? command.ops : []).map(op => {
      if (!op || typeof op !== 'object') return op;
      const { imageBase64: _bytes, ...rest } = op;
      return rest;
    });
    let base = { ...editContext(ops, deck), summary: command.summary, path: command.path, ops };
    const record = extra => { base = { ...base, ...extra }; this.views.record(keys, base); };
    record({ awaiting: false });
    record.settle = (controller, result) => {
      void controller.agent('inspect', {}).then(after => {
        const slideIds = Array.isArray(result?.slideIds) ? result.slideIds : [];
        this.views.record(keys, settleContext(base, editContext(ops, after, { slideIds, refs: result?.refs }), slideIds));
      }, () => {});
    };
    return record;
  }

  /**
   * Shows "AI is generating · Stop" in the tab while a batch runs and for `generatingMs` after it, so the user can
   * stop between batches too (a batch of several slides takes the model a while to write; a save ends it at once). Stop cancels the running batch (a PPT batch is undone;
   * a Word batch keeps the steps it finished) and tells the Host to ask for every batch from now on.
   */
  generating(sessionId, command, controller, { idle = false } = {}) {
    const current = controller.state.generating;
    if (current) this.scheduler.clearTimeout(current.timer);
    if (current?.stopped) return;
    const token = {};
    const stop = () => {
      this.scheduler.clearTimeout(token.timer);
      controller.set({ generating: { stopped: true } });
      for (const [requestId, running] of this.running) if (requestId === command.requestId || controller.state.generatingRequest === requestId) running.abort();
      void this.call(sessionId, 'agentStop', { path: command.path }).catch(() => {});
      this.scheduler.setTimeout(() => { if (controller.state.generating?.stopped) controller.set({ generating: undefined }); }, 4_000);
    };
    Object.assign(token, { running: !idle, summary: command.summary, stop });
    if (idle) token.timer = this.scheduler.setTimeout(() => { if (controller.state.generating === token) controller.set({ generating: undefined }); }, this.generatingMs);
    controller.set({ generating: token, generatingRequest: idle ? undefined : command.requestId });
  }
}

/** Controllers by document address, with waiters for tabs that are still mounting. */
export class ControllerRegistry {
  constructor({ scheduler = globalThis, timeoutMs = 30_000 } = {}) {
    Object.assign(this, { scheduler, timeoutMs });
    this.byAddress = new Map();
    this.waiters = new Map();
    this.creationPending = new Map();
  }
  reserveCreation(address, mode = 'project') { this.creationPending.set(address, mode); }
  add(address, controller) {
    if (this.creationPending.has(address)) { controller.initialGeneration = this.creationPending.get(address); this.creationPending.delete(address); }
    this.byAddress.set(address, controller);
    for (const waiter of this.waiters.get(address) ?? []) waiter(controller);
    this.waiters.delete(address);
    return () => { if (this.byAddress.get(address) === controller) this.byAddress.delete(address); };
  }
  wait(address, signal, open) {
    if (signal?.aborted) return Promise.reject(signal.reason ?? failure('cancelled', 'Cancelled.'));
    const current = this.byAddress.get(address);
    if (current) return Promise.resolve(current);
    return new Promise((resolve, reject) => {
      const list = this.waiters.get(address) ?? new Set();
      const cleanup = () => {
        list.delete(done);
        if (!list.size && this.waiters.get(address) === list) this.waiters.delete(address);
        this.scheduler.clearTimeout(timer);
        signal?.removeEventListener('abort', cancel);
      };
      const done = controller => { cleanup(); resolve(controller); };
      const cancel = () => { cleanup(); reject(signal.reason ?? failure('cancelled', 'Cancelled.')); };
      const timer = this.scheduler.setTimeout(() => { cleanup(); reject(failure('no-editor', 'The document did not open in the side panel.')); }, this.timeoutMs);
      const first = !list.size;
      list.add(done);
      this.waiters.set(address, list);
      signal?.addEventListener('abort', cancel, { once: true });
      if (first && open) {
        Promise.resolve().then(() => { signal?.throwIfAborted(); return open(); }).catch(error => { cleanup(); reject(error); });
      }
    });
  }
}
