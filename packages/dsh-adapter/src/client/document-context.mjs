import { newPresentationRequest, usesPresentationSource } from '../presentation-intent.mjs';
import { PARALLEL_EDIT_COMMAND, parallelInputDefinition, parallelMessage } from '../parallel-message.mjs';
import {isChatEdit,usesChatSelection} from '../../../core/src/agent/chat-edit-target.mjs';
import {analysisIntent,refreshIntent,syncIntent} from '../tools/workspace-turn.mjs';
import { registerEditQuote } from './edit-quote.mjs';
import { baseName } from './paths.mjs';

const SLOT = 'conversation.input.dock';
const NS = 'officesdkDocumentContext';
const SEND_LABELS = new Set(['发送消息', '排队发送', '插话发送', 'Send message', 'Queue message', 'Steer']);

export function composerSubmit(event) {
  const takeover=event.target.closest?.('[data-slot="conversation.composer"]');
  if (takeover && !event.target.closest('[data-chain-overlay-fallback="conversation.composer"]')) return false;
  if(event.type==='click'){
    const trigger=event.target.closest?.('[data-composer-card] button');
    return SEND_LABELS.has(trigger?.getAttribute('aria-label')) && !trigger.disabled;
  }
  return event.type==='keydown' && event.key==='Enter' && !event.repeat && !event.isComposing && event.keyCode!==229 &&
    !event.shiftKey && !!event.target.closest?.('[data-lexical-editor],textarea');
}

export function documentTarget(sidebar, controllers, sessionId) {
  if (!sessionId || sidebar?.mounted?.getSnapshot() !== sessionId || !sidebar.isExpanded?.()) return undefined;
  const tab = sidebar.active?.();
  const controller = controllers.get(tab?.id);
  return controller?.source?.sessionId === sessionId ? controller : undefined;
}

export function showEditingTarget(controllers,sessionId,active) {
  if (!active || active.source?.sessionId !== sessionId || active.state?.mode !== 'edit') return false;
  const files=new Set();
  for(const c of controllers.values()){
    const file=c.source?.path;
    if(c.source?.sessionId===sessionId && c.state?.mode==='edit' && /\.(docx|xlsx|pptx)$/i.test(file??''))files.add(file);
  }
  return files.has(active.source.path) && files.size>1;
}

export function documentQuote(selection) {
  if (selection?.unsupported) return '';
  if (typeof selection?.original === 'string') return selection.original;
  if (Array.isArray(selection?.original)) return selection.original.join('\n');
  return '';
}

export function documentQuoteSummary(text, title, label = text) {
  return { label: label.replace(/\s+/g, ' ').trim().slice(0, 120), title, body: text };
}

// Both composer surfaces use the same session. Stage the target here and start the visual
// only when DSH reports that this submission has actually entered a running turn.
// Do not send a cross-file instruction containing “修改” to the local
// selection rewriter. The current file remains the anchor, never its selection.
export function linkedInstruction(text){
  return typeof text==='string' && !!(refreshIntent(text)||analysisIntent(text)||syncIntent(text));
}
export function stageChatEdit(controller,instruction) {
  const text=instruction?.trim();
  controller.pendingChatEdit=!newPresentationRequest(text) && isChatEdit(text) && !linkedInstruction(text)?{instruction:text,selection:usesChatSelection(text)?controller.chatSelection:undefined}:undefined;
  return controller.pendingChatEdit;
}

const chatDispatches=new WeakMap();
export function tryParallelChat(controller,registry,id,lang='zh') {
  const entry=registry.get(id), instruction=entry?.draft;
  if (!entry || newPresentationRequest(instruction) || (!entry.running && !/\.(?:xlsx|pptx)$/i.test(controller.source?.path ?? '')) || entry.attachments || !isChatEdit(instruction) || linkedInstruction(instruction)) return;
  const pending=chatDispatches.get(controller);
  if (pending?.instruction===instruction) return pending.promise;
  const job={instruction};
  const selection=usesChatSelection(instruction)?controller.chatSelection:undefined;
  job.promise=controller.agent('submitChatRegion',{instruction,selection}).then(result=>{
    const current=registry.get(id);
    if (current?.draft!==instruction) return;
    if (result?.handled) current.actions.setDraft('');
    else {
      if (!current.running) stageChatEdit(controller,instruction);
      const path=controller.source.path, selected=documentQuote(selection);
      const body=(lang==='en'?'Editing target: ':'编辑目标：')+path+(selected ? '\n'+selected : '');
      if (!current.actions.insertQuote?.(body,documentQuoteSummary(body,path,selected || path))) {
        current.actions.setDraft(body+'\n\n'+instruction);
      }
      return current.actions.submit();
    }
  }).finally(()=>{if(chatDispatches.get(controller)===job)chatDispatches.delete(controller);});
  chatDispatches.set(controller,job);
  return job.promise;
}

export function registerDocumentContext(ctx, React, { sidebarOf, controllers, composers, document, createPortal, subscribeTabs }) {
  const { createElement: h, useEffect, useRef, useState } = React;
  const readTarget = sessionId => documentTarget(sidebarOf(), controllers, sessionId);

  function DocumentContext({ session, sessionId, input, t }) {
    const id = sessionId ?? session?.sessionId ?? session?.id;
    const root = useRef(null);
    const [target, setTarget] = useState();
    useEffect(() => {
      const line = root.current;
      const seat = line?.closest('[data-composer-seat]');
      if (!seat) return;
      let tick;
      const align = () => {
        const editable = seat.querySelector('[data-lexical-editor="true"],[contenteditable="true"],textarea');
        if (!editable) return;
        const css = document.defaultView.getComputedStyle(editable);
        const inset = editable.getBoundingClientRect().left - line.getBoundingClientRect().left + parseFloat(css.paddingLeft || 0) + parseFloat(css.borderLeftWidth || 0);
        if (Number.isFinite(inset)) line.style.paddingLeft = Math.max(0, inset) + 'px';
      };
      const watch = new document.defaultView.ResizeObserver(() => {
        cancelAnimationFrame(tick);
        tick = requestAnimationFrame(align);
      });
      watch.observe(seat);
      align();
      return () => { watch.disconnect(); cancelAnimationFrame(tick); };
    }, [id, target?.controller, target?.show, input?.phase]);

    useEffect(() => {
      if (!id) return undefined;
      let frame;
      let alive = true;
      let current;
      let unsubscribe;
      const win = document.defaultView;
      const update = () => {
        frame = undefined;
        if (!alive) return;
        const controller = readTarget(id);
        if (current !== controller) {
          unsubscribe?.();
          current = controller;
          unsubscribe = controller?.subscribe(schedule);
        }
        const snapshot = controller ? { controller, mode: controller.state.mode, show:showEditingTarget(controllers,id,controller), error:controller.state.parallelError } : undefined;
        setTarget(previous => previous?.controller === snapshot?.controller && previous?.mode === snapshot?.mode && previous?.show === snapshot?.show && previous?.error === snapshot?.error ? previous : snapshot);
      };
      function schedule() {
        if (frame === undefined) frame = win.requestAnimationFrame(update);
      }
      const observer = new win.MutationObserver(schedule);
      observer.observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['aria-selected', 'data-state', 'hidden'] });
      const offTabs=subscribeTabs?.(schedule);
      const offMounted = sidebarOf()?.mounted?.subscribe?.(schedule);
      update();
      return () => {
        alive = false;
        observer.disconnect();
        if (frame !== undefined) win.cancelAnimationFrame(frame);
        unsubscribe?.();
        offMounted?.();offTabs?.();
      };
    }, [id]);

    useEffect(() => {
      const seat = root.current?.closest('[data-composer-seat]');
      if (!seat || seat.closest?.('.office-chat-decisions') || !['edit','view'].includes(target?.mode) || input?.phase !== 'plain') return undefined;
      const rememberTarget = event => {
        if (!composerSubmit(event)) return;
        const controller = readTarget(id);
        const entry = composers.get(id);
        const draft = entry?.draft ?? '';
        if (controller !== target.controller || (!draft.trim() && !entry?.attachments) || draft.trimStart().startsWith('/')) return;
        if(target.mode==='view'){
          // A visible, ready viewer may identify the origin of an outward
          // sync. It never becomes an edit target or supplies selection text.
          if(!controller?.state.ready || controller.state.loading || controller.state.fallback ||
              !refreshIntent(draft)?.outward || entry.running || entry.attachments)return;
          const path=controller.source.path;
          if(!/\.(?:docx|xlsx|pptx)$/iu.test(path))return;
          const body=(t?.('lang')==='en'?'Viewing source: ':'查看来源：')+path;
          entry.actions.insertQuote?.(body,documentQuoteSummary(body,path,path));
          return;
        }
        if (newPresentationRequest(draft) && !usesPresentationSource(draft)) {
          controller.pendingChatEdit = undefined;
          return;
        }
        const parallel=tryParallelChat(controller,composers,id,t?.('lang'));
        if (parallel) {
          event.preventDefault(); event.stopImmediatePropagation();
          controller.set({parallelError:undefined});void parallel.catch(err=>controller.set({parallelError:err.message}));return;
        }
        if (!entry?.running) stageChatEdit(controller,draft);
        const path = controller.source.path;
        const quote = t?.('lang') === 'en' ? `Editing target: ${path}` : `编辑目标：${path}`;
        if (!draft.includes(quote)) {
          const selected=linkedInstruction(draft)?undefined:controller.pendingChatEdit?.selection?.original;
          const body=selected?quote+'\n'+selected:quote;
          entry?.actions?.insertQuote?.(body,documentQuoteSummary(body,path,selected || path));
        }
      };
      seat.addEventListener('click', rememberTarget, true);
      seat.addEventListener('keydown', rememberTarget, true);
      return () => {
        seat.removeEventListener('click', rememberTarget, true);
        seat.removeEventListener('keydown', rememberTarget, true);
      };
    }, [id, target, input?.phase, t]);

    if (!target || input?.command || input?.phase === 'claimed') return null;
    const { controller, mode } = target;
    const name = baseName(controller.source.path, controller.platform);
    const focus = () => {
      if (readTarget(id) !== controller) return;
      sidebarOf()?.focus?.(sidebarOf()?.active?.()?.id);
      controller.frame?.focus?.();
    };
    const viewing = mode !== 'edit';
    const alert=target.error;
    const column=root.current?.closest('[data-composer-seat]')?.parentElement;
    let flow;
    for(let parent=column;parent&&!flow;parent=parent.parentElement){
      const matches=parent.querySelectorAll('[data-chat-flow]');
      if(matches.length===1)flow=matches[0];
      if(matches.length>1)break;
    }
    return h(React.Fragment,null,
      alert && flow && createPortal && createPortal(h('p',{className:'office-edit-reply',role:'alert'},alert),flow),
      h('div', { ref: root, className: 'sbp-document-context', hidden:!target.show, style:target.show?undefined:{display:'none'} },
      h('div', { className: 'sbp-document-target', 'aria-live': 'polite' }, t?.(viewing ? 'viewing' : 'editing'), ' ',
        h('button', { type: 'button', className: 'sbp-document-name', title: name, onClick: focus }, name.replace(/\.[^.]+$/, '') || name),
        ' ', t?.('region'))));
  }

  function ParallelMessage({ node, renderFactorySlot }) {
    const message = parallelMessage(node);
    if (!message) return null;
    // Keep replies from older conversations readable without a live session.
    const voice=node.voice || node.commandId?.startsWith('cmd-officesdk-voice-');
    return h('div', {className:'office-sent-edit','data-office-voice':voice||undefined},
      renderFactorySlot('conversation.chat.user.content', {
        content: {text:message.text, attachments:[], extraBlocks:[]}, facts:{}, interactive:false
      }),
      node.outcome?.kind==='success' && node.outcome.text && (voice?
        h('div',{className:'os-agent-reply'},...node.outcome.text.split(/\n\n+/u).map((part,i)=>h('p',{key:i},part))):
        h('p',{className:'office-edit-reply'},node.outcome.text)),
      message.error && h('p', {role:'alert',className:'office-edit-reply'}, message.error));
  }
  const messageSlot = 'conversation.chat.commandview';
  let projected = false;
  ctx.inject?.(['uiConversation'], scope => {
    registerEditQuote(scope, React);
    scope.uiConversation.events.register(parallelInputDefinition);
    const slot = 'conversation.chat.node';
    scope.slots.inject(slot, () => scope.slots.register({ name: slot, key: parallelInputDefinition.kind },
      props => h(ParallelMessage, { ...props, node: props.node.data })));
    scope.effect(() => {
      projected = true;
      return () => { projected = false; };
    });
  });
  ctx.effect(() => ctx.slots.inject(messageSlot, () => ctx.slots.register({ name: messageSlot, key: PARALLEL_EDIT_COMMAND },
    props => projected ? null : h(ParallelMessage, props))));
  ctx.effect(() => ctx.locale.register(NS, {
    zh: { lang: 'zh', editing: '正在编辑', viewing: '正在查看', region: '文档', quote: '引用当前文档的选区', selectFirst: '请先在右侧选中可引用的内容' },
    en: { lang: 'en', editing: 'Editing', viewing: 'Viewing', region: 'document', quote: 'Quote the current selection', selectFirst: 'Select content in the document first' },
  }));
  ctx.effect(() => ctx.slots.inject(SLOT, () => ctx.slots.register({ name: SLOT, id: 'officesdk-document-context', order: 10, locale: NS }, DocumentContext)));
}
