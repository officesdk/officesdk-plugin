import { focusOfficeTurn, deckModels, createDeckCard, turnActivity } from './deck-chat.mjs';
import { parallelMessage } from '../parallel-message.mjs';
import {createChangeRail} from '../../../workspace/change-rail.mjs';
import {stageChatEdit,documentQuoteSummary,tryParallelChat,linkedInstruction} from './document-context.mjs';

export function focusChatRows(chat, {since,lastSeq}, en=false, running=false, snapshot) {
  const rows = [];
  const decks=new Map();
  for (const turn of snapshot?.timeline?.turnOrder ?? []) {
    const location=snapshot.timeline.turns.get(turn);
    if (location?.end?.time < since) continue;
    const office=focusOfficeTurn(location);
    if (!office) continue;
    const {suite,time,seq}=office;
    const beganHere=time>=since && seq>lastSeq;
    const models=deckModels(snapshot,turn).filter(model=>beganHere || model.lastActivity>=since ||
      (location.end?.time>=since && location.end?.seq>lastSeq));

    const activities=turnActivity(snapshot,turn,en).filter(a=>a.time>=since);
    if(location.status!=='closed' && (beganHere || activities.length)){
      const model=models[0] ?? {turn,closed:false,start:time,suite};
      decks.set(turn,{seq,models:[model],activities});
    }else if(models.length)decks.set(turn,{seq,models,activities});
  }
  const add = (role, blocks, key) => {
    const text = (blocks ?? []).filter(b => (b.kind ?? b.type) === 'text').map(b => b.text).join('\n').trim();
    if (text) rows.push({ role, text, key });
  };
  for (const node of chat?.nodes ?? []) {
    // Sequence excludes nodes already visible on entry. Event time also excludes
    // older history that DSH hydrates later, including updated parallel commands.
    if (node.seq<=lastSeq || !(node.time>=since)) continue;
    if (node.kind === 'user' || node.kind === 'steering') add('user', node.content, node.seq);
    const edit = parallelMessage(node);
    if (edit) {
      rows.push({role:'user', text:edit.text, key:node.seq});
      if (edit.error) rows.push({role:'error', text:edit.error, key:'error-'+node.seq});
      else rows.push({role:'assistant',key:'work-'+node.seq,text:node.outcome?.kind==='success'
        ? (en?'Edit complete.':'这处修改已完成。') : (en?'Editing…':'正在修改…')});
    }
    if ((node.kind === 'turn-error' || node.kind === 'turn-max-tokens') && (chat.turnTimings?.get(node.turn)?.startTime ?? node.time)>=since) {
      const reason=node.kind==='turn-max-tokens' ? (en?'The response reached its length limit.':'回复已达到长度上限。')
        : node.message || node.code || (en?'The request failed.':'请求失败，请重试。');
      rows.push({role:'error',text:reason,key:node.seq});
    }
    if (node.kind === 'assistant' && !decks.get(node.turn)?.models.every(m=>!m.closed || (m.savedPath && m.completed===m.count)) && (node.timing?.stepStartTime ?? chat.turnTimings?.get(node.turn)?.startTime ?? node.time)>=since)
      add('assistant', node.blocks, node.seq);
  }
  if (chat?.partial && !decks.has(chat.partial.turn) && chat.turnTimings?.get(chat.partial.turn)?.startTime>=since) add('assistant', chat.partial.blocks, 'live');
  if (running && chat?.turnTimings) {
    const turn=[...chat.turnTimings].reverse().find(([,timing])=>timing.startTime>=since && timing.endTime==null);
    if (turn && !decks.has(turn[0]) && !rows.some(row=>row.key==='live')) {
      const tool=chat.runningCalls?.some(call=>call.turn===turn[0]);
      rows.push({role:'status',key:'progress-'+turn[0],text:tool?(en?'Running a tool…':'正在调用工具…'):(en?'Processing…':'正在处理…')});
    }
  }
  for (const {seq,models,activities} of decks.values()) {
    const next=rows.findIndex(r=>typeof r.key==='number' && r.key>seq);
    rows.splice(next<0?rows.length:next,0,...models.map(model=>({role:'deck',key:'deck-'+model.turn+(model.closed?'-'+model.path:''),model,activities})));
  }
  return rows;
}

export function createEditSurfaces(React) {
  const { createElement: h, useEffect, useRef, useState, useSyncExternalStore } = React;
  // Toolbar, editor and rail have different React owners. Keep each decision's original
  // callbacks while presenting it once in the focused document's chat.
  const decisionStores=new WeakMap();
  function decisionsFor(controller) {
    if (decisionStores.has(controller)) return decisionStores.get(controller);
    const items=new Map(), listeners=new Set();
    let snapshot=[];
    const refresh=()=>{snapshot=[...items.values()];for(const fn of listeners)fn();};
    const store={get:()=>snapshot,subscribe:fn=>{listeners.add(fn);return ()=>listeners.delete(fn);},
      set(id,node){if(items.get(id)!==node){items.set(id,node);refresh();}},
      remove(id){if(items.delete(id))refresh();}};
    decisionStores.set(controller,store);
    return store;
  }
  function FocusDecision({controller,children}) {
    const store=decisionsFor(controller),id=React.useId();
    React.useLayoutEffect(()=>{store.set(id,children);},[store,id,children]);
    React.useLayoutEffect(()=>()=>store.remove(id),[store,id]);
    return null;
  }
  const ChangeRail = createChangeRail(React);
  const embeddedSlots={views:()=>null,widthControls:()=>null};
  const DeckCard=createDeckCard(React);
  function FocusChat({ registry, controller, openDeck, period, frameFullscreen, playing, bottom, en, renderFactorySlot, pendingInteraction, proposal }) {
    const sessionId=controller.source.sessionId;
    const entry=useSyncExternalStore(fn=>registry.subscribeEntries(id=>{ if (id===sessionId) fn(); }),()=>registry.get(sessionId));
    const [open,setOpen]=useState(false);
    const setError=message=>controller.set({parallelError:message || undefined});
    const log=useRef(null), input=useRef(null), submitting=useRef(false);
    const [draft,setDraft]=useState(entry?.draft ?? '');
    const composing=useRef(false), pendingDraft=useRef(null);
    React.useLayoutEffect(()=>{
      const incoming=entry?.draft ?? '';
      if(composing.current)return;
      if(pendingDraft.current!==null && pendingDraft.current!==incoming)return;
      pendingDraft.current=null;
      setDraft(incoming);
    },[entry?.draft,sessionId]);
    function changeDraft(value,commit){
      setDraft(value);
      if(commit){pendingDraft.current=value;entry?.actions?.setDraft(value);}
    }
    const rows=React.useMemo(()=>focusChatRows(entry?.chat,period,en,entry?.running,entry?.snapshot),[entry?.chat,period,en,entry?.running,entry?.snapshot]);
    const panel=useRef(null);
    React.useLayoutEffect(()=>{
      // Fullscreen puts the editor iframe above its siblings. A manual popover
      // keeps the same composer visible above it without moving focus.
      if (frameFullscreen) panel.current?.showPopover?.();
    },[frameFullscreen]);
    // Use the host's session-scoped composer election for questions, approvals and future request types.
    // Both presentations share its request identity, draft store and one-shot settlement.
    const waiting=Boolean(pendingInteraction && renderFactorySlot);
    const decisionStore=decisionsFor(controller);
    const otherDecisions=useSyncExternalStore(decisionStore.subscribe,decisionStore.get);
    const needsAnswer=waiting || Boolean(proposal) || otherDecisions.length>0;
    const [answerMinimized,setAnswerMinimized]=useState(false);
    React.useLayoutEffect(()=>{setAnswerMinimized(false);},[needsAnswer,pendingInteraction?.id,controller.state.proposal,otherDecisions.length]);
    const expanded=open || (needsAnswer && !answerMinimized);
    function collapse() {
      setOpen(false);
      if(needsAnswer)setAnswerMinimized(true);
    }
    useEffect(()=>{
      if(!expanded || !panel.current)return;
      const doc=panel.current.ownerDocument;
      const outside=event=>{if(!event.composedPath().includes(panel.current))collapse();};
      doc.addEventListener('pointerdown',outside,true);
      // Pointer events inside the editor iframe arrive through its existing press channel.
      const unsubscribe=controller.onPress?.(collapse);
      return ()=>{doc.removeEventListener('pointerdown',outside,true);unsubscribe?.();};
    },[controller,expanded,needsAnswer]);
    const ready=Boolean(entry?.actions && (draft.trim() || entry.attachments));
    useEffect(()=>{ if(expanded && log.current) log.current.scrollTop=log.current.scrollHeight; },[expanded,rows]);
    const send=async()=>{
      if(!ready) return;
      const parallel=tryParallelChat(controller,registry,sessionId,en?'en':'zh');
      if(parallel){setOpen(true);setError('');try {await parallel;} catch(e){setError(e.message);}return;}
      if(submitting.current && !entry.running) return;
      submitting.current=true;setOpen(true);setError('');
      const intent=!entry.running && stageChatEdit(controller,entry.draft);
      try {
        if(intent || linkedInstruction(entry.draft)){
          const path=controller.source.path, quote=(en?'Editing target: ':'编辑目标：')+path;
          const selected=intent?.selection?.original, body=selected?quote+'\n'+selected:quote;
          if(!entry.draft.includes(quote))entry.actions.insertQuote?.(body,documentQuoteSummary(body,path,selected || path));
        }
        await entry.actions.submit();
        if(input.current?.value===draft){pendingDraft.current=null;setDraft('');}
      } catch(e){if(controller.pendingChatEdit===intent)controller.pendingChatEdit=undefined;setError(e.message);} finally {submitting.current=false;}
    };
    return h('section',{ref:panel,popover:frameFullscreen?'manual':undefined,className:'office-focus-chat','data-expanded':expanded,'data-awaiting-answer':needsAnswer,style:{bottom:bottom ?? 46,display:playing?'none':undefined},'aria-label':en?'Conversation':'对话'},
      h('button',{type:'button',className:'office-chat-head','aria-expanded':expanded,onClick:()=>{if(expanded)collapse();else setOpen(true);}},
        h('strong',null,entry?.title || (en?'New chat':'新会话')),
        h('svg',{width:14,height:14,viewBox:'0 0 16 16',fill:'none','aria-hidden':true},
          h('path',{d:expanded?'M3 8h10':'M4 10l4-4 4 4',stroke:'currentColor',strokeWidth:1.4,strokeLinecap:'round',strokeLinejoin:'round'}))),
      expanded && h('div',{className:'office-chat-log',ref:log,role:'log'},...rows.map(r=>r.role==='deck' ? h(DeckCard,{
        key:r.key,model:r.model,activities:r.activities,en,waiting:needsAnswer,revealFile:path=>controller.call('revealDelivery',{path}).catch(e=>setError(e.message)),openFile:(_saved,path)=>{setOpen(false);openDeck(path);},
      }) : h('p',{key:r.key,className:'office-chat-'+r.role},
        r.role === 'user' && renderFactorySlot ? renderFactorySlot('conversation.user.text', { text:r.text, facts:{}, interactive:false }) : r.text)),
        controller.state.parallelError && h('p',{className:'office-chat-error',role:'alert'},controller.state.parallelError)),
      needsAnswer && h('div',{className:'office-chat-decision-list',hidden:!expanded,role:'region','aria-label':en?'Your response is needed':'等待你的操作'},
        waiting && h('div',{className:'office-chat-decisions'},
          renderFactorySlot('conversation.content',{variant:'embedded',phase:'active',hero:false},{slots:embeddedSlots})),
        proposal && h('div',{className:'office-chat-proposal'},proposal),
        otherDecisions.length>0 && h('div',{className:'office-chat-other-decisions'},...otherDecisions)),
      !needsAnswer && h('div',{className:'office-chat-compose office-prompt'},h('textarea',{ref:input,rows:1,wrap:'soft',value:draft,disabled:!entry?.actions,placeholder:en?'Enter editing instructions…':'输入修改要求…',
        'aria-label':en?'Message':'输入消息',onFocus:()=>setOpen(true),onChange:e=>changeDraft(e.target.value,!composing.current),
        onCompositionStart:()=>{composing.current=true;},
        onCompositionEnd:e=>{composing.current=false;changeDraft(e.currentTarget.value,true);},
        onKeyDown:e=>{if(e.key==='Enter' && !e.shiftKey && !composing.current && !e.nativeEvent.isComposing && e.nativeEvent.keyCode!==229){e.preventDefault();void send();}if(e.key==='Escape')setOpen(false);}}),
        h('button',{type:'button',className:'office-chat-send office-prompt-send',disabled:!ready,onClick:send,'aria-label':en?'Send':'发送'},
          h('svg',{width:18,height:18,viewBox:'0 0 20 20',fill:'none','aria-hidden':true},
            h('path',{d:'M10 16V4m-5 5 5-5 5 5',stroke:'currentColor',strokeWidth:1.65,strokeLinecap:'round',strokeLinejoin:'round'})))),
      null);
  }
  return {ChangeRail,FocusChat,FocusDecision};
}
