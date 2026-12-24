import {groupChangeCards,positionChangeCards,bindCardSwipe,slideCardStrip,stripOffset} from './change-rail-layout.mjs';
import {officeIcon} from '../core/src/browser/office-brand.mjs';

export function createChangeRail(React) {
  const { createElement: h, useEffect, useRef, useState, useSyncExternalStore } = React;
  const rails = new Map();
  function railFor({sessionId,path}) {
    // Absolute paths identify the same document in different chats. A relative path belongs to its workspace session.
    const key = 'officesdk:change-rail:' + JSON.stringify(/^(?:\/|[A-Za-z]:[\\/]|\\\\)/.test(path) ? path : [sessionId,path]);
    if (rails.has(key)) return rails.get(key);
    let collapsed = false;
    try { collapsed = globalThis.localStorage?.getItem(key) === 'closed'; } catch {}
    let state = {collapsed, read:new Set()};
    const listeners = new Set();
    const update = next => { state=next; for (const fn of listeners) fn(); };
    const rail = {
      snapshot: () => state,
      subscribe(fn) { listeners.add(fn); return () => listeners.delete(fn); },
      toggle() {
        const collapsed = !state.collapsed;
        try { globalThis.localStorage?.setItem(key,collapsed?'closed':'open'); } catch {}
        update({...state,collapsed});
      },
      markRead(id) {
        if (!state.read.has(id)) update({...state,read:new Set([...state.read,id])});
      },
    };
    rails.set(key,rail);
    return rail;
  }
  function CardGroup({group,active,show,content,en}) {
    const root=useRef(null), stepRef=useRef(null), motion=useRef(null), [front,setFront]=useState();
    const cards=group.records;
    const current=cards.find(r=>r.id===active) ?? cards.find(r=>r.id===front) ?? cards[0];
    const index=cards.indexOf(current), stacked=cards.length>1;
    function step(delta) {
      if (!delta) return;
      const next=cards[(index+delta+cards.length)%cards.length].id;
      const strip=root.current.querySelector('.office-stack-strip');
      if (strip && Math.abs(delta)===1) motion.current={next,offset:stripOffset(strip)+delta*strip.getBoundingClientRect().width};
      setFront(next);show(next);
    }
    React.useLayoutEffect(()=>{
      stepRef.current=step;
      if (motion.current?.next===current.id) {
        slideCardStrip(root.current.querySelector('.office-stack-strip'),motion.current.offset);
        motion.current=null;
      }
      if (current.id===active && front!==active) setFront(active);
    });
    useEffect(()=>{
      if (stacked) return bindCardSwipe(root.current,delta=>stepRef.current(delta));
    },[stacked]);
    return h('div',{ref:root,className:'office-change-group','data-stack':stacked,
      onKeyDown:e=>{
        if (!stacked || e.altKey || e.ctrlKey || e.metaKey || e.target.closest('form,.office-undo-confirm')) return;
        if (e.key==='ArrowLeft' || e.key==='ArrowRight') {
          const delta=e.key==='ArrowRight'?1:-1;
          e.preventDefault();step(delta);
          root.current.querySelectorAll('nav button')[(index+delta+cards.length)%cards.length]?.focus({preventScroll:true});
        }
      }},
      h('div',{className:'office-stack-face'},stacked ? h('div',{className:'office-stack-strip'},
        ...[-1,0,1].map(side=>side===0 ? content(current) : h('div',{key:'neighbor'+side,className:'office-stack-neighbor',
          'data-side':side,inert:true,'aria-hidden':true},content(cards[(index+side+cards.length)%cards.length],true)))) : content(current)),
      stacked && h('nav',{'aria-label':en?'Changes on these lines':'此处的改动'},
        ...cards.map((card,i)=>h('button',{type:'button',key:card.id,tabIndex:i===index?0:-1,
          'aria-current':i===index?'true':undefined,'aria-label':en?`Change ${i+1} of ${cards.length}`:`第 ${i+1} 条，共 ${cards.length} 条`,
          onClick:()=>step(i-index)}))));
  }
  function ChangeRail({ controller, records, en, revealed, anchors, coordinateOutline=false }) {
    const rail=railFor(controller.source);
    const {collapsed,read}=useSyncExternalStore(rail.subscribe,rail.snapshot);
    const listId=React.useId(), list=useRef(null), lock=useRef(false);
    const selectionVersion=useRef(0);
    const [error,setError]=useState(''), [active,setActive]=useState(), [expanded,setExpanded]=useState();
    const [confirm,setConfirm]=useState(), [working,setWorking]=useState(false), [draft,setDraft]=useState();
    const [keyboard,setKeyboard]=useState(false);
    const groups=React.useMemo(()=>groupChangeCards(records ?? [],anchors?.items),[records,anchors]);
    React.useLayoutEffect(()=>{
      const el=list.current;
      if (collapsed || !el || !groups.length) return;
      const place=follow=>{
        const frame=controller.frame?.getBoundingClientRect();
        positionChangeCards(el,groups,(frame?.top ?? 0)-el.getBoundingClientRect().top,
          frame?.height && anchors?.height ? frame.height/anchors.height : 1,follow);
      };
      place(true);
      const observer=new ResizeObserver(()=>place(false));
      observer.observe(el);
      for(const node of el.firstElementChild.children)observer.observe(node);
      return ()=>observer.disconnect();
    },[collapsed,groups,anchors,controller]);
    // The Kit frame and the AI review rail have different owners. Only coordinate
    // them for a Word document that actually has reviews in the DSH sidebar.
    const hasReviews=!!records?.length;
    const holder=useRef(null);
    useEffect(()=>{
      const parent=holder.current?.parentElement;
      if(!coordinateOutline || !parent || !hasReviews)return;
      let single;
      const send=(narrow,open)=>void controller.agent('documentUi',{reviewSpace:{single:narrow,showChanges:open}}).catch(()=>{});
      const measure=()=>{
        const width=parent.clientWidth;
        if(!width)return;
        const narrow=width<750+210+280+24;
        if(single===narrow)return;
        single=narrow;
        send(narrow,!rail.snapshot().collapsed);
      };
      measure();
      const size=new ResizeObserver(measure);
      size.observe(parent);
      const opened=()=>{if(single && !rail.snapshot().collapsed)rail.toggle();};
      controller.onOutlineOpened=opened;
      let previous=rail.snapshot().collapsed;
      const stop=rail.subscribe(()=>{
        const next=rail.snapshot().collapsed;
        if(next!==previous){previous=next;send(single,!next);}
      });
      return ()=>{
        size.disconnect();stop();
        if(controller.onOutlineOpened===opened)controller.onOutlineOpened=undefined;
        if(!controller.stopped && single)send(false,false);
      };
    },[coordinateOutline,hasReviews,controller,rail]);
    const title=en?'Change details':'修改详情';
    const toggle=en?(collapsed?'Expand change details':'Collapse change details'):(collapsed?'展开修改详情':'收起修改详情');
    const removeLabel=en?'Undo this change':'撤销修改', acceptLabel=en?'Accept change':'采用修改';
    const label=en?'Enter editing instructions…':'输入修改要求…';
    useEffect(()=>{
      const doc=controller.frame?.ownerDocument;
      const outside=e=>{
        if(e.target.closest?.('.office-change-group,.office-rail-toggle')) return;
        selectionVersion.current++;
        setActive(undefined);
      };
      doc?.addEventListener('click',outside,true);
      return ()=>doc?.removeEventListener('click',outside,true);
    },[controller]);
    useEffect(()=>{
      if (!revealed) return;
      const {id}=revealed;
      selectionVersion.current++;
      if (id===null) {
        setActive(undefined);
        if(controller.state?.revealedChange===revealed)controller.set({revealedChange:undefined});
        return;
      }
      if (rail.snapshot().collapsed) rail.toggle();
      rail.markRead(records.find(r=>r.id===id)?.latestId ?? id);setActive(id);setExpanded(id);setConfirm(undefined);
      const frame=requestAnimationFrame(()=>{
        const el=list.current, card=Array.from(el?.querySelectorAll('article') ?? []).find(node=>node.dataset.changeId===id);
        if (card) {
          const bounds=el.getBoundingClientRect(), rect=card.getBoundingClientRect();
          if (rect.top<bounds.top || rect.height>bounds.height) el.scrollTop+=rect.top-bounds.top;
          else if (rect.bottom>bounds.bottom) el.scrollTop+=rect.bottom-bounds.bottom;
        }
        if(controller.state?.revealedChange===revealed)controller.set({revealedChange:undefined});
      });
      return ()=>cancelAnimationFrame(frame);
    },[rail,revealed]);
    async function acceptBatch() {
      if (lock.current || draft?.text?.trim() || !records?.length) return;
      const items=records.map(({id,latestId})=>({id,latestId}));
      lock.current=true; setWorking(true); setError(''); setConfirm(undefined);
      try {
        await controller.agent('changeDetail',{action:'acceptBatch',items});
        for (const item of items) rail.markRead(item.latestId ?? item.id);
        setActive(undefined); setExpanded(undefined); setDraft(undefined);
      } catch(e){setError(e.message);}
      finally {lock.current=false;setWorking(false);}
    }
    async function run(id,action) {
      if (lock.current) return;
      const instruction=draft?.id===id?draft.text.trim():'';
      if (action==='followup' && !instruction) return;
      const version=selectionVersion.current;
      lock.current=true;setWorking(true);setError('');setConfirm(undefined);
      try {
        await controller.agent('changeDetail',action==='followup'?{id,action,instruction}:{id,action});
        rail.markRead(records.find(r=>r.id===id)?.latestId ?? id);
        if (action==='select') {
          if (version!==selectionVersion.current) return;
          setActive(id);setExpanded(old=>old===id?undefined:id);
          setDraft(old=>old?.id===id?old:undefined);
        } else {
          setDraft(undefined);
          if (action==='remove' || action==='accept') {setActive(undefined);setExpanded(undefined);}
        }
      } catch(e){setError(e.message);}
      finally {lock.current=false;setWorking(false);}
    }
    function icon(path,size=16) {
      return h('svg',{width:size,height:size,viewBox:'0 0 16 16',fill:'none',stroke:'currentColor',strokeWidth:1.5,'aria-hidden':true},h('path',{d:path,strokeLinecap:'round',strokeLinejoin:'round'}));
    }
    function content(r,preview=false) {
      const open=expanded===r.id, asking=!preview && confirm===r.id, text=draft?.id===r.id?draft.text:'';
      const date=Number.isFinite(r.appliedAt)?new Date(r.appliedAt):null;
      const applied=en?'Accepted':'已采用';
      const undo=asking && h('div',{className:'office-undo-confirm',role:'group','aria-label':removeLabel,
          onKeyDown:e=>{if(e.key==='Escape'){setConfirm(undefined);list.current?.querySelector('article[data-change-id="'+CSS.escape(r.id)+'"] .office-change-remove')?.focus();}}},
          h('button',{type:'button',autoFocus:true,onClick:()=>setConfirm(undefined)},en?'Cancel':'取消'),
          h('button',{type:'button',onClick:()=>run(r.id,'remove')},en?'Undo':'确认撤销'));
      return h(preview?'div':'article',{className:'office-change',key:r.id,'data-change-id':preview?undefined:r.id,'data-active':active===r.id,'data-expanded':open},
        h('button',{className:'office-change-body',type:'button',disabled:working,'aria-expanded':open,'aria-current':active===r.id?'location':undefined,
          title:open?(en?'Collapse and locate':'收起并定位正文'):(en?'Expand and locate':'展开并定位正文'),onClick:()=>run(r.id,'select')},
          h('span',{className:'office-change-meta'},h('img',{src:officeIcon,alt:'OfficeSDK',width:14,height:14}),
            date && h('time',{dateTime:date.toISOString(),title:date.toLocaleString(en?'en-US':'zh-CN')},
              date.toLocaleTimeString(en?'en-US':'zh-CN',{hour:'2-digit',minute:'2-digit',hour12:false}))),
          h('del',{className:'office-diff-text'},r.before),
          h('span',{className:'office-replacement'},icon('M2 2v3a4 4 0 0 0 4 4h7m-3-3 3 3-3 3',15),
            h('span',{className:'office-diff-text'},r.after || (en?'Deleted':'已删除')))),
        h('div',{className:'office-change-actions'},
          h('button',{type:'button',className:'office-change-remove',disabled:working,'aria-expanded':asking,title:removeLabel,'aria-label':removeLabel,onClick:()=>{setConfirm(r.id);setError('');}},icon('m4 4 8 8m0-8-8 8',14)),
          h('button',{type:'button',className:'office-change-check',disabled:working || r.accepted,'aria-pressed':!!r.accepted,
            title:r.accepted?applied:acceptLabel,'aria-label':r.accepted?applied:acceptLabel,onClick:()=>run(r.id,'accept')},icon('m3 8 3.2 3.2L13 4.5'))),
        asking ? undo :
        h('form',{className:'office-card-prompt office-prompt',onSubmit:e=>{e.preventDefault();void run(r.id,'followup');}},
          h('textarea',{rows:1,wrap:'off',maxLength:500,value:text,readOnly:working,placeholder:label,'aria-label':label,
            onFocus:()=>setDraft(old=>old?.id===r.id?old:undefined),onChange:e=>setDraft({id:r.id,text:e.target.value}),
            onKeyDown:e=>{
              if(e.nativeEvent.isComposing || e.nativeEvent.keyCode===229)return;
              if(e.key==='Enter' && !e.shiftKey){e.preventDefault();void run(r.id,'followup');}
              if(e.key==='Escape' && !working){e.preventDefault();setDraft(undefined);e.currentTarget.closest('article').querySelector('.office-change-body').focus();}
            }}),
          h('button',{type:'submit',className:'office-prompt-send',disabled:working || !text.trim(),'aria-label':en?'Send':'发送修改要求'},
            h('svg',{width:18,height:18,viewBox:'0 0 20 20',fill:'none','aria-hidden':true},
              h('path',{d:'M10 16V4m-5 5 5-5 5 5',stroke:'currentColor',strokeWidth:1.65,strokeLinecap:'round',strokeLinejoin:'round'})))));
    }
    const saveFailed=controller.state?.reviewSaveFailed;
    if (!records?.length && !saveFailed) return null;
    const unread=records?.some(record=>!read.has(record.latestId ?? record.id));
    return h('aside',{ref:holder,className:'office-change-rail','data-collapsed':collapsed,'data-keyboard':keyboard,'aria-label':title,
      onPointerDownCapture:()=>setKeyboard(false),onKeyDownCapture:e=>{if(e.key==='Tab')setKeyboard(true);}},
      h('header',null,!collapsed && h('strong',null,title),
        !collapsed && records?.length>1 && h('button',{type:'button',className:'office-accept-batch',
          disabled:working || !!draft?.text?.trim() || !!saveFailed, onClick:acceptBatch,
          title:en?'Accept all displayed changes':'采用当前全部修改'},en?'Accept all':'全部采用'),
        h('button',{type:'button',className:'office-rail-toggle',onClick:rail.toggle,title:toggle,'aria-controls':listId,'aria-expanded':!collapsed,
          'aria-label':toggle+(unread?(en?', new changes':'，有新增修改'):'')},
          icon(collapsed?'M10 3.5 5.5 8l4.5 4.5':'M6 3.5 10.5 8 6 12.5'),
          unread && h('span',{className:'office-rail-dot','aria-hidden':true}))),
      h('div',{id:listId,ref:list,className:'office-change-list',hidden:collapsed},
        h('div',{className:'office-change-track'},...groups.map(group=>h(CardGroup,{key:group.key,group,active,content,en,
          show:id=>{setActive(id);setExpanded(undefined);setConfirm(undefined);rail.markRead(records.find(r=>r.id===id)?.latestId ?? id);}})))),
      saveFailed && h('div',{role:'alert'},en?'Change history could not be saved. ':'修改详情未能保存。',
        h('button',{type:'button',onClick:()=>controller.agent('documentUi',{retryReviews:true}).catch(e=>setError(e.message))},en?'Retry':'重试')),
      error && h('div',{role:'alert'},error));
  }
  return ChangeRail;
}
