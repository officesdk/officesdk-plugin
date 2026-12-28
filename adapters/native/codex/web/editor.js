import {routeEditorEvent} from '../../../../packages/workspace/host-interactions.mjs';
import {editorReviewPort} from '../../../../packages/workspace/editor-change-rail.mjs';
import {rememberFileZoom} from '../../../../packages/workspace/file-zoom.mjs';
import {applyCompletedView,clientFontPixels} from '../../../../packages/workspace/completed-view.mjs';
import {installFileToolbar,showFileSaveState} from '../../../../packages/workspace/file-actions.mjs';
import {executeRibbonAction} from '../../../../packages/workspace/ribbon-actions.mjs';
export function createToolbar({ state, io, host, canSendSelection, focusMode = false }) {
  const en=document.documentElement.lang==='en';
  const chrome = document.getElementById('office-chrome').shadowRoot;
  const $ = (s) => chrome.querySelector(s);
  if(en){
    const form=$('dialog form');form.querySelector('label').firstChild.textContent='File name ';
    form.querySelector('[value=cancel]').textContent='Cancel';form.querySelector('[value=save]').textContent='Save';
  }
  const status = $('output'),
    alert = $('aside'),
    menu = $('#menu');
  const { id, suite, hostFile, writable, generation: steps } = state;
  let ready = false,
    dirty = false,
    saving,
    stopped = false,
    changes=0,
    generated = Boolean(steps.prepare || steps.creationArea || steps.initialBlank);
  const pending = new Map(),
    selections = new Map(),
    requests = new Map(),
    handlers = new Set();
  const channel = {
    revision: 1,
    notify(event, fields = {}) {
      void receive({ ...fields, type: 'officesdk:' + event });
    },
    onCommand(handler) {
      handlers.add(handler);
      return () => handlers.delete(handler);
    },
  };
  function resolveRequest(m) {
    const q = requests.get(m.requestId);
    if (!q) return;
    clearTimeout(q.timer);
    requests.delete(m.requestId);
    if (m.ok) q.resolve(m.result);
    else q.reject(Error(m.message));
  }
  function op(name, args = {}, requestId = crypto.randomUUID()) {
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        requests.delete(requestId);
        reject(Error('编辑器操作超时'));
      }, 45000);
      requests.set(requestId, { resolve, reject, timer });
      for (const fn of handlers) fn({ command: 'agent', op: name, args, requestId, id, revision: 1 });
    });
  }
  const website = $('#officeWebsite');
  if (website) website.onclick = (event) => {
    event.preventDefault();
    host('website').catch(problem);
  };
  $('strong').title = $('strong').textContent = state.name;
  $('#icon').src = BUILTIN_ICONS[{ document: 'docx', presentation: 'pptx', sheet: 'xlsx' }[suite]];
  const updateActions = installFileToolbar({save:$('#save'),more:$('#more'),menu,release:{current:BUILTIN_VERSION,host:'Codex',beforeUpdate:beforeClose,check:()=>io('updateStatus'),install:version=>io('installUpdate',{version})},report:problem,action:async key=>{
    if(key==='undo'||key==='redo')return suite==='presentation'?op('history',{action:key}):executeRibbonAction(document,suite,key);
    if(key==='print')return suite==='sheet'?executeRibbonAction(document,suite,key):op('print');
    if(['docx','xlsx','pptx'].includes(key)){
      const created=await io('new',{format:key});
      if(!created.cancelled){await beforeClose();await host('openFile',{path:created.path});}
      return;
    }
    if(key==='slideshow')return op(key);
    if(key==='copy'){
      if(hostFile){await op('flush',{settle:true});const result=await io('copy');if(!result.cancelled)status.textContent=en?'Copy saved':'已保存副本';return}
      const dlg=$('dialog');dlg.querySelector('input').value=state.name.replace(/(\.[^.]+)$/,en?' - Copy$1':'-副本$1');dlg.showModal();return;
    }
    return io(key);
  }});
  function render(){ $('#save').disabled=!ready||!writable||Boolean(saving);updateActions(suite,ready,writable) }
  function problem(e) {
    alert.textContent = e.message || String(e);
    alert.hidden = false;
  }
  function run(fn) {
    return () => Promise.resolve().then(fn).catch(problem);
  }
  async function save(finish = false,automatic=false,guard) {
    if (!writable) throw Error('文件只读');
    if (saving && guard) throw Error('SAVE_IN_PROGRESS');
    if (saving) return saving;
    saving = (async () => {
      if (finish && generated) {
        await op('documentUi', { endGeneration: true });

      }
      await op('flush', { settle: true });
      const revision=changes;
      if (guard && guard.revision!==changes) throw Error('LIVE_VERSION_CHANGED');
      const value = await io('save',guard?{permit:guard.permit}:{automatic});
      const receipt = hostFile ? await host('save', { blob: value.blob }) : value;
      if (hostFile) await io('saved');
      dirty=changes!==revision;showFileSaveState($('#save'),dirty?'dirty':automatic?'auto':'manual');
      if(finish&&generated){
        generated=false;
        const points=suite==='sheet'?await io('normalFont'):undefined;
        await applyCompletedView(document,suite,clientFontPixels(document),points);
      }
      status.textContent = '';
      alert.hidden = true;
      return receipt;
    })();
    render();
    try {
      return await saving;
    } catch (e) {
      status.textContent = '保存失败';
      throw e;
    } finally {
      saving = null;
      render();
    }
  }
  $('#save').onclick = run(() => save());
  $('dialog').onclose = run(async () => {
    if ($('dialog').returnValue !== 'save') return;
    await op('flush', { settle: true });
    const r = await io('copy', { name: $('dialog input').value });
    status.textContent = '已保存副本';
    return r;
  });
  async function handleCommand({ id: key, op: action, args, event }) {
    if (event === 'cancel') {
      pending.get(key)?.abort();
      return;
    }
    let result;
    const ctrl = new AbortController();
    pending.set(key, ctrl);
    try {
      if (action === 'read') {
        await op('flush', { settle: true });
        if (args.workspace) {
          const revision=changes;
          const data=await op('inspect',{workspace:true,area:args.area});
          if (revision!==changes || saving) throw Error('LIVE_VERSION_CHANGED');
          result={value:{revision,data}};
        } else result = { value: await op('inspect') };
      } else if (action === 'edit') {
        if (!writable) throw Error('文件只读');
        const requestId = crypto.randomUUID();
        ctrl.signal.onabort = () => op('cancel', { target: requestId }).catch(() => {});
        const {guard,...edit}=args;
        if (guard && (guard.revision!==changes || saving)) throw Error('LIVE_VERSION_CHANGED');
        const value = await op('apply', { ...edit, editId: key }, requestId);
        result = { value };
      } else if (action === 'rewrite') {
        const selected = selections.get(args.selection);
        if (!selected) throw Error('选区已变化，请重新选择');
        const value = await op('rewrite', {
          ...selected,
          id: args.selection,
          text: args.text,
          values: args.values,
        });
        selections.delete(args.selection);
        result = { value };
      } else if (action === 'save') {
        result = { value: await save(true,false,args.guard) };
      } else throw Error('未知操作');
    } catch (error) {
      // Tool failures go back to the requesting agent, which can correct and retry the batch.
      result = { error: error.message };
    } finally {
      pending.delete(key);
    }
    await io('reply', { id: key, ...result });
  }
  async function poll() {
    while (!stopped) {
      const packet = await io('next');
      for (const message of packet.messages) handleCommand(message).catch(problem);
    }
  }
  async function beforeClose() {
    if (ready && writable) {
      await op('flush', { settle: true });
      if (dirty || saving) await save(false,true);
    }
  }
  const review=editorReviewPort(document.getElementById('editor-root'),id,op);
  async function sendSelection(m) {
    const refs = (m.references || []).map((ref) => ({ ...ref, id: 'sel-' + crypto.randomUUID() }));
    for (const ref of refs) selections.set(ref.id, ref);
    const ids = refs.map(({ number, id }) => ({ number, id }));
    try {
      await host('selection', {
        instruction: m.instruction,
        references: refs.map(({ id, number, kind, original, cells }) => ({
          id,
          number,
          kind,
          original,
          cells,
        })),
      });
      await op('selectionStatus', { ok: true, requestId: m.requestId, ids, independent: true });
    } catch (error) {
      for (const ref of refs) selections.delete(ref.id);
      await op('selectionStatus', { ok: false, requestId: m.requestId, message: error.message }).catch(
        () => {},
      );
      throw error;
    }
  }
  async function receive(m) {
    try {
      switch (m.type) {
        case 'officesdk:ready':
          if (ready) return;
          void rememberFileZoom(document,suite,state.previousZoom,value=>io('zoom',{value}));
          if (focusMode) await op('documentUi', {focusMode:true});
          if (steps.creationArea && !steps.initialBlank)
            await op('documentUi', { beginCreation: steps.creationArea });
          if (steps.prepare) await op('apply', { prepareSlideCount: steps.prepare, slideLayouts: steps.slideLayouts });
          ready = true;
          status.textContent = writable ? '' : (en?'Read-only':'只读');
          render();
          poll().catch((e) => {
            if (!stopped) problem(e);
          });
          break;
        case 'officesdk:dirty':
          changes++;showFileSaveState($('#save'),'dirty');
          dirty = true;
          status.textContent = '';
          break;
        case 'officesdk:failed':
          throw Error(m.message);
        case 'officesdk:agent-result':
          resolveRequest(m);
          break;
        case 'officesdk:selection-request':
        case 'officesdk:document-ui':
          await routeEditorEvent({sendSelection:canSendSelection() && sendSelection, editorChanges:writable && review},m.type.slice('officesdk:'.length),m,op);
          break;
        case 'officesdk:selection-update':
          if (['cancelled', 'kept', 'reverted'].includes(m.state)) selections.delete(m.selection);
          break;
        case 'officesdk:save-request':
          await save();
          break;
        case 'officesdk:open-website':
          await host('website');
          break;
      }
    } catch (error) {
      problem(error);
    }
  }
  addEventListener('beforeunload', (event) => {
    if (dirty) {
      event.preventDefault();
      event.returnValue = '';
    }
  });
  addEventListener(
    'pagehide',
    () => {
      stopped = true;
    },
    { once: true },
  );
  render();

  return {
    channel,
    beforeClose,
    stop() {
      stopped = true;
    },
  };
}
