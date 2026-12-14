export {bindSavedDelivery} from './delivery-widget.mjs';
import {hostInteractions,routeEditorEvent} from '../../../packages/workspace/host-interactions.mjs';
import {mountFileTabs} from '../../../packages/workspace/file-tabs.mjs';
import {fileTabIcon} from '../../../packages/workspace/file-tab-icon.mjs';
import {showDeliveryStrips} from '../../../packages/workspace/delivery-strips.mjs';
import {bindPanelLanguage} from '../../../packages/workspace/panel-language.mjs';
import {mount,completed,rememberFileZoom,localZoomStore} from '../../../packages/workspace/native-header.mjs';
import {executeRibbonAction} from '../../../packages/workspace/ribbon-actions.mjs';
let panelMessage = value=>value;
export function localize() {
  panelMessage=bindPanelLanguage(document,'#bar,#bar [aria-label],#picker,#picker button,#picker > label,#picker input,#files,#files option[value=""],#file-settings label,#quick-menu,#quick-menu .caption,#confirm label,#confirm option,#confirm button,#notice,#reviews');
}
export function editorEvent(ports,type,message,reply){return routeEditorEvent(ports,type,message,reply)}
export function translateStatus(value){return panelMessage(value)}
export function install({active,save,copy,newFile,closeFile,call,link,frameCommand,report,update}) {
  const host=document.getElementById('office-chrome'),bar=document.getElementById('bar');
  const canvas=()=>document.querySelector('#editor-root iframe')?.contentDocument||document;
  const routes=hostInteractions({openPanelFile:newFile});
  const tabs=mountFileTabs(host,{
    icon:fileTabIcon,report,
    activate:file=>routes.openFile(file.id,file.mode),
    async close(file,next,current){if(current){if(next)await routes.openFile(next.id,next.mode);else await closeFile();}}
  });
  let auto=false;
  const header=mount(host,{suite:'document',report,release:{current:OFFICE_VERSION,...update},async run(key){
    const file=active();
    if(key==='save'){auto=false;return save()}
    if(key==='copy')return copy();
    if(key==='reveal'||key==='copyFeedbackEmail')return call('panel_file_action',{id:file.id,action:key});
    if(key==='website')return link('https://officesdk.com/');
    if(['docx','xlsx','pptx'].includes(key))return tabs.queue(async()=>routes.openFile((await call('panel_file_action',{id:file.id,action:key})).path));
    if(key==='print'&&file.suite==='sheet')return executeRibbonAction(canvas(),'sheet','print');
    return frameCommand(key);
  }});
  function refresh(){const file=active();host.hidden=!file;bar.hidden=!!file;header.setSuite(file?.suite);header.state(file?.dirty?'dirty':auto?'auto':'manual',!!file,file?.mode==='edit')}
  async function leave(){if(active()?.dirty&&active()?.mode==='edit'){auto=true;await save();refresh()}}
  document.addEventListener('visibilitychange',()=>{if(document.hidden)void leave().catch(report)});
  refresh();
  return {refresh,leave,ready(){auto=false;refresh();const file=active(),d=canvas(),store=localZoomStore(window,file.path);const name=file.name||file.path.split(/[\\/]/).pop();document.title=name;tabs.opened({id:file.path,name,mode:file.mode});void rememberFileZoom(d,file.suite,store.read(),v=>store.write(v));},complete(){return completed(canvas(),active().suite)}};
}

export function opening(name,creating,open,reveal,report) {
  if (!creating) return delivery(name,open,reveal,report);
  const container=document.getElementById('file-card');
  if(container.redrawCard)document.removeEventListener('office-language-changed',container.redrawCard);
  const button=document.createElement('button');
  const refresh=()=>{button.textContent= /^zh/i.test(document.documentElement.lang)?'打开编辑器':'Open editor'};
  container.redrawCard=refresh;
  document.addEventListener('office-language-changed',refresh);
  refresh();
  button.type='button';
  button.onclick=()=>Promise.resolve().then(open).catch(report);
  container.replaceChildren(button);
}

export function delivery(name,open,reveal,report) {
  const container=document.getElementById('file-card');
  function render() {
    container.replaceChildren();
    showDeliveryStrips([{name}],{container,open,reveal,report,keepCard:true});
  }
  if(container.redrawCard)document.removeEventListener('office-language-changed',container.redrawCard);
  container.redrawCard=render;
  document.addEventListener('office-language-changed',render);
  render();
}

// A background panel may have its timers throttled by the desktop. Animations can
// use a short part of the MCP call, but must never delay the rest of the write.
export function liveMotion(doc) {
  let until = 0;
  function animate() {
    return !doc.hidden && performance.now() < until && !doc.defaultView.matchMedia('(prefers-reduced-motion: reduce)').matches;
  }
  return {
    begin() { until = performance.now() + 2500; },
    animate,
    wait(ms) {
      if (!animate() || ms <= 0) return Promise.resolve();
      return new Promise(resolve => setTimeout(resolve, Math.min(ms, Math.max(0, until - performance.now()))));
    }
  };
}

// Sheet can issue calculated changes after the edit promise settles. A host dirty event
// alone cannot distinguish those from a user's unsaved work in the same view.
export function watchEditorInput(doc, note) {
  const events = new doc.defaultView.AbortController();
  const root = doc.getElementById('editor-root');
  for (const name of ['beforeinput','compositionstart','paste','drop','keydown','pointerdown']) {
    root?.addEventListener(name, event => { if (event.isTrusted) note(); },
      {capture:true, passive:true, signal:events.signal});
  }
  return () => events.abort();
}
export {retryWriterImport} from './initial-import.mjs';
