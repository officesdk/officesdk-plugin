import {installFileToolbar,showFileSaveState} from './file-actions.mjs';
import {officeIcon} from '../core/src/browser/office-brand.mjs';
import {websiteLink,websiteStyle,fileMenuStyle} from './file-header.mjs';
import {clientFontPixels,applyCompletedView} from './completed-view.mjs';
import {rememberFileZoom,localZoomStore} from './file-zoom.mjs';
export {rememberFileZoom,localZoomStore};
export function completed(doc,suite){return applyCompletedView(doc,suite,clientFontPixels(doc))}
export function mount(element,{suite,run,report,release,nonce}) {
  const root=element.attachShadow({mode:'open'});
  const style=document.createElement('style');
  if(nonce)style.nonce=nonce;
  style.textContent=`:host{display:block;width:100%;min-width:0;box-sizing:border-box;flex:none;color-scheme:inherit;position:relative;z-index:12;font:13px system-ui}header{box-sizing:border-box;height:36px;display:flex;align-items:center;padding:0 8px;background:light-dark(#fff,#232529);border-bottom:1px solid light-dark(#ddd,#43474d)}[hidden]{display:none!important}`+websiteStyle+fileMenuStyle;
  root.append(style);
  const header=document.createElement('header');
  header.innerHTML='<button type="button" aria-label="保存" title="保存" id="save"></button><button type="button" id="more"></button>'+websiteLink+'<div id="menu" hidden></div>';
  // Use the canonical mark inline so embedded hosts can render it with a restrictive image policy.
  const logo = new DOMParser().parseFromString(atob(officeIcon.split(',')[1]), 'image/svg+xml').documentElement;
  logo.setAttribute('width','16');
  logo.setAttribute('height','16');
  logo.setAttribute('aria-hidden','true');
  logo.style.cssText='flex:none;padding:1px;box-sizing:border-box;stroke:none';
  logo.querySelector('circle').setAttribute('fill','currentColor');
  logo.querySelector('path').setAttribute('fill','Canvas');
  header.querySelector('#officeWebsite img').replaceWith(document.importNode(logo,true));
  root.append(header);
  const save=root.querySelector('#save');
  const update=installFileToolbar({save,more:root.querySelector('#more'),menu:root.querySelector('#menu'),action:run,report,release});
  save.onclick=()=>Promise.resolve().then(()=>run('save')).catch(report);
  root.querySelector('#officeWebsite').onclick=e=>{e.preventDefault();Promise.resolve().then(()=>run('website')).catch(report)};
  function state(type,ready=true,writable=true){save.disabled=!ready||!writable;update(suite,ready,writable);showFileSaveState(save,type);}
  state('manual',false);
  return {state,setSuite(next){suite=next}};
}
