import {deliveryCardMode} from './host-interactions.mjs';
import {officeLabelsFor} from './ui-locale.mjs';
import {cardFileIcons} from './card-file-icons.mjs';
import {compactCardStyle,deliveryMotion,focusGlyph,folderViewBox} from './delivery-theme.mjs';
import {fileActionPaths} from './file-actions.mjs';

export function showDeliveryStrips(files,{open,reveal,resize,report,decorate,keepCard=false,container,focusWorkspace,reservedSpace=false}) {
  const mode=deliveryCardMode(files.length,typeof decorate === 'function',true,reservedSpace);
  if(mode==='pending')return;
  const labels=officeLabelsFor(document);
  if(!document.getElementById('office-delivery-style')){
    const style=document.createElement('style');
    style.id='office-delivery-style';
    style.textContent=compactCardStyle+deliveryMotion;
    document.head.append(style);
  }
  const nav=document.createElement('nav');
  nav.dataset.officeDelivery='';
  nav.setAttribute('aria-label',labels.files);
  nav.style.cssText='display:grid;gap:5px;padding:4px 0;width:min(100%,422px)';
  const bind=(button,action)=>{button.onclick=async()=>{
    button.disabled=true;
    try{await action()}catch(error){report(error)}finally{button.disabled=false}
  }};
  for(const file of files){
    const icon=cardFileIcons[file.name.split('.').pop().toLowerCase()];
    if(!icon)continue;
    const row=document.createElement('div'),primary=document.createElement('button'),folder=document.createElement('button');
    row.className='office-card-bar office-delivery-strip office-delivery-motion';
    primary.type=folder.type='button';primary.className='office-card-open';folder.className='office-card-folder';
    const copy=document.createElement('span');
    const focus=typeof focusWorkspace==='function' ? document.createElement('button') : null;
    const img=document.createElement('img'),label=document.createElement('span'),hint=document.createElement('span');
    img.src=icon;img.alt='';label.className='office-card-name';label.textContent=file.name;
    hint.className='office-card-hint';hint.textContent=labels.preview;hint.setAttribute('aria-hidden','true');
    primary.setAttribute('aria-label',file.name+' · '+hint.textContent);copy.className='office-card-copy';copy.append(label,hint);primary.append(img,copy);
    folder.title=labels.reveal;folder.setAttribute('aria-label',folder.title+' · '+file.name);
    folder.innerHTML='<svg viewBox="'+folderViewBox+'" aria-hidden="true"><path d="'+fileActionPaths.reveal+'"/></svg>';
    bind(primary,async()=>{await open(file,false);if(!keepCard)nav.remove()});
    bind(folder,()=>reveal(file));
    row.append(primary);
    if(focus){
      focus.type='button';focus.className='office-card-focus';focus.title=labels.focus;
      focus.setAttribute('aria-label',focus.title+' · '+file.name);
      focus.innerHTML='<svg viewBox="'+focusGlyph.viewBox+'" aria-hidden="true"><path d="'+focusGlyph.path+'"/></svg>';
      bind(focus,async()=>{
        try{await focusWorkspace(file)}catch(error){
          if(error?.name==='NotAllowedError'||error?.code===-32601)nav.querySelectorAll('.office-card-focus').forEach(button=>button.remove());
          throw error;
        }
      });
      row.append(focus);
    }
    row.append(folder);
    nav.append(mode==='expanded' ? decorate({file,row,focus,primary}) : row);
  }
  if(container)container.append(nav);else document.body.prepend(nav);
  const size=()=>resize(Math.ceil(nav.getBoundingClientRect().height));
  if(resize){size();if(keepCard)new ResizeObserver(size).observe(nav)}
}
