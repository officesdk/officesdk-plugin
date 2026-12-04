import * as React from 'react';
import {createRoot} from 'react-dom/client';
import {createChangeRail as createRailComponent} from './change-rail.mjs';
import {railStyles} from './rail-styles.mjs';

import {PROMPT_CSS} from '../core/src/browser/prompt-style.mjs';

const ChangeRail = createRailComponent(React);

// Records and mutations stay in the editor instance that produced these events.
export function createChangeRail(element, frame, fileKey, agent, {nonce, sessionId = fileKey} = {}) {
  const doc = element.ownerDocument;
  if (!doc.head.querySelector('style[data-officesdk-rail]')) {
    const style = doc.createElement('style');
    style.setAttribute('data-officesdk-rail', '');
    if(nonce)style.nonce=nonce;
    style.textContent = railStyles + PROMPT_CSS;
    doc.head.appendChild(style);
  }
  const root = createRoot(element);
  const controller = {
    source: {sessionId, path: fileKey},
    frame, agent, state: {},
    set(patch) {
      Object.assign(this.state, patch);
      root.render(React.createElement(ChangeRail, {
        controller, records: this.state.changes, revealed: this.state.revealedChange,
        anchors: this.state.changeAnchors, en: !/^zh/i.test(doc.documentElement.lang||navigator.language)
      }));
    }
  };
  return {
    dispose(){root.unmount()},
    reset() {
      controller.state = {};
      root.render(null);
    },
    receive(message) {
      const patch = {};
      const changes = message.draftState?.changes ?? message.restoredChanges;
      if (Array.isArray(changes)) patch.changes = changes;
      if (typeof message.reviewSaveFailed === 'boolean') patch.reviewSaveFailed = message.reviewSaveFailed;
      if (message.changeAnchors?.height > 0) patch.changeAnchors = message.changeAnchors;
      if (message.revealChange === null || typeof message.revealChange === 'string')
        patch.revealedChange = {id: message.revealChange};
      if (Object.keys(patch).length) controller.set(patch);
    }
  };
}

// Only allocate a review surface when this editor reports a change.
export function editorReviewPort(frame, fileKey, agent, options) {
  let element, rail, observer;
  function place() {
    const rect=frame.getBoundingClientRect();
    Object.assign(element.style,{top:rect.top+'px',right:Math.max(0,frame.ownerDocument.documentElement.clientWidth-rect.right)+'px',height:rect.height+'px'});
  }
  function receive(message) {
    const changes=message.draftState?.changes ?? message.restoredChanges;
    if(!rail && !changes?.length && !message.reviewSaveFailed)return;
    if(!rail) {
      element=frame.ownerDocument.createElement('div');
      element.style.cssText='position:fixed;z-index:4;display:flex;justify-content:flex-end;pointer-events:none';
      frame.ownerDocument.body.append(element);
      rail=createChangeRail(element,frame,fileKey,agent,options);
      const style=frame.ownerDocument.createElement('style');
      if(options?.nonce)style.nonce=options.nonce;
      style.textContent='.office-review-overlay>.office-change-rail{width:clamp(150px,24vw,280px);pointer-events:auto}.office-review-overlay>.office-change-rail[data-collapsed=true]{width:36px}';
      element.className='office-review-overlay';element.before(style);
      const view=frame.ownerDocument.defaultView;
      observer=new ResizeObserver(place);observer.observe(frame);
      view.addEventListener('resize',place);view.addEventListener('scroll',place,true);
      view.addEventListener('pagehide',()=>{observer.disconnect();view.removeEventListener('resize',place);view.removeEventListener('scroll',place,true);rail.dispose();element.remove();style.remove()},{once:true});
    }
    place();rail.receive(message);
  }
  return receive;
}
