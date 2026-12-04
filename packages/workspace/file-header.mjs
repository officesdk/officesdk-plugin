import {workspaceSurfaces} from './workspace-appearance.mjs';
import {cardFileIcons} from './card-file-icons.mjs';
import {fileActionPaths,fileIconMetrics} from './file-actions.mjs';
import { officeIcon, officeWebsite } from '../core/src/browser/office-brand.mjs';

export const websiteLink = `<a id="officeWebsite" data-office-command="website" href="${officeWebsite}" target="_blank" rel="noopener noreferrer" aria-label="OfficeSDK 官网"><img src="${officeIcon}" alt="" width="16" height="16"><span>OfficeSDK</span></a>`;
// The desktop hosts place these controls in different DOM trees, including a shadow root.
const command = ':is(header,#office-toolbar,.sbp-bar) [data-office-command]';
export const websiteStyle = `
${command} {
  --file-ink:light-dark(#61666b,#b8bdc4); --file-hover:light-dark(#ebedf0,#383c43);
  --file-pressed:light-dark(#dadee3,#494d54); --file-focus:light-dark(#0067c0,#78b6f6);
  box-sizing:border-box; color:var(--file-ink); background-color:transparent;
  border-radius:5px; cursor:pointer;
}
${command} svg { display:block; width:${fileIconMetrics.size}px; height:${fileIconMetrics.size}px; margin:auto; fill:none; stroke:currentColor;
  stroke-width:${fileIconMetrics.stroke}; stroke-linecap:round; stroke-linejoin:round; pointer-events:none }
${command}[data-office-command="more"] svg { fill:none; stroke:currentColor }
${command}:is(:disabled,[aria-disabled="true"]) { color:light-dark(#a6aab0,#7f838a); opacity:1; cursor:default }
${command}:not(:disabled,[aria-disabled="true"]):is(:hover,:focus-visible) {background-color:var(--file-hover)}
${command}:not(:disabled,[aria-disabled="true"]):is(:active,[aria-expanded="true"]) {background-color:var(--file-pressed)}
${command}:focus-visible {outline:2px solid var(--file-focus); outline-offset:-2px}
${command}[data-look="saved"]:not(:disabled,[aria-disabled="true"]) {color:var(--file-ink)}
${command}[data-look="saved"]:not(:hover,:active,:focus-visible) {background-color:transparent}
${command}[data-office-command="website"] {
  display:inline-flex; align-items:center; justify-content:center; flex:0 0 auto; gap:5px;
  height:24px; width:auto; padding:0 5px; margin-inline-start:3px; white-space:nowrap;
  text-decoration:none; user-select:none; font:12px/20px system-ui,sans-serif;
}
${command}[data-office-command="website"]:any-link,
${command}[data-office-command="website"] span {text-decoration:none;color:var(--file-ink)}
${command}[data-office-command="website"] img {display:block; width:16px; height:16px; flex:none; box-sizing:border-box; padding:1px; border-radius:50%;opacity:.64;
  box-shadow:0 0 0 1px light-dark(transparent,#ffffff4a)}

${command}[data-office-command="website"] span {display:block; line-height:16px; text-box:trim-both cap alphabetic}
@media screen {
  :host-context(html[data-office-theme=dark]) #officeWebsite img {filter:invert(1);opacity:.86}
  :host-context(html[data-office-theme=dark]) [data-office-command] {color:var(--office-secondary,#bac1ca)}
}
/* 5.6px + (26px - 16px)/2 + (3 - .9) * 16/24 aligns the visible menu stroke with Home at 12px. */
:is(header,#office-toolbar):has(#officeWebsite),:has(> [data-textpreview-path]):has(.sbp) {padding-inline-start:5.6px}
${command}[data-office-command="more"] {box-sizing:border-box;display:inline-grid;place-items:center;width:26px;min-width:26px;height:26px;flex:0 0 26px;padding:0;border:0}
header:has(#officeWebsite) .file-info {order:1;min-width:0;flex:1;overflow:hidden}
header:has(#officeWebsite) .file-info :is(img,strong,.file-icon) {display:none}
header:has(#officeWebsite) #officeWebsite {order:3;margin-inline-start:auto}
:is(header,#office-toolbar,.sbp-bar) [data-office-save-state]{font:12px/18px system-ui,sans-serif;color:light-dark(#656b73,#bec3c9);white-space:nowrap;order:2;margin-inline-start:auto}
:is(header,#office-toolbar,.sbp-bar) [data-office-save-state="dirty"]{color:light-dark(#965b16,#efbd75)}
:is(header,#office-toolbar,.sbp-bar) [data-office-unsaved]{position:relative}
:is(header,#office-toolbar,.sbp-bar) [data-office-unsaved]::after{content:'';position:absolute;right:2px;top:2px;width:5px;height:5px;border-radius:50%;background:#c47c22}
#office-toolbar:has([data-office-save-state]) #officeWebsite.icon.brand{order:3;margin-inline-start:auto}
.sbp-bar [data-office-save-state]~.sbp-website{order:3;margin-inline-start:auto!important}
#office-toolbar #officeWebsite.icon.brand {margin-left:auto}
#office-toolbar :is(#suiteIcon,#nameEl,.divider) {display:none}

/* Each 26px button carries a 13.2px painted square. The 6.4px half-gap is shared by its two sides. */
:is(header,#office-toolbar,.sbp-bar):has([data-office-command=more]),header .actions:has([data-office-command=more]){column-gap:0}
${command}:is(button):not([hidden]){display:inline-grid;place-items:center;align-self:center;flex:0 0 26px;box-sizing:border-box;width:26px;min-width:26px;max-width:26px;height:26px;margin:0;padding:0;line-height:1;border:0}
:is(header,#office-toolbar,.sbp-bar) [data-office-save-state]{order:0;align-self:center;flex:none;margin:0;margin-inline-start:6.4px;padding:0;font:12px/16px system-ui,sans-serif;white-space:nowrap}
:is(header,#office-toolbar,.sbp-bar) [data-office-command=website],#office-toolbar:has([data-office-save-state]) #officeWebsite.icon.brand{margin-inline-start:auto}
`;

// Word and Excel supply 10px inside their first tab. PPT places its label at the start of the tabs.
export const ribbonInset = `
#editor-root .toolbar-ribbon-header:has(.toolbar-ribbon-header__tabs) { padding-inline-start:2px!important }
#editor-root .ppt-ribbon .ppt-tabs { padding-inline-start:12px!important }
/* Kit scrolls its tab list to the active command when a slide or object is selected. Keep the
   first two controls reachable while the rest of that list continues to scroll. */
#editor-root .toolbar-ribbon-header__tabs { --office-home-width:46px }
#editor-root .ppt-tabs { --office-home-width:36px }
html:lang(en) #editor-root .toolbar-ribbon-header__tabs { --office-home-width:58px }
html:lang(en) #editor-root .ppt-tabs { --office-home-width:48px }
html:lang(en) #editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav > button:first-of-type {
  width:var(--office-home-width);box-sizing:border-box;flex:none;
}
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav-scroll.is-overflowing .ui-tabs__nav > button:nth-of-type(-n+2) {
  position:sticky; z-index:2; background-color:var(--office-panel,Canvas);
}
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav-scroll.is-overflowing .ui-tabs__nav > button:first-of-type {
  inset-inline-start:0; width:var(--office-home-width); box-sizing:border-box; flex:none;
}
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav-scroll.is-overflowing .ui-tabs__nav > button:nth-of-type(2) { inset-inline-start:var(--office-home-width) }
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__scroll-button--left {
  left:auto; right:0;
}
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav-shell:has(.ui-tabs__scroll-button--right) .ui-tabs__scroll-button--left {
  right:var(--ui-tabs-scroll-button-size,24px);
}
#editor-root :is(.toolbar-ribbon-header__tabs,.ppt-tabs) .ui-tabs__nav-scroll.is-overflowing .ui-tabs__nav::after {
  content:""; flex:0 0 var(--ui-tabs-scroll-button-size,24px);
}
`;
const outlineIcon = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><path d="${fileActionPaths.outline}" fill="none" stroke="black" stroke-width="${fileIconMetrics.stroke}" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
const writerOutlineTab = `
@media screen {
  #editor-root .office-writer-outline[aria-expanded="false"] {
    --outline-surface:var(--office-panel,var(--writer-ui-surface-frame,light-dark(#fff,#25282d)));
    display:inline-flex; align-items:center; justify-content:center; gap:4px; font-weight:400;
    box-sizing:border-box; width:24px; min-height:58px; padding:6px 3px;
    color:light-dark(var(--writer-ui-text-tertiary,#8d9093),var(--office-secondary,#b6bbc4));
    background-color:var(--outline-surface); border-color:var(--office-divider,light-dark(#ececed,#454a50));
  }
  /* Vertical text maps inline-start to the top. The tab touches the physical left edge. */
  html[data-office-theme=dark] #editor-root .office-writer-outline[aria-expanded="false"] {
    border-left:0; border-top:1px solid var(--office-divider,#40444b);
  }
  #editor-root .office-writer-outline::before {
    content:""; width:14px; height:14px; flex:none; background-color:currentColor;
    mask:url("data:image/svg+xml,${encodeURIComponent(outlineIcon)}") center / contain no-repeat;
  }
  #editor-root .office-writer-outline[aria-expanded="false"]:hover {
    background-color:color-mix(in srgb,var(--outline-surface) 94%,currentColor);
  }
}`;
// The PPT editor portals its automatic selection toolbar outside the slide canvas.
const pptSelectionToolbar = '.suite-context-toolbar.presentation-context-toolbar{display:none!important}';
export const fileHeaderRibbon = pptSelectionToolbar + workspaceSurfaces + ribbonInset + writerOutlineTab + '\n#editor-root .office-website-link { display:none!important }';

const fileSymbolRules = Object.entries(cardFileIcons).map(([key,uri]) =>
  `[data-file-menu-icon="${key}"]{background-image:url("${uri}")}`).join('\n');
const actionSymbolRules = ['copy','print','reveal','version','feedback'].map(key => {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><path d="${fileActionPaths[key]}" fill="none" stroke="black" stroke-width="${fileIconMetrics.stroke}" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
  return `[data-file-menu-icon="${key}"]{background-color:currentColor;mask:url("data:image/svg+xml,${encodeURIComponent(svg)}") center/16px no-repeat}`;
}).join('\n');
const popup = ':is(#menu,#quickMenu,#office-new-menu,.sbp-menu).office-file-menu';
export const fileMenuStyle = `
.office-file-menu[hidden],.office-file-menu button[hidden]{display:none!important}
${popup}{position:fixed;inset:auto;z-index:10000;display:grid;grid-template-columns:max-content;width:max-content;min-width:0;max-width:calc(100vw - 8px);box-sizing:border-box;margin:0;padding:4px;background:light-dark(#fff,#24272b);color:light-dark(#24272c,#eceff2);border:1px solid light-dark(#d9dde1,#454a51);border-radius:8px;box-shadow:0 4px 14px #14202d20;overflow:auto}
${popup} button[role=menuitem]{box-sizing:border-box;display:flex;align-items:center;justify-content:flex-start;gap:8px;white-space:nowrap;width:100%;height:32px;min-height:32px;margin:0;padding:0 10px;border:0;border-radius:5px;text-align:start;color:inherit;background:transparent;font:400 13px/1 system-ui,sans-serif;cursor:pointer}
${popup} .office-menu-label{display:block;font:inherit;line-height:18px;white-space:nowrap}
${popup} button[role=menuitem]::before{display:none}
${popup} button[role=menuitem]:is(:hover,:focus-visible){background:light-dark(#edf0f3,#363b41);color:inherit}
${popup} button[role=menuitem]:active{background:light-dark(#e0e4e9,#444a52)}
.office-feedback-address{position:fixed;z-index:10001;box-sizing:border-box;width:max-content;padding:3px;background:light-dark(#fff,#24272b);color:inherit;border:1px solid light-dark(#d9dde1,#454a51);border-radius:8px;box-shadow:0 4px 14px #14202d20}
${popup} .office-feedback-address button[role=menuitem]{position:relative;white-space:normal;overflow-wrap:anywhere;min-height:32px;height:auto;padding:7px 8px;line-height:18px}
.office-feedback-status{position:absolute;inset:0;display:grid;place-items:center;pointer-events:none}
.office-feedback-address[data-result] button>span:first-child{visibility:hidden}
${popup} button[aria-disabled=true],${popup} button:disabled{opacity:.5;cursor:default}
${popup} [role=separator]{height:1px;margin:3px 10px;background:light-dark(#d9dde1,#454a51)}
${popup} [data-file-menu-icon]{display:block;width:17px;height:17px;flex:none;background-size:17px;background-position:center;background-repeat:no-repeat;color:light-dark(#666d76,#b4bbc3)}
.office-update-panel{position:fixed;inset:auto;z-index:10002;box-sizing:border-box;max-width:calc(100vw - 8px);padding:10px 12px;color:light-dark(#292c30,#eceff2);background:light-dark(#fff,#24272b);border:1px solid light-dark(#d9dde1,#454a51);border-radius:8px;box-shadow:0 4px 14px #14202d20;font:13px/1.5 system-ui,sans-serif;text-align:start}
.office-update-panel[hidden],[data-office-command][hidden]{display:none!important}
.office-update-panel{width:230px}.office-update-panel p:empty{display:none}.office-update-panel button{display:block;margin-top:8px}
[data-office-command=update]::after{content:'';position:absolute;inset:2px 2px auto auto;width:5px;height:5px;border-radius:50%;background:#3376da}
[data-office-command=update]{position:relative}

${popup} [data-file-menu-icon]{position:relative;top:.25px}
${popup} :is([data-file-menu-icon=docx],[data-file-menu-icon=xlsx],[data-file-menu-icon=pptx]){top:0}
${popup} [data-file-menu-icon=feedback]{top:0}
${popup} button[data-office-version]{opacity:1;cursor:default}
${popup} button[data-office-version]:is(:hover,:active){background:transparent}
${fileSymbolRules}
${actionSymbolRules}
`;
