import {graphiteIcon} from './compact-ui.mjs';

// Scope the preview tokens to the DSH surface. File cards, the focus composer and
// the native Office ribbon keep their own geometry and interaction states.
export const compactStyle = `
.sbp,.os-panel{--os-edge:light-dark(#d9dfe7,#464b54);--os-paper:light-dark(#fff,#27292c);--os-text:light-dark(#20252d,#ebedf0);--os-dim:light-dark(#566071,#bbc2cc);--os-hover:light-dark(#eef1f5,#393d43);--os-fg:light-dark(#41464b,#e0e4e8);--os-wash:light-dark(#f0f3f7,#34373d);--os-focus:light-dark(#41464b,#dbe1e7)}
.sbp :is(#office-toolbar,.sbp-bar):has([data-office-command=more]){column-gap:4px}
.sbp :is(#office-toolbar,.sbp-bar) [data-office-command]:not([aria-disabled=true]){--file-ink:light-dark(#41464b,#d5d8dc);--file-focus:var(--os-focus)}
.sbp :is(#office-toolbar,.sbp-bar) [data-office-save-state]{margin-inline-start:4px}
/* The shared header styles also match by #office-toolbar. Match their specificity
   only on DSH tabs. A 28px target adds one pixel on each side of the SVG. */
.sbp :is(#office-toolbar,.sbp-bar) [data-office-command=website] img{opacity:1;filter:none;width:18px;height:18px;padding:0}
.sbp :is(#office-toolbar,.sbp-bar) button[data-office-command]:not([hidden]){width:28px;min-width:28px;max-width:28px;flex-basis:28px;height:28px}
/* Leave the drag strip intact. Only the active Office pane yields six pixels. */
[data-dockkit-pane-body]:has(.sbp[data-shimo-actions]){margin-block-start:6px}
/* 5px inset + 14px centre - 6px half-stroke length = 13px, the ink edge of 开. */
:has(> [data-textpreview-path]):has(.sbp[data-shimo-actions]){padding-inline-start:5px}
.sbp :is(#office-toolbar,.sbp-bar) [data-office-command=more] svg{stroke-linecap:butt}
.sbp .sbp-pop.os-panel.sbp-save-as{padding-block:17px}
body[data-ds-dark-theme] .sbp :is(#office-toolbar,.sbp-bar) [data-office-command=website] img{filter:invert(1) brightness(1.25)}
.sbp .sbp-pop.sbp-menu.office-file-menu{padding:5px;border-radius:10px;border:1px solid var(--os-edge);box-shadow:0 6px 22px #12192714,0 2px 4px #12192708;background:var(--os-paper)}
.sbp .sbp-menu.office-file-menu .sbp-item{min-height:30px;border-radius:6px;color:var(--os-text);font-size:13px}
.sbp .sbp-menu.office-file-menu .sbp-item:not([aria-disabled=true]):is(:hover,:focus,:active){color:var(--os-text);background:var(--os-hover)}
.sbp .sbp-menu.office-file-menu .sbp-item[aria-disabled=true]{color:var(--os-dim)}
.os-panel,.sbp .sbp-pop.os-panel{color-scheme:var(--office-scheme,light);display:grid;grid-template-columns:minmax(0,1fr);gap:14px;white-space:normal;box-sizing:border-box;width:418px;max-width:calc(100% - 24px);max-height:calc(100% - 24px);overflow:auto;padding:18px 20px;color:var(--os-text);background:var(--os-paper);border:1px solid var(--os-edge);border-radius:11px;box-shadow:0 4px 14px #1522350d,0 1px 3px #1522350a;font:400 13px/19px -apple-system,BlinkMacSystemFont,"PingFang SC",system-ui,sans-serif;overflow-wrap:anywhere}
.sbp .sbp-pop.os-panel{max-width:calc(100vw - 16px);max-height:calc(100dvh - 16px)}
.os-panel *{box-sizing:border-box}
.os-panel h3,.os-panel p,.os-panel ul{margin:0;padding:0}
.os-panel h3{font:560 18px/24px -apple-system,BlinkMacSystemFont,"PingFang SC",system-ui,sans-serif;letter-spacing:0;color:inherit}
.os-panel p{font-size:13px;line-height:20px;color:var(--os-dim)}
.os-panel small{display:block;font-size:12px;line-height:17px;color:var(--os-dim)}
.os-panel .os-heading,.os-panel .os-draft,.os-panel .sbp-update-head,.os-panel .os-file-line{display:flex;align-items:center;min-width:0;gap:10px}
.os-panel .os-heading{justify-content:space-between}
.os-panel .os-close{display:grid;place-items:center;flex:none;width:28px;height:28px;padding:0;border-radius:50%;border:none;background:transparent;color:var(--os-dim);font:400 20px/1 system-ui;cursor:pointer}
.os-panel .os-close:hover{background:var(--os-hover)}
.os-file-line{flex:1;min-height:32px}
.os-file-line img{width:26px;height:26px;flex:none;object-fit:contain}
.os-file-line>div,.os-toast>div{min-width:0}
.os-file-line strong,.os-file-line small,.os-toast small{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.os-panel .sbp-actions{display:flex;gap:6px;justify-content:flex-end;align-items:center;flex-wrap:wrap;margin-top:2px}
.os-panel .sbp-actions.os-split:not(:has(.os-preference))>.sbp-flat:first-child:not(:only-child){margin-right:auto}
.os-panel .sbp-actions .os-preference{margin-right:auto;order:-1;font-size:12px}
.os-panel .sbp-btn,.sbp .sbp-pop.os-panel .sbp-btn,.sbp .sbp-status .sbp-btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;min-width:62px;max-width:100%;min-height:32px;height:auto;padding:6px 14px;border:1px solid var(--os-edge);border-radius:999px;cursor:pointer;white-space:normal;background:none;color:var(--os-fg);font:520 13px/18px -apple-system,BlinkMacSystemFont,"PingFang SC",system-ui,sans-serif}
.os-panel .sbp-btn.sbp-flat,.sbp .sbp-pop.os-panel .sbp-btn.sbp-flat{min-width:52px;padding-inline:10px;border-color:transparent}
.os-panel .sbp-btn:hover:not(:disabled),.sbp .sbp-pop.os-panel .sbp-btn:hover:not(:disabled){background:var(--os-hover)}
.os-panel .sbp-btn.sbp-primary,.sbp .sbp-pop.os-panel .sbp-btn.sbp-primary,.sbp .sbp-status .sbp-btn.sbp-primary{border-color:light-dark(transparent,#666c72);background:#41464b;color:white;padding-inline:18px}
.os-panel .sbp-btn.sbp-primary:hover:not(:disabled),.sbp .sbp-pop.os-panel .sbp-btn.sbp-primary:hover:not(:disabled),.sbp .sbp-status .sbp-btn.sbp-primary:hover:enabled{background:#303438}
.os-panel .sbp-btn.os-danger,.sbp .sbp-pop.os-panel .sbp-btn.os-danger{background:light-dark(#b42318,#ffaaa2);color:light-dark(white,#511216);border-color:transparent}
.os-panel .sbp-btn.os-danger:hover:enabled,.sbp .sbp-pop.os-panel .sbp-btn.os-danger:hover:enabled{background:light-dark(#9f1910,#ffc3bd)}
.os-panel .sbp-btn:disabled,.sbp .sbp-pop.os-panel .sbp-btn:disabled{background:var(--os-wash);color:var(--os-dim);border-color:transparent;cursor:default}
.sbp .sbp-pop.os-panel button:focus-visible,.os-panel button:focus-visible,.os-panel .os-changes:focus{outline:2px solid var(--os-focus);outline-offset:2px}
.os-panel .os-name-field{margin-top:0;min-width:0}
.os-panel .sbp-field{display:flex;position:relative;min-width:0;gap:8px;height:40px;padding:0 12px;border:1px solid var(--os-edge);border-radius:6px;align-items:center}
.os-panel .sbp-field>span:first-child{position:absolute;left:8px;top:-10px;padding:0 4px;font-size:12px;line-height:18px;background:var(--os-paper);color:var(--os-dim)}
.sbp .os-panel .sbp-field input{flex:1;width:0;min-width:0;height:36px;font:400 14px/21px system-ui;padding:0;border:none;outline:none;box-shadow:none;background:none;color:inherit}
.os-panel .sbp-field:focus-within{border-color:var(--os-focus);box-shadow:inset 0 0 0 1px var(--os-focus)}
.os-panel .sbp-field:has([aria-invalid=true]){--os-focus:light-dark(#b42318,#ffaaa2);border-color:var(--os-focus)}
.os-panel .sbp-field:has([aria-invalid=true])>span:first-child{color:var(--os-focus)}
.os-panel .sbp-quiet{color:var(--os-dim)}
.os-panel .sbp-problem{padding:4px 2px 0;min-height:21px;font:400 12px/17px system-ui;color:light-dark(#b42318,#ffaaa2)}
.os-location{margin-top:-6px;display:grid;gap:5px;min-width:0;font:500 12px/18px system-ui;color:var(--os-dim)}
.os-panel .os-folder{margin:0;display:flex;gap:8px;align-items:center;min-height:36px;width:100%;min-width:0;padding:0 11px;background:transparent;border:1px solid var(--os-edge);color:var(--os-text);border-radius:6px;font:400 13px/19px system-ui}
.os-panel button.os-folder{cursor:pointer}
.os-panel button.os-folder:hover{background:var(--os-hover)}
.os-folder svg{flex:none}
.os-folder .sbp-where{flex:1;text-align:left;direction:rtl;unicode-bidi:plaintext}
.sbp .sbp-save-as .sbp-actions .sbp-btn.sbp-primary{min-width:72px}
.os-panel .sbp-update-head{padding-bottom:13px;border-bottom:1px solid var(--os-edge)}
.os-panel .sbp-update-head h3{flex:1;min-width:0}
.os-panel .sbp-update-head time{flex:none;color:var(--os-dim);font-size:12px;font-variant-numeric:tabular-nums}
.os-panel ul.os-notes{padding-left:17px;color:var(--os-dim);line-height:20px;list-style:disc}
.os-panel .os-notes li+li{margin-top:6px}
.os-panel .os-warning{padding:8px 12px;border-radius:7px;background:light-dark(#fff3de,#463b2c);color:light-dark(#825000,#ffd28a)}
.os-panel.os-proposal,.os-panel.os-overlay,.os-panel.os-toast{position:absolute;z-index:20;inset-inline-end:12px;top:12px}
.os-panel.os-proposal{top:auto;bottom:12px;width:430px}
.os-panel.os-inline{position:static;width:100%;max-width:100%;max-height:none;box-shadow:none}
.os-panel.os-toast{z-index:22;display:flex;align-items:center;justify-content:space-between;width:360px;padding:12px 14px}
.os-panel .os-changes{display:grid;gap:10px;overflow:auto;max-height:220px;background:var(--os-wash);border-radius:7px;padding:10px 12px}
.os-changes>div{display:grid;gap:4px}
.os-changes del,.os-changes ins{white-space:pre-wrap;overflow-wrap:anywhere}
.os-changes del{color:light-dark(#b42318,#ffa6a0)}
.os-changes ins{color:light-dark(#067647,#8ee3b7);text-decoration:none}
[data-shimo-document]{container:os-editor / inline-size}
[data-shimo-document] .office-change-rail:not([data-collapsed=true]){width:clamp(260px,26%,280px)}
@container os-editor (max-width:819px){[data-shimo-document] .office-change-rail:not([data-collapsed=true]){width:clamp(164px,30%,246px)}}
@container os-editor (max-width:499px){[data-shimo-document] .office-change-rail:not([data-collapsed=true]){position:absolute;inset:0 0 0 auto;width:min(280px,calc(100% - 48px));z-index:12;box-shadow:-3px 0 12px #0001}}
.office-change-rail .office-change{--card-action:28px}
.office-change-rail .office-change-meta{padding-right:60px;margin:0}
.office-change-rail .office-change-body{gap:6px;line-height:20px}
.office-change-rail .office-change-body del{margin-inline-start:20px;color:light-dark(#6c7480,#b6bdc8)}
.office-change-rail .office-replacement{gap:5px}
.office-change-rail .office-change-actions{gap:4px}
.office-change-rail .office-change-actions button svg{width:15px;height:15px}
.office-change-rail .office-change-actions button,.office-change-rail .office-replacement svg,.office-change-rail .office-rail-toggle{color:light-dark(#41464b,#bbc2cc)}
.office-change-rail .office-change-meta img{content:url("${graphiteIcon}");filter:none}
body[data-ds-dark-theme] .office-change-rail .office-change-meta img,body[data-ds-dark-theme] .os-panel .sbp-update-head img{filter:invert(1) brightness(1.25)}
body[data-ds-dark-theme] .office-change-rail .office-change-body del{color:#b6bdc8}
@media(max-width:440px){.sbp .sbp-pop.os-panel,.os-panel{padding:16px 14px}.os-panel .sbp-update-head{gap:6px}.os-panel .sbp-update-head h3{font-size:15px}.os-panel .sbp-update-head time{font-size:11px}.sbp :is(#office-toolbar,.sbp-bar):has([data-office-command=more]){column-gap:1px}}
`;
