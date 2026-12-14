import {WORK_BORDER_CSS} from '../core/src/browser/work-border.mjs';
const darkRail = ':is(html[data-office-theme=dark],body[data-ds-dark-theme]) .office-change-rail';
export const railStyles = `
.office-change-rail{color-scheme:light;color:#25292e;background:#fff;font:13px/1.5 -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif;box-sizing:border-box}
.office-change-rail{width:clamp(150px,26%,280px);container:office-changes / inline-size;flex:none;min-height:0;display:flex;flex-direction:column;border-left:1px solid #e0e3e7}
.office-change-rail header{box-sizing:border-box;display:flex;flex:none;height:36px;justify-content:space-between;align-items:center;padding:0 6px 0 14px;border-bottom:0;box-shadow:inset 0 -1px #ececed}
.office-change-rail[data-collapsed=true]{width:36px}
.office-change-rail[data-collapsed=true] header{padding:0;justify-content:center}
.office-accept-batch{margin-left:auto;font:inherit;font-size:12px;cursor:pointer;color:inherit;background:transparent;border:0;padding:4px;white-space:nowrap}
.office-accept-batch:disabled{opacity:.5;cursor:default}
.office-accept-batch:is(:hover,:focus-visible){text-decoration:underline}
@container office-changes (max-width:183px){.office-change-rail header:has(.office-accept-batch) strong{display:none}}
.office-rail-toggle{position:relative;display:grid;place-items:center;flex:none;width:28px;height:28px;padding:0;border:0;border-radius:6px;color:#535961;background:transparent;cursor:pointer}
.office-rail-toggle:is(:hover,:focus-visible){background:#f1f2f4}
.office-rail-dot{position:absolute;right:3px;top:3px;width:6px;height:6px;border-radius:50%;background:#df4046;box-shadow:0 0 0 1px #fff;pointer-events:none}
.office-change-list{--rail-inset:10px;flex:1;min-height:0;overflow:auto;overflow-x:hidden;overflow-anchor:none;overscroll-behavior:contain}
.office-change-track{position:relative;min-height:100%}
.office-change-group{position:absolute;inset-inline:var(--rail-inset)}
.office-change{position:relative;margin:0;border:1px solid #e0e3e6;border-radius:13px;background:#fff;box-shadow:0 2px 8px #20242a07}
.office-change-group[data-stack=true] .office-stack-face{isolation:isolate;position:relative;overflow:clip;padding-bottom:6px}
.office-change-group[data-stack=true] .office-stack-face::before,.office-change-group[data-stack=true] .office-stack-face::after{content:'';position:absolute;inset:4px 4px 3px;z-index:-1;border:1px solid #dce0e4;border-radius:13px;background:#fff;pointer-events:none}
.office-change-group[data-stack=true] .office-stack-face::before{inset:8px 8px 0;background:#f7f8f9}
.office-stack-strip{position:relative;transform:translateX(var(--office-card-drag,0px))}
.office-stack-neighbor{position:absolute;top:0;width:100%;pointer-events:none}
.office-stack-neighbor[data-side="-1"]{right:100%}.office-stack-neighbor[data-side="1"]{left:100%}
.office-stack-face:hover .office-change .office-card-prompt{display:flex}
.office-change-group[data-stack=true] .office-change-body{touch-action:pan-y;user-select:none;cursor:grab}
.office-change-group[data-stack=true] .office-change-body:active{cursor:grabbing}
.office-change-group nav{display:flex;flex-wrap:wrap;justify-content:center;margin-top:2px}
.office-change-group nav button{display:grid;place-items:center;width:16px;height:20px;padding:0;border:0;border-radius:5px;background:transparent;color:#bcc2c8;cursor:pointer}
.office-change-group nav button::before{content:'';width:6px;height:6px;border-radius:50%;background:currentColor}
.office-change-group nav button[aria-current=true]{color:#353b41}
.office-change-group nav button:focus-visible{outline:1px solid currentColor}
@media(forced-colors:active){.office-change-group nav button::before{background:GrayText}.office-change-group nav button[aria-current=true]::before{background:Highlight}}
.office-change[data-active=true]{border-color:transparent;background:linear-gradient(white,white) padding-box,${WORK_BORDER_CSS} border-box}
@media(forced-colors:active){.office-change[data-active=true]{border-color:Highlight}}
.office-change{--card-inset:12px;--card-action:22px}
.office-change-body{display:grid;gap:5px;width:100%;box-sizing:border-box;padding:var(--card-inset);text-align:start;color:inherit;background:none;border:0;border-radius:inherit;font:inherit;font-weight:400;cursor:pointer;white-space:pre-wrap;overflow-wrap:anywhere}
.office-change-meta{display:flex;align-items:center;gap:6px;min-width:0;height:var(--card-action);padding-right:calc(var(--card-action) * 2);margin-bottom:3px;color:#686d74}
.office-change-meta img{flex:none}.office-change-meta time{font-size:11px;line-height:1;font-variant-numeric:tabular-nums}
.office-change-body del{color:#828991}
.office-diff-text{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;min-width:0}
.office-change[data-expanded=true] .office-diff-text{display:block;overflow:visible}
.office-replacement{display:flex;align-items:baseline;gap:6px}.office-replacement svg{align-self:flex-start;flex:none;margin-top:2px}
.office-change-actions{position:absolute;top:var(--card-inset);right:var(--card-inset);display:flex}
.office-change-actions button{display:grid;place-items:center;width:var(--card-action);height:var(--card-action);padding:0;border:0;border-radius:6px;background:transparent;color:#464b52;cursor:pointer}
.office-change-actions button:is(:hover,:focus-visible):enabled{background:#f0f1f3}
.office-change-actions button:disabled{opacity:.5;cursor:default}
.office-change .office-card-prompt{display:none;margin:0 var(--card-inset) var(--card-inset)}
@container office-changes (max-width:220px){
  .office-change-list{--rail-inset:6px}
  .office-change{--card-inset:9px}
  .office-change .office-card-prompt{gap:5px;padding-inline:10px 5px}
}
.office-change:hover .office-card-prompt,.office-change-rail[data-keyboard=true] .office-change:focus-within .office-card-prompt,.office-change:has(.office-change-body:focus-visible) .office-card-prompt{display:flex}
@media(hover:none){.office-change[data-active=true] .office-card-prompt{display:flex}}
.office-undo-confirm{display:flex;justify-content:center;align-items:center;gap:5px;padding:0 var(--card-inset) var(--card-inset);font-size:12px}
.office-undo-confirm button{font:inherit;border:0;border-radius:6px;padding:4px 8px;background:#f1f2f4;color:#333;cursor:pointer}
.office-undo-confirm button:last-child{background:#25292e;color:white}
.office-change-rail [role=alert]{padding:5px 10px;color:#a13f39}

${darkRail} {color-scheme:dark;--rail-card:#2c2f34;--rail-edge:#515861;--rail-ink:#ebedf0;--rail-muted:#b6bec8;background:#232528;color:var(--rail-ink);border-color:var(--rail-edge)}
${darkRail} header {background:transparent;box-shadow:inset 0 -1px var(--rail-edge)}
${darkRail} .office-change {background:var(--rail-card);border-color:var(--rail-edge);color:var(--rail-ink)}
${darkRail} .office-change[data-active=true] {border-color:transparent;background:linear-gradient(var(--rail-card),var(--rail-card)) padding-box,${WORK_BORDER_CSS} border-box}
${darkRail} .office-change-group[data-stack=true] .office-stack-face::after {background:#32353b;border-color:var(--rail-edge)}
${darkRail} .office-change-group[data-stack=true] .office-stack-face::before {background:#272a2e;border-color:var(--rail-edge)}
${darkRail} .office-change-body {color:var(--rail-ink);background:transparent}
${darkRail} .office-change-body:is(:hover,:focus-visible) {background:#ffffff0a}
${darkRail} :is(.office-change-meta,.office-change-body del,.office-change-actions button,.office-rail-toggle) {color:var(--rail-muted)}
${darkRail} .office-change-meta img {filter:invert(1)}
${darkRail} :is(.office-change-actions button:enabled,.office-rail-toggle):is(:hover,:focus-visible) {background:#444a52}
${darkRail} .office-undo-confirm button {background:#40464e;color:var(--rail-ink)}
${darkRail} .office-undo-confirm button:last-child {background:#dae2eb;color:#262b32}
${darkRail} [role=alert] {color:#ffacaa}
${darkRail} .office-change-group nav button {color:#818996;background:transparent}
${darkRail} .office-change-group nav button[aria-current=true] {color:#eef1f5}
${darkRail} .office-card-prompt {background:#24272c;border-color:var(--rail-edge)}
${darkRail} .office-card-prompt textarea {background:transparent;color:var(--rail-ink)}
${darkRail} .office-card-prompt textarea::placeholder {color:var(--rail-muted)}
${darkRail} .office-card-prompt .office-prompt-send {background:#dae2eb;color:#262b32}
${darkRail} .office-card-prompt .office-prompt-send:disabled {background:#41464e;color:#939da9}
`;
