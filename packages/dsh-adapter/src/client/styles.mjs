import {compactStyle} from './compact-style.mjs';
import {editorLoadingCss} from '../../../workspace/editor-loading.mjs';
import {cardFileIcons, nativeFileIconStyles} from './file-icons.mjs';
import {cardActionStyles, barGeometry, deliveryTokens, deliverySurface, deliveryMotion, compactCardStyle} from '../../../workspace/delivery-theme.mjs';
import {websiteStyle,fileMenuStyle} from '../../../workspace/file-header.mjs';
import {railStyles} from '../../../workspace/rail-styles.mjs';
import { PROMPT_CSS } from '../../../core/src/browser/prompt-style.mjs';
import { WORK_BORDER_CSS } from '../../../core/src/browser/work-border.mjs';

/**
 * The P area's stylesheet. Colors follow DSH's effective theme: DSH marks `body[data-ds-dark-theme]` from its theme
 * snapshot (its own "system" preference already resolved), so a theme switch only swaps CSS variables — nothing
 * re-renders and dirty state, visibility, focus and open popovers stay. Only when no DSH theme presenter runs
 * (`html` lacks `data-ds-theme-source`) does the system scheme decide. Values: design package v2.9 docs/01 §2.
 * The quoted-text popover inherits the same host theme as the conversation.
 */
const LIGHT = '--sbp-scheme:light;--sbp-icon:#3c4046;--sbp-disabled:#a6aab0;--sbp-hover:#0000000a;--sbp-pressed:#00000014;--sbp-open:#0000000f;--sbp-divider:#00000026;'
  + '--sbp-focus:#0067c0;--sbp-dirty:#9a6400;--sbp-spin-track:#00000026;--sbp-spin-head:#3c4046;--sbp-badge-ring:#ffffff;'
  + '--sbp-ok:#286243;--sbp-warn:#9a6400;--sbp-error:#c02d2e;--sbp-muted:#6b7178;--sbp-saved-text:#286243;--sbp-saved-bg:#e8f2eb;';
const DARK = '--sbp-scheme:dark;--sbp-icon:#d5d8dc;--sbp-disabled:#ffffff42;--sbp-hover:#ffffff18;--sbp-pressed:#ffffff30;--sbp-open:#ffffff18;--sbp-divider:#ffffff35;'
  + '--sbp-focus:#78b6f6;--sbp-dirty:#ffdb81;--sbp-spin-track:#ffffff40;--sbp-spin-head:#e4effc;--sbp-badge-ring:#262b31;'
  + '--sbp-ok:#9fd8b4;--sbp-warn:#ffdb81;--sbp-error:#ff9b94;--sbp-muted:#a9afb8;--sbp-saved-text:#e1efff;--sbp-saved-bg:#262b31;';
const nativeCard='[data-presented-file]:has(>button:is([title$=".docx" i],[title$=".xlsx" i],[title$=".pptx" i]))';
const cardSelector=`:is(.office-delivery-strip,${nativeCard})`;
const cardActions=`:is(.office-delivery-strip,${nativeCard} [data-office-card-actions])`;
const FONT = '-apple-system,BlinkMacSystemFont,"PingFang SC","Segoe UI",sans-serif';

// Parked and visible frames receive the same resolved appearance from editor-frame.mjs.
const DARK_SURFACES = `--office-scheme:dark;--office-focus-chat-border:none;--office-panel:#232528;--office-raised:#2c2e33;
  --office-hover:#373a40;--office-label:#ebedf0;--office-secondary:#bac1ca;--office-dim:#929aa4;
  --office-divider:#464b54;--office-link:#94c2ff;--office-error:#ffacaa;--office-warning:#ffd68f;
  --office-action:#ebedf0;--office-action-label:#202226;--office-logo:contrast(0) brightness(1.84);`;

export const CSS = `
:root{--office-scheme:light}
body[data-ds-dark-theme]{${DARK_SURFACES}}
@media(prefers-color-scheme:dark){:root:not([data-ds-theme-source]) body:not([data-ds-dark-theme]){${DARK_SURFACES}}}
.office-editor-frame,.office-focus-chat,.office-change-rail,.sbp,.sbs-panel,.sbs-dock{color-scheme:var(--office-scheme)}
.office-editor-frame{background:var(--office-panel,#fff)}
.office-change-meta img{filter:var(--office-logo,none)}

[data-plugin-detail] p:has(>code[data-plugin-name]) + p:has(~ .officesdk-package-description){display:none}
.officesdk-package-description{color:var(--dsw-alias-label-secondary);font-size:14px;line-height:22px;overflow-wrap:anywhere}
.officesdk-package-description p,.officesdk-package-description h4{margin:0}
.officesdk-package-description h4{margin-top:14px;font-size:inherit;line-height:inherit;font-weight:600}
.officesdk-package-description p+p{margin-top:14px}
/* Lexical's visible edit can precede the host's projected draft, particularly during IME input. */
[data-composer-seat] [data-composer-input]:is([data-composer-composing],:not(:empty):not(:has(*)),:has([data-lexical-text]:not(:empty),[data-lexical-decorator]),:has(>p:not(:empty)):not(:has(>p>*))) + [data-composer-placeholder]{visibility:hidden}
.office-edit-reference{display:block;max-width:100%;min-width:0;white-space:normal}
.office-edit-reference-target{display:flex;align-items:baseline;gap:6px;width:fit-content;max-width:100%;min-width:0;margin:0;padding:0;border:0;background:transparent;font:inherit;font-size:13px;line-height:1.5;text-align:start;cursor:pointer;color:var(--dsw-alias-link,#4778af)}
body[data-ds-dark-theme] .office-edit-reference-target{color:#93baff}
.office-focus-chat .office-edit-reference-target{color:#4778af}
.office-edit-reference-prefix{flex:none;color:var(--dsw-alias-label-secondary,#81868d)}
.office-focus-chat .office-edit-reference-prefix{color:#747a81}
.office-edit-reference-name{position:relative;display:block;min-width:0;overflow:hidden;white-space:nowrap}
.office-edit-reference-name>span:first-child{visibility:hidden}
.office-edit-reference-visible{position:absolute;inset:0}
.office-edit-reference-target:focus-visible{outline:1px solid currentColor;outline-offset:2px;border-radius:3px}
.office-edit-instruction{display:block;margin-block-start:4px;white-space:pre-wrap;overflow-wrap:anywhere}
.office-edit-reference-tip{color-scheme:var(--office-scheme);position:fixed;inset:auto;box-sizing:border-box;width:max-content;max-width:min(320px,calc(100vw - 16px));max-height:min(220px,45vh);margin:0;padding:8px 10px;overflow:auto;border:1px solid var(--office-divider,#dce0e5);border-radius:9px;box-shadow:0 3px 14px #17191e20;background:var(--office-raised,#fff);color:var(--office-label,#292d33);white-space:pre-wrap;overflow-wrap:anywhere;text-align:start;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}
.office-edit-reference-tip small{display:block;margin-bottom:2px;color:var(--office-secondary,#737982)}
.office-deck-chat{margin:6px 0 12px;color:inherit;font:inherit;min-width:0}
.office-deck-chat details{font-size:13px;color:var(--dsw-alias-label-secondary,#85878d)}
.office-deck-chat summary{display:flex;align-items:center;gap:7px;min-height:28px;width:fit-content;cursor:pointer;list-style:none}
.office-deck-chat summary::-webkit-details-marker{display:none}
.office-deck-chat details[open]>summary span[aria-hidden=true]{transform:rotate(180deg)}
.office-task-heading{border-bottom:1px solid var(--dsw-alias-border-l2,color-mix(in srgb,currentColor 16%,transparent));padding:0 0 8px;font-size:var(--dsh-content-font-size,14px);line-height:1.5;font-variant-numeric:tabular-nums}
.office-current-step{margin-top:5px}
.office-deck-chat .office-current-step>summary{max-width:100%;min-height:24px}
.office-current-label{white-space:nowrap;min-width:0;overflow:hidden;text-overflow:ellipsis}
.office-current-label{display:block;line-height:20px}
.office-step-chevron{display:block;align-self:center;flex:0 0 14px;transform-origin:center}
.office-current-step[open]>summary>.office-step-chevron{transform:rotate(180deg)}
.office-focus-run-status{margin-top:6px;color:#626770;font-size:12px;font-variant-numeric:tabular-nums}
.office-deck-chat ul{margin:3px 0 8px;padding-inline-start:20px;overflow-wrap:anywhere}
.office-deck-file{display:flex;gap:10px;align-items:center;width:100%;min-width:0;padding:12px;margin:8px 0 0;border:1px solid var(--dsw-alias-border,color-mix(in srgb,currentColor 15%,transparent));border-radius:12px;background:var(--dsw-alias-bg-layer-2,color-mix(in srgb,currentColor 5%,transparent));font:inherit;color:inherit;text-align:start;cursor:pointer}
.office-deck-file span:first-of-type{flex:1;overflow-wrap:anywhere}.office-deck-file span:last-child{opacity:.65}
.office-result-tail{display:contents}
${cardSelector}{${deliveryTokens}color-scheme:light}
body[data-ds-dark-theme] ${cardSelector}{color-scheme:dark}
@media(prefers-color-scheme:dark){:root:not([data-ds-theme-source]) body:not([data-ds-dark-theme]) ${cardSelector}{color-scheme:dark}}
${compactCardStyle}
${deliveryMotion}
.office-delivery-strip{margin-block:4px}
.office-result-file{display:flex;align-items:center;gap:12px;min-width:0;box-sizing:border-box;margin-top:4px;padding:10px 12px;border:1px solid var(--dsw-alias-border-l1);border-radius:var(--dsw-radius-lg,12px);background:var(--dsw-alias-card-fill);color:var(--dsw-alias-label-primary)}
.office-result-identity{display:flex;align-items:center;gap:10px;min-width:0;flex:1;border:0;background:transparent;color:inherit;padding:0;text-align:start;cursor:pointer;font:inherit}
.office-result-icon{display:grid;place-items:center;flex:none;width:40px;height:40px;background:var(--dsw-alias-card-tile-fill);border-radius:10px}
.office-result-description{display:grid;min-width:0;gap:2px}
.office-result-description strong,.office-result-description small{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.office-result-description strong{font-size:13px;font-weight:500;line-height:20px}
.office-result-description small{font-size:11px;line-height:16px;color:var(--dsw-alias-label-secondary)}
.office-result-actions{display:flex;align-items:stretch;flex:none;overflow:hidden;border:1px solid var(--dsw-alias-border-l1);border-radius:8px}
.office-result-actions button{display:inline-flex;align-items:center;justify-content:center;min-height:28px;padding:0 9px;border:0;background:transparent;color:inherit;font:inherit;font-size:12px;cursor:pointer}
.office-result-actions .office-result-more{padding:0 6px}
.office-result-actions button:hover{background:var(--dsw-alias-interactive-bg-hover)}
.office-result-actions button:focus-visible,.office-result-identity:focus-visible{outline:2px solid var(--dsw-focus-ring-color,currentColor);outline-offset:-2px}
[data-office-card-actions]{display:none}
${nativeCard}{${deliverySurface}${barGeometry}position:relative;width:min(400px,calc(100% - 6px));margin-inline:3px;container-type:inline-size;transition:transform 150ms ease-out;gap:9px}
${nativeCard} :is([data-presented-description],[data-open-target]){display:none}
${nativeCard}>span:not([data-office-card-actions]){box-sizing:border-box;flex:none;min-width:0;width:var(--office-card-title-size);height:var(--office-card-title-size);padding:0;border:0;border-radius:0;box-shadow:none;background:var(--office-delivery-image) center/contain no-repeat}
${nativeCard}>span:not([data-office-card-actions])>*{visibility:hidden}
${Object.entries(cardFileIcons).map(([ext,url])=>`${nativeCard}:has(>button[title$=".${ext}" i]){--office-delivery-image:url("${url}")}`).join('\n')}
${nativeCard} [data-office-card-actions]{display:inline-flex;align-items:center;flex:none;pointer-events:auto;position:relative;z-index:2}
${nativeCard}>button[title]{min-width:0;flex:1 1 0}
${nativeCard} [data-office-card-actions] button{display:grid;place-items:center;width:36px;height:36px;padding:0;border:0;color:inherit;border-radius:6px;background:transparent;cursor:pointer}
${cardActionStyles(cardActions)}
${nativeCard} [class$="_details"]{position:relative;top:var(--office-card-text-offset);align-self:center;min-width:0;display:grid;grid-template-columns:minmax(0,1fr);justify-content:start;align-items:center;gap:0;overflow:visible}
${nativeCard} [class$="_fileName"]{display:block;font:640 var(--office-card-title-size)/1.2 system-ui,sans-serif;color:inherit;transition:transform 150ms ease-out}
${nativeCard} [class$="_details"]::after{content:'在右侧工作区预览';position:absolute;top:50%;left:0;right:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;pointer-events:none;font:400 calc(var(--office-card-title-size)*.78)/1.2 system-ui,sans-serif;opacity:0;transform:translateY(.4em);transition:opacity 130ms ease-out,transform 150ms ease-out}
/* Center the two-line copy as one block on the document and action icons. */
${nativeCard}:is(:hover,:focus-within) [class$="_fileName"],.office-delivery-strip:is(:hover,:focus-within) .office-card-name{transform:translateY(-.5em)}
${nativeCard}:is(:hover,:focus-within) [class$="_details"]::after,.office-delivery-strip:is(:hover,:focus-within) .office-card-hint{opacity:.82;transform:translateY(.18em)}
:lang(en) ${nativeCard} [class$="_details"]::after{content:'Preview in the right workspace'}
@media(hover:hover) and (prefers-reduced-motion:no-preference){${nativeCard}:hover{transform:scale(1.012)}}
@media(prefers-reduced-motion:reduce){${nativeCard} [class$="_fileName"],${nativeCard} [class$="_details"]::after{transition:none}}
.office-focus-chat .office-deck-file{background:#f7f7f8;border-color:#e3e4e7;color:#25292e}
.office-focus-chat .office-deck-chat details{color:#626770}

.office-editor-pane{flex:1 1 0;min-width:0;height:100%;position:relative;overflow:hidden}
.office-focus-chat{color-scheme:light;color:#25292e;background:#fff;font:13px/1.5 -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif;box-sizing:border-box}
${railStyles}
.office-focus-chat{position:absolute;z-index:8;right:14px;width:min(390px,calc(100% - 28px));max-height:calc(100% - 100px);display:flex;flex-direction:column;border:var(--office-focus-chat-border,1px solid #dedfe2);border-radius:18px;corner-shape:round;box-shadow:0 6px 24px #25272a20,0 1px 3px #25272a0a;overflow:hidden}
.office-focus-chat[popover]{position:fixed;inset:auto 14px auto auto;margin:0;padding:0}
.office-focus-chat{interpolate-size:allow-keywords;height:auto;max-height:calc(100% - 88px);transform-origin:bottom right}
.office-focus-chat[data-expanded=true]{height:min(512px,calc(100% - 88px))}
@media(prefers-reduced-motion:no-preference){
  .office-focus-chat{transition:height 220ms cubic-bezier(.2,.75,.25,1),border-radius 220ms ease-out}
}
.office-chat-decision-list[hidden]{display:none}
.office-chat-head,.office-chat-compose button,.office-chat-compose textarea{font:inherit;color:inherit}
.office-chat-head{box-sizing:border-box;display:flex;flex:none;align-items:center;justify-content:space-between;gap:9px;padding:12px 14px;width:100%;background:transparent;border:0;border-bottom:1px solid #eceef1;border-radius:0;text-align:left;cursor:pointer}
.office-focus-chat .office-chat-status{color:#666d75;font-size:12px}.office-focus-chat .office-chat-error{color:#9e3435}
.office-chat-decision-list{min-height:0;max-height:85%;overflow:auto;overscroll-behavior:contain;flex:none}
.office-chat-decisions{--dsh-composer-side-clearance:0px;--dsh-chat-content-width:100%}
.office-chat-decisions [data-conversation-content],.office-chat-decisions [data-conversation-scroll],.office-chat-decisions [data-composer-seat]{height:auto;min-height:0;max-height:none;width:100%;margin:0;padding:0;position:static}
.office-chat-decisions [data-chain-overlay-fallback="conversation.composer"]{display:none!important}
.office-chat-other-decisions{padding:10px 14px;border-top:1px solid #eceef1}.office-chat-confirm{display:grid;gap:8px}.office-chat-confirm .sbp-actions{display:flex;justify-content:flex-end;gap:6px;flex-wrap:wrap}
.office-chat-head:disabled{color:inherit;opacity:1;cursor:default}
.office-chat-head:focus-visible{outline-offset:-3px}
.office-chat-head strong{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:550;line-height:18px}
.office-chat-head svg{display:block;flex:none}
.office-chat-log{flex:1;min-height:0;overflow:auto;overscroll-behavior:contain;padding:8px 14px;border-bottom:1px solid #eceef1}
.office-chat-log p{margin:5px 0 12px;white-space:pre-wrap;overflow-wrap:anywhere}.office-chat-user{margin-left:auto!important;border-radius:12px;padding:6px 10px;background:#f4f5f6;width:fit-content;max-width:92%}
${PROMPT_CSS}
.office-chat-compose{flex:none;min-height:46px;height:auto;margin:auto 0 0;padding:6px 6px 6px 14px;background:transparent;border:0;border-radius:0;box-shadow:none}
.office-sent-edit{display:flex;flex-direction:column;align-items:flex-end;gap:6px}.office-sent-edit small,.office-chat-error{color:var(--dsw-alias-label-secondary,currentColor);overflow-wrap:anywhere}
.office-focus-chat[data-expanded=false]{border-radius:24px}
@media(hover:hover){
  .office-focus-chat[data-expanded=false]:not([data-awaiting-answer=true],:hover,:focus-within) .office-chat-head{height:0;padding-block:0;border:0;overflow:hidden}
}
.office-focus-chat [role=alert]{padding:5px 10px;color:#a13f39}

.sbp-document-context{display:flex;align-items:center;gap:8px;min-height:24px;padding:0 12px;font:12px/20px ${FONT};color:var(--dsw-alias-label-secondary,#656970)}
.sbp-document-context{background:var(--dsw-alias-bg-base,Canvas)}
@supports (backdrop-filter:blur(8px)){
  .sbp-document-context{background:color-mix(in srgb,var(--dsw-alias-bg-base,Canvas) 86%,transparent);backdrop-filter:blur(8px)}
}
.sbp-document-target{display:flex;align-items:center;gap:4px;min-width:0;white-space:nowrap}
.sbp-document-name{border:0;border-radius:5px;padding:0 3px;background:transparent;color:inherit;cursor:pointer;font:inherit}
.sbp-document-name{color:var(--dsw-alias-label-primary,#292a2e);overflow:hidden;text-overflow:ellipsis;font-weight:550}
.sbp-document-name:is(:hover,:focus-visible){background:var(--dsw-alias-fill-secondary,#8882)}
.sbp{${LIGHT}position:relative;display:flex;align-items:center;gap:4px;white-space:nowrap;color:var(--sbp-icon);font-size:12px}
[data-ds-dark-theme] .sbp{${DARK}}
@media (prefers-color-scheme:dark){:root:not([data-ds-theme-source]) body:not([data-ds-dark-theme]) .sbp{${DARK}}}
/* White surfaces keep the light tokens whatever the theme. */
.sbp .sbp-pop,.sbp .sbp-light{${LIGHT}}
.sbp-status{display:flex;align-items:center;gap:4px;min-width:0}
.sbp-status:empty,.sbp-status:empty+.sbp-sep{display:none}
.sbp-text{min-width:0;max-width:240px;flex-shrink:1;overflow:hidden;text-overflow:ellipsis}
.sbp-ok{color:var(--sbp-ok)}.sbp-warn{color:var(--sbp-warn)}.sbp-error{color:var(--sbp-error)}.sbp-muted{color:var(--sbp-muted)}
.sbp-btn{height:24px;padding:0 8px;flex-shrink:0;font:12px/22px ${FONT};border:1px solid var(--sbp-divider);border-radius:5px;background:transparent;color:inherit;cursor:pointer;box-sizing:border-box}
.sbp-btn:hover:not(:disabled){background:var(--sbp-hover)}
.sbp-btn:disabled{color:var(--sbp-disabled);cursor:default}
.sbp-primary,.sbp-primary:hover:not(:disabled){background:#2f6bff;border-color:#2f6bff;color:#fff}
.sbp-sep{width:1px;height:16px;margin:0 3px;background:var(--sbp-divider);flex-shrink:0}
.sbp-bar{color-scheme:var(--sbp-scheme);display:flex;align-items:center;gap:1px;flex-shrink:0}
.sbp-group{display:flex;align-items:center;gap:1px}
.sbp-icon{position:relative;display:inline-flex;align-items:center;justify-content:center;width:25px;height:24px;padding:4px;flex-shrink:0;border:0;border-radius:5px;background:transparent;color:var(--sbp-icon);cursor:pointer;box-sizing:border-box}
.sbp-icon svg{width:16px;height:16px;stroke-width:1.35}
.sbp-icon:hover:not([aria-disabled=true]){background:var(--sbp-hover)}
.sbp-icon:active:not([aria-disabled=true]),.sbp-icon[aria-pressed=true]{background:var(--sbp-pressed)}
.sbp-icon[aria-expanded=true]{background:var(--sbp-open)}
.sbp-icon[aria-disabled=true]{color:var(--sbp-disabled);cursor:default}
.sbp-icon[aria-pressed=true][aria-disabled=true]{color:var(--sbp-icon)}
.sbp :focus-visible{outline:2px solid var(--sbp-focus);outline-offset:-1px}
html[data-input-modality=pointer] .sbp :focus-visible:not(:read-write){outline-color:transparent}
.sbp-badge{position:absolute;top:0;right:0;width:11px;height:11px;display:grid;place-items:center;border-radius:50%;background:#e7a444;color:#3b2609;font:700 9px/11px ${FONT};box-shadow:0 0 0 1px var(--sbp-badge-ring);pointer-events:none}
.sbp-dot{position:absolute;top:3px;right:3px;width:6px;height:6px;border-radius:50%;background:var(--sbp-dirty);pointer-events:none}
.sbp-dot[data-error]{background:var(--sbp-error)}
.sbp-icon[data-look=saved],.sbp-icon[data-look=saved]:hover{color:var(--sbp-saved-text);background:var(--sbp-saved-bg)}
.sbp-spin{display:block;width:13px;height:13px;box-sizing:border-box;border:1.5px solid var(--sbp-spin-track);border-top-color:var(--sbp-spin-head);border-radius:50%;animation:sbp-spin .7s linear infinite}
@keyframes sbp-spin{to{transform:rotate(360deg)}}
@media (prefers-reduced-motion:reduce){.sbp-spin{animation:none}}
.sbp-pop{position:fixed;z-index:1000;box-sizing:border-box;overflow:auto;background:#fff;border:1px solid #c9c9cc;border-radius:10px;box-shadow:0 8px 22px #00000024,0 1px 4px #00000016;color:#242424;font:400 13px/20px ${FONT};white-space:normal;text-align:left}
.sbp .sbp-pop :focus-visible{outline:2px solid #0067c0;outline-offset:-1px}
.sbp-pop .sbp-btn{border-color:#c9c9cc;color:#242424;font-size:13px}
.sbp-pop .sbp-btn:hover:not(:disabled){background:#0000000a}
.sbp-pop .sbp-btn:disabled{color:#a6aab0}
.sbp-pop .sbp-primary,.sbp-pop .sbp-primary:hover:not(:disabled){background:#2f6bff;border-color:#2f6bff;color:#fff}
.sbp-pop .sbp-primary:disabled{background:#a9c0f5;border-color:#a9c0f5;color:#fff}
.sbp-menu{width:max-content;padding:6px 5px 8px}
.sbp-menu-title{padding:0 24px 3px;color:#a9afb8;font-size:12px;line-height:24px;white-space:nowrap}
.sbp-item{display:flex;align-items:center;gap:2px;width:100%;min-height:24px;padding:2px 6px;margin:0;border:0;border-radius:4px;background:transparent;color:inherit;font:inherit;text-align:left;white-space:nowrap;cursor:pointer;outline:none}
.sbp-item:hover,.sbp-item:focus{background:#007aff;color:#fff}
.sbp-item:active{background:#0069df}
.sbp .sbp-pop .sbp-item:focus-visible{outline:none}
.sbp-check{flex:0 0 16px;width:16px;text-align:center;font-weight:500;visibility:hidden}
.sbp-item[aria-checked=true] .sbp-check{visibility:visible}
.sbp-dialog{display:grid;gap:8px;width:320px;padding:12px}
/* Update bubble (design package V3.0 P区): white in both themes, 306px, version/date left, black Update top right. It
   opens downward by revealing from the top (clip-path, no transform: the popover is placed from its measured box). */
.sbp-pop.sbp-update{width:306px;padding:18px;border:1px solid #d9d9dc;border-radius:14px;background:#fff;box-shadow:0 12px 32px #00000024,0 2px 5px #0000000d;color:#1d1d1f;font:400 13px/20px ${FONT};outline:none}
.sbp-update-opening{animation:sbp-update-open .24s cubic-bezier(.2,.8,.2,1) both}
@keyframes sbp-update-open{from{opacity:0;clip-path:inset(0 0 75% 0 round 14px)}to{opacity:1;clip-path:inset(0 round 14px)}}
@media (prefers-reduced-motion:reduce){.sbp-update-opening{animation:none}}
.sbp-update-head{display:flex;align-items:center;justify-content:space-between;gap:12px}
.sbp-update-meta{flex:1;min-width:0}
.sbp-update-version{overflow-wrap:anywhere;font-size:18px;line-height:22px;font-weight:600;letter-spacing:-.3px}
.sbp-update-date{display:block;color:#86868b;font-size:12px;line-height:16px}
.sbp .sbp-pop .sbp-update-primary.sbp-primary{flex:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;box-sizing:border-box;min-width:72px;height:30px;padding:0 14px;border:0;border-radius:7px;background:#202124;color:#fff;font:500 13px/30px ${FONT};cursor:pointer}
/* Trim the leading above the version and below the date so the button aligns with the visible text. */
.sbp-update-head:has(.sbp-update-date) > button.sbp-update-primary.sbp-primary{align-self:stretch;height:auto;margin-block:3px 2px;line-height:18px}
.sbp .sbp-pop .sbp-update-primary.sbp-primary:hover:not(:disabled){background:#08090a}
.sbp .sbp-pop .sbp-update-primary.sbp-primary:disabled{background:#ededf0;color:#96969c;cursor:default}
.sbp-update-primary .sbp-spin{--sbp-spin-track:#00000026;--sbp-spin-head:#96969c}
.sbp-update-notes{max-height:40vh;overflow:auto;overflow-wrap:anywhere;margin-top:16px;padding-top:16px;border-top:1px solid #eeeef0}
.sbp-update-notes h3{margin:0 0 8px;font-size:13px;line-height:20px;font-weight:600}
.sbp-update-notes ul{margin:0;padding-left:17px;color:#424245}
.sbp-update-notes li{margin:0 0 7px;padding-left:1px}
.sbp-update-notes li:last-child{margin-bottom:0}
.sbp-update-fallback{margin:0;color:#424245}
.sbp-update-message{margin:16px 0 0;font-size:12px;line-height:18px;color:#6e6e73}
.sbp-update-warning{color:#956021}
.sbp-save-as{width:377px}
.sbp-browse{width:320px}
.sbp-field{display:grid;grid-template-columns:72px 1fr auto;align-items:center;gap:6px}
.sbp-field input{min-width:0;height:24px;padding:0 6px;border:1px solid #c9c9cc;border-radius:5px;font:inherit;color:inherit;background:#fff}
.sbp-field input[aria-invalid=true]{border-color:#c02d2e}
.sbp-where{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.sbp-problem{color:#c02d2e}
.sbp-list{display:grid;max-height:240px;overflow:auto}
.sbp-item[aria-pressed=true]{background:#dbe5f1}
.sbp-dialog-title{display:flex;justify-content:space-between;align-items:center;font-weight:600}
.sbp-tag{padding:1px 5px;border-radius:4px;background:#fff4df;color:#916022;font-size:10px;font-weight:400;line-height:16px}
.sbp-row{display:flex;justify-content:space-between;color:#969ba2}
.sbp-actions{display:flex;justify-content:flex-end;gap:6px}
.sbp-strong{font-weight:600}.sbp-quiet{color:#767d86}
/* Chat rows of the plugin's presentation tools (tool-views.mjs): DSH's row metrics and theme variables, own classes only. */
.sbt{display:flex;flex-direction:column;min-width:0;container-type:inline-size}
.sbt-line{display:flex;align-items:center;gap:6px;min-width:0}
.sbt-row{display:flex;align-items:center;flex:0 1 auto;min-width:0;height:calc(24px + var(--dsh-content-font-delta,0px));overflow:hidden;color:var(--dsw-alias-label-tertiary,#8a8f98);font-size:var(--dsh-content-font-size-secondary,13px);line-height:calc(24px + var(--dsh-content-font-delta,0px));white-space:nowrap;transition:color .1s}
.sbt-row:hover{color:var(--dsw-alias-label-secondary,#5c6068)}
.sbt-row[data-expandable]{cursor:pointer}
.sbt-row[data-busy] .sbt-title{animation:sbt-pulse 1.6s ease-in-out infinite}
@keyframes sbt-pulse{50%{opacity:.5}}
.sbt-lead{display:inline-flex;align-items:center;justify-content:center;flex:none;width:calc(16px + var(--dsh-content-font-delta,0px));margin-right:6px}
.sbt-lead svg{width:calc(14px + var(--dsh-content-font-delta,0px));height:calc(14px + var(--dsh-content-font-delta,0px))}
.sbt-title{flex:none}
.sbt-sep{flex:none;width:2px;height:2px;margin:0 8px;border-radius:1px;background:var(--dsw-alias-label-caption,#b0b4ba)}
.sbt-part{flex:0 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis}
.sbt-pages{flex-shrink:0}
.sbt-file{flex-shrink:1;max-width:40%}
.sbt-error{color:var(--dsw-alias-state-error-primary,#c02d2e)}
.sbt-warn{color:var(--dsw-alias-state-warn-label,#9a6400)}
.sbt-open{display:inline-flex;align-items:center;gap:4px;flex:none;height:22px;padding:0 8px;border:.5px solid var(--dsw-alias-border-l4,#d0d3d8);border-radius:999px;background:transparent;color:var(--dsw-alias-label-secondary,#5c6068);font:inherit;font-size:12px;line-height:20px;white-space:nowrap;cursor:pointer;opacity:.75;transition:opacity .1s,background .1s}
.sbt:hover .sbt-open,.sbt-open:focus-visible{opacity:1}
.sbt-open:hover{background:var(--dsw-alias-interactive-bg-hover-solid,#0000000a);color:var(--dsw-alias-label-primary,#222)}
.sbt-open svg{width:12px;height:12px}
/* A chat column beside the right Sidebar: the button keeps its icon (and its label for assistive tech), the row keeps its words. */
@container (max-width:640px){.sbt-open{padding:0 5px}.sbt-open span{display:none}}
.sbt-body{display:flex;flex-direction:column;gap:4px;max-height:260px;margin:4px 0 4px 22px;padding:8px 12px;overflow:auto;border:.5px solid var(--dsw-alias-border-l1,#e5e7eb);border-radius:var(--dsw-radius-lg,8px);background:var(--dsw-alias-markdown-code-block,#f6f7f9);color:var(--dsw-alias-label-secondary,#5c6068);font-size:12px;line-height:18px}
.sbt-list{display:flex;flex-direction:column;gap:2px;margin:0;padding:0 0 0 20px}
.sbt-list li{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.sbt-list li>span+span{margin-left:8px}
.sbt-op{color:var(--dsw-alias-label-primary,#222)}
.sbt-where{color:var(--dsw-alias-label-tertiary,#8a8f98)}
.sbt-detail{margin:0;white-space:pre-wrap;overflow-wrap:anywhere;font:inherit}
.sbt-inspect{align-self:flex-start;padding:0;border:0;background:none;color:var(--dsw-alias-label-tertiary,#8a8f98);font:inherit;text-decoration:underline;cursor:pointer}
.sbt :focus-visible{outline:1.5px solid var(--dsw-focus-ring-color,var(--dsw-alias-state-business-primary,#0067c0));outline-offset:-1px}
@media (prefers-reduced-motion:reduce){.sbt-row,.sbt-open{transition:none}.sbt-row[data-busy] .sbt-title{animation:none}}
/* Input box PPT style picker (style-picker.mjs): the button follows DSH's composer colours; the popover is white like every popover here. */
.sbs{display:inline-flex;align-items:center;min-width:0}
.sbs-btn{display:inline-flex;align-items:center;gap:4px;height:28px;max-width:220px;padding:0 8px;border:0;border-radius:8px;background:transparent;color:var(--dsw-alias-label-secondary,#5c6068);font:400 13px/28px ${FONT};cursor:pointer;white-space:nowrap}
.sbs-icon{justify-content:center;width:28px;padding:0}
.sbs-btn:hover,.sbs-btn[aria-expanded=true]{background:var(--dsw-alias-fill-secondary,#0000000a);color:var(--dsw-alias-label-primary,#222)}
.sbs-btn:focus-visible,.sbs-card:focus-visible,.sbs-link:focus-visible,.sbs-x:focus-visible{outline:2px solid #0067c0;outline-offset:1px}
.sbs-head{display:flex;align-items:baseline;gap:8px}
.sbs-heading{font-weight:600;white-space:nowrap}
.sbs-hint{flex:1;min-width:0;color:#6b7178;font-size:12px}
.sbs-x{width:24px;height:24px;border:0;border-radius:6px;background:transparent;color:#6b7178;font-size:18px;line-height:22px;cursor:pointer}
.sbs-x:hover{background:#0000000a}
.sbs-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:10px}
.sbs-card{display:flex;flex-direction:column;gap:4px;min-width:0;padding:6px;border:1px solid #e3e4e8;border-radius:10px;background:#fff;color:inherit;font:inherit;text-align:left;cursor:pointer}
.sbs-card:hover:not(:disabled){border-color:#2f6bff;background:#f5f8ff}
.sbs-card[aria-selected=true]{border-color:#2f6bff}
.sbs-card:disabled{cursor:progress;opacity:.7}
.sbs-thumb{display:block;width:100%;aspect-ratio:16/9;object-fit:cover;border-radius:6px;background:#f0f1f3}
.sbs-swatch{display:flex;align-items:center;justify-content:center;color:#fff;font-weight:600}
.sbs-name{display:flex;align-items:baseline;gap:6px;min-width:0}
.sbs-title{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.sbs-id{color:#6b7178;font-size:12px;font-family:ui-monospace,SFMono-Regular,Menlo,monospace}
.sbs-badge{margin-left:auto;padding:0 6px;border-radius:8px;background:#e8efff;color:#1d4ed8;font-size:11px;line-height:18px;white-space:nowrap}
.sbs-meta{color:#5c6068;font-size:12px;line-height:17px}
.sbs-requires{color:#9a6400}
.sbs-state{display:flex;gap:8px;align-items:center;padding:16px 4px;color:#5c6068}
.sbs-notice{font-size:12px}.sbs-error{color:#c02d2e}.sbs-ok{color:#286243}
.sbs-foot{display:flex;flex-wrap:wrap;align-items:center;gap:6px 16px;padding-top:8px;border-top:1px solid #eceef1;font-size:12px}
.sbs-check{display:inline-flex;align-items:center;gap:6px;cursor:pointer}
.sbs-current{display:inline-flex;align-items:center;gap:6px;color:#5c6068}
.sbs-link{padding:0;border:0;background:none;color:#0067c0;font:inherit;cursor:pointer}
.sbs-link:disabled{color:#a6aab0;cursor:default}
.sbs-gallery{display:flex;flex-direction:column;gap:8px;min-width:0}
.sbs-filters{display:flex;flex-wrap:wrap;gap:6px}
.sbs-chip{height:24px;padding:0 10px;border:1px solid #d9dbe0;border-radius:12px;background:#fff;color:#3c4046;font:400 12px/22px ${FONT};cursor:pointer;white-space:nowrap}
.sbs-chip:hover{background:#f5f8ff;border-color:#2f6bff}
.sbs-chip[aria-pressed=true]{background:#2f6bff;border-color:#2f6bff;color:#fff}
.sbs-chip:focus-visible,.sbs-hero:focus-visible,.sbs-action:focus-visible{outline:2px solid #0067c0;outline-offset:1px}
.sbs-previews{display:grid;grid-template-columns:repeat(4,1fr);gap:4px}
.sbs-preview{display:block;width:100%;aspect-ratio:16/9;object-fit:cover;border-radius:3px;background:#f0f1f3;border:1px solid #eceef1;box-sizing:border-box}
.sbs-scenarios{color:#3c4046}
.sbs-reason{color:#3c4046}
.sbs-hero{display:inline-flex;align-items:center;gap:4px;height:28px;padding:0 10px;border:1px solid var(--dsw-alias-separator,#00000026);border-radius:14px;background:transparent;color:var(--dsw-alias-label-secondary,#5c6068);font:400 13px/26px ${FONT};cursor:pointer;white-space:nowrap}
.sbs-hero:hover,.sbs-hero[aria-pressed=true]{background:var(--dsw-alias-fill-secondary,#0000000a);color:var(--dsw-alias-label-primary,#222)}
.sbs-dock{box-sizing:border-box;display:flex;flex-direction:column;gap:8px;max-height:min(420px,50vh);overflow:hidden;margin:0 0 8px;padding:10px 12px;background:#fff;border:1px solid #d9dbe0;border-radius:12px;box-shadow:0 2px 8px #00000014;color:#242424;font:400 13px/20px ${FONT};text-align:left}
.sbs-dock .sbs-gallery{flex:1 1 auto;min-height:0}
.sbs-dock .sbs-grid{min-height:0;overflow:auto;padding:2px}
.sbs-dock .sbs-grid{grid-template-columns:repeat(auto-fill,minmax(180px,1fr))}
.sbs-dock-suggest .sbs-grid{grid-template-columns:repeat(auto-fill,minmax(150px,1fr))}
.sbs-actions{display:flex;flex-wrap:wrap;gap:8px}
.sbs-action{height:28px;padding:0 12px;border:1px solid #d9dbe0;border-radius:8px;background:#fff;color:#242424;font:400 13px/26px ${FONT};cursor:pointer}
.sbs-action:hover:not(:disabled){background:#f5f8ff;border-color:#2f6bff}
.sbs-action:disabled{color:#a6aab0;cursor:default}

/* Only the preview header for an OfficeSDK tab participates in this layout. */
:has(> [data-textpreview-path]):has(.sbp){position:relative;column-gap:0;padding-inline-end:88px}
:has(> [data-textpreview-path]):has(.sbp) > [data-textpreview-path]{display:none}
:has(> [data-textpreview-path]) > :is(.sbp,:has(.sbp)){order:-1;flex:1;min-width:0}
:has(> [data-textpreview-path]):has(.sbp:not([data-pdf])) [data-document-viewer-menu]{display:none}
:has(> [data-textpreview-path]):has(.sbp) :is([data-textpreview-tool="reload"],[data-open-target],[data-open-path],[data-files-navigator-toggle]){display:none}
:has(> [data-textpreview-path]) .sbp{position:static;min-width:0}
.sbp-status{order:1}
.sbp-sep{display:none}
:has(> [data-textpreview-path]) .sbp-website{position:absolute;inset-inline-end:8px;top:50%;transform:translateY(-50%)}

${websiteStyle}
${fileMenuStyle}
.sbp .sbp-menu.office-file-menu{--sbp-scheme:inherit;color-scheme:var(--sbp-scheme)}

.office-focus-chat{color-scheme:var(--office-scheme);color:var(--office-label,#25292e);background:var(--office-panel,#fff)}
.office-focus-chat :is(.office-chat-user,.office-chat-input){color:inherit;background-color:var(--office-raised,#f4f5f6);border-color:var(--office-divider,#ddd)}
.office-focus-chat .office-chat-compose textarea{field-sizing:content;min-height:20px;height:auto;max-height:80px;line-height:20px;white-space:pre-wrap;overflow-wrap:anywhere;overflow-x:hidden;overflow-y:auto;text-align:start;appearance:none;background:transparent;box-shadow:none;color:inherit;caret-color:currentColor}
.office-focus-chat .office-chat-compose textarea::placeholder{color:var(--office-secondary,#737a82);opacity:1}
.office-focus-chat[data-expanded=false] .office-chat-compose:focus-within{box-shadow:inset 0 0 0 1px var(--office-divider,#d9dde1);border-radius:inherit}
.office-focus-chat .office-chat-send{background:var(--office-action,#151618);color:var(--office-action-label,#fff)}
.office-focus-chat .office-chat-send:disabled{background:var(--office-hover,#e3e5e7);color:var(--office-dim,#747b83)}
.sbp .sbp-pop,.sbp .sbp-light{color-scheme:var(--office-scheme)}
.sbp :is(.sbp-pop,.sbp-pop.sbp-update,.sbp-field input){background:var(--office-panel,#fff);color:var(--office-label,#242424);border-color:var(--office-divider,#c9c9cc)}
body[data-ds-dark-theme] :has(> [data-textpreview-path]):has(.sbp){background-color:var(--office-panel);color:var(--office-label);border-color:var(--office-divider)}
body[data-ds-dark-theme] .office-focus-chat :is(.office-chat-head,.office-chat-form,.office-deck-file,.office-chat-log,.office-chat-input){background:var(--office-panel);border-color:var(--office-divider);color:var(--office-label)}
body[data-ds-dark-theme] :is(.sbs-panel,.sbs-action,.sbs-dock,.office-change-rail,.office-change,.office-change-rail header){background:var(--office-panel);border-color:var(--office-divider);color:var(--office-label)}
body[data-ds-dark-theme] .office-change-rail :is(button,.office-change-meta){color:var(--office-secondary)}
body[data-ds-dark-theme] .sbp :is(.sbp-pop,.sbp-light){${DARK}}
.os-float-place{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:14px;color:var(--office-secondary);background:var(--office-panel);font-size:14px}
.os-float-place button{font:inherit;padding:7px 14px;border:1px solid var(--office-divider);border-radius:8px;margin:4px;color:var(--office-label);background:var(--office-raised);cursor:pointer}
.os-float-place button:hover{background:var(--sbp-hover)}
body[data-ds-dark-theme] :is(.sbp-website,#officeWebsite) img{filter:invert(1);opacity:.86}
`;

/**
 * Adds the stylesheet once per document. HMR can briefly run two copies of this module, so the user count lives on
 * the element itself and the last one out removes it; the newest copy's CSS wins.
 */
export function mountStyles(document, loadingAsset = 'shimo/kit/static/page/editor-loading.svg', localDocuments = false) {
  if (!document?.head) return () => {};
  const element = document.head.querySelector('style[data-officesdk-p]') ?? document.createElement('style');
  element.textContent = CSS + compactStyle + editorLoadingCss(loadingAsset) + (localDocuments ? nativeFileIconStyles : '');
  element.setAttribute('data-officesdk-p', String(Number(element.getAttribute('data-officesdk-p') || 0) + 1));
  if (!element.parentNode) document.head.appendChild(element);
  let done = false;
  return () => {
    if (done) return;
    done = true;
    const left = Number(element.getAttribute('data-officesdk-p') || 1) - 1;
    if (left > 0) element.setAttribute('data-officesdk-p', String(left));
    else element.remove();
  };
}
