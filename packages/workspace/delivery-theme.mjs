// Delivery surfaces inherit the client's resolved color-scheme. Document previews retain their own colors.
export const deliveryTokens = `
  --office-card-shadow:0 2px 7px light-dark(#10131a15,#0005);
  --office-card-glass:light-dark(rgba(249,250,252,.90),rgba(22,26,33,.73));
  --office-card-text:light-dark(#252a31,#f3f5f8);
  --office-card-border:light-dark(rgba(34,44,59,.16),rgba(255,255,255,.23));
  --office-card-glint:light-dark(rgba(255,255,255,.72),rgba(255,255,255,.09));
  --office-card-canvas:light-dark(#eff1f4,#262a32);
  --office-card-hover:light-dark(rgba(33,43,60,.09),rgba(255,255,255,.15));
  --office-card-mask:light-dark(rgba(24,32,44,.62),rgba(12,17,24,.72));
  --office-card-focus:light-dark(#325f9f,#a4caff);
`;
export const deliverySurface = 'background:var(--office-card-glass);color:var(--office-card-text);border:1px solid var(--office-card-border);backdrop-filter:blur(12px) saturate(1.18);box-shadow:inset 0 1px var(--office-card-glint),var(--office-card-shadow);';
export const focusGlyph = {viewBox:'1.8 1.8 16.4 16.4',path:'M11.5 3H17v5.5M3 11.5V17h5.5'};
export const folderViewBox='1 4.3 22 16.4';
export const barGeometry='box-sizing:border-box;height:52px;min-height:52px;display:flex;align-items:center;gap:0;padding:0 6px 0 12px;border-radius:10px;--office-card-title-size:clamp(12px,3.696cqw,16px);--office-card-text-offset:.5px;';

// A small inset leaves room for the surface to grow inside a clipped host iframe.
export const deliveryMotion = `
.office-delivery-motion{box-sizing:border-box;max-width:calc(100% - 6px);margin-inline:3px;transform-origin:center;transition:transform 150ms ease-out}
@media(hover:hover) and (prefers-reduced-motion:no-preference){.office-delivery-motion:hover{transform:scale(1.012)}}
@media(prefers-reduced-motion:reduce){.office-delivery-motion{transition:none}}
`;

export const cardActionStyles = cardActions => `
${cardActions} button:is(.office-card-focus,.office-card-folder):is(:hover,:focus-visible,:active){background:transparent;box-shadow:none}
/* Both the native deliverable and the recovered strip share one right-anchored action row. */
${cardActions} button:is(.office-card-folder,.office-card-focus){--action-size:var(--office-card-title-size);--rest-width:36px;box-sizing:border-box;flex:none;width:var(--rest-width);height:36px;gap:0}
${cardActions} button.office-card-focus{display:flex;align-items:center;justify-content:flex-start;padding-inline-start:calc((var(--rest-width) - var(--action-size))/2);overflow:hidden;white-space:nowrap;transition:width 180ms cubic-bezier(.2,.75,.2,1)}
${cardActions} .office-card-focus svg{flex:none;width:var(--action-size);height:var(--action-size)}
${cardActions} .office-card-focus .office-focus-label{flex:none;padding-inline-start:6px;opacity:0;font:500 var(--action-size)/1 system-ui,sans-serif;transition:opacity 120ms ease-out}
${cardActions} button.office-card-focus:is(:hover,:focus-visible){width:calc(var(--rest-width) + 4 * var(--action-size) + 6px)}
${cardActions} button.office-card-focus[lang=en]:is(:hover,:focus-visible){width:calc(var(--rest-width) + 6 * var(--action-size) + 6px)}
${cardActions} .office-card-focus:is(:hover,:focus-visible) .office-focus-label{opacity:1}
${cardActions} .office-card-folder svg{height:var(--action-size);width:auto;aspect-ratio:22/16.4}
${cardActions} .office-card-folder path{transition:opacity 110ms ease-out}
${cardActions} .office-folder-open,${cardActions} .office-card-folder:is(:hover,:focus-visible) .office-folder-closed{opacity:0}
${cardActions} .office-card-folder:is(:hover,:focus-visible) .office-folder-open{opacity:1}
${cardActions} button:focus-visible{outline:2px solid var(--office-card-focus);outline-offset:-2px}
@container(max-width:300px){${cardActions} button:is(.office-card-focus,.office-card-folder){--rest-width:32px}}
@media(prefers-reduced-motion:reduce){${cardActions} button.office-card-focus,${cardActions} .office-card-focus .office-focus-label,${cardActions} .office-card-folder path{transition:none}}
`;

export const compactCardStyle = `
.office-card-bar{${deliveryTokens}${deliverySurface}${barGeometry}}
.office-delivery-strip{width:min(400px,calc(100% - 6px));min-width:0;container-type:inline-size}
.office-card-bar button{color:inherit;font:inherit;border:0;background:transparent;cursor:pointer}
.office-card-bar .office-card-open{position:relative;display:flex;align-items:center;align-self:stretch;gap:9px;min-width:0;flex:1;padding:0 6px 0 0;text-align:start;border-radius:6px}
.office-card-open>img{display:block;width:var(--office-card-title-size);height:var(--office-card-title-size);flex:none}
.office-card-copy{position:relative;top:var(--office-card-text-offset);display:grid;align-items:center;min-width:0;flex:1}
.office-card-name,.office-card-hint{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.office-card-name{font:640 var(--office-card-title-size)/1.2 system-ui,sans-serif;transition:transform 150ms ease-out}
.office-card-hint{position:absolute;inset:auto 0;top:50%;font:400 calc(var(--office-card-title-size)*.78)/1.2 system-ui,sans-serif;color:inherit;pointer-events:none;opacity:0;transform:translateY(.4em);transition:opacity 130ms ease-out,transform 150ms ease-out}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-name{transform:translateY(-.5em)}
:is(.office-delivery-strip,.office-delivery-card):is(:hover,:focus-within) .office-card-hint{opacity:.82;transform:translateY(.18em)}
.office-card-bar :is(.office-card-folder,.office-card-focus){display:grid;place-items:center;flex:0 0 36px;width:36px;height:36px;padding:0;border-radius:6px}
:is(.office-card-bar,[data-office-card-actions]) :is(.office-card-folder,.office-card-focus) svg{display:block;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}
.office-card-folder svg{width:auto;height:var(--office-card-title-size);aspect-ratio:22/16}
.office-card-focus svg{width:var(--office-card-title-size);height:var(--office-card-title-size)}
.office-card-bar button:focus-visible{outline:2px solid var(--office-card-focus);outline-offset:-2px}
@container(max-width:300px){.office-card-bar :is(.office-card-focus,.office-card-folder){width:32px;flex-basis:32px}}
@media(prefers-reduced-motion:reduce){.office-card-name,.office-card-hint{transition:none}}
${cardActionStyles('.office-card-bar')}
`;
