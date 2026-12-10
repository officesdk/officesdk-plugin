// Static #logo from editor-loading.svg. Some embedded browsers do not propagate reduced motion to SVG images.
const still = 'data:image/svg+xml,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 224 224"><g transform="translate(2 2) scale(11)"><circle cx="10" cy="10" r="7" fill="#41464B"/><path fill="white" d="M9.49397 12.0241C9.75359 13.24 10.6623 13.6368 11.6867 12.7831C12.1928 12.3614 12.5096 11.9606 12.69 11.6435C13.2892 10.5904 13.1934 9.85757 12.3614 9.07228C11.3261 8.09495 9.81331 7.24631 7.15002 6.38936C6.91406 6.31643 6.81786 6.50939 6.92007 6.67197C8.03378 7.5122 8.85376 9.02559 9.49397 12.0241Z"/></g></svg>');

/** The containing editor controls visibility. Animation timing belongs entirely to the approved artwork. */
export function editorLoadingCss(asset) {
  const image = tone => 'url(' + JSON.stringify(asset + '#' + tone) + ')';
  const dark = '--office-loading-art:' + image('dark') + ';--office-loading-surface:var(--office-panel,#232528)';
  return `
.office-editor-loading:not([hidden]) {
  --office-loading-size:min(66.6667cqmin,clamp(calc(256px / 3),24cqmin,128px));
  display:grid; place-items:center; position:absolute; inset:0; z-index:3; container-type:size;
  background:var(--office-loading-surface,#fff); color:var(--office-secondary,#616870);
}
.office-editor-loading::before {
  content:""; grid-area:1 / 1; width:var(--office-loading-size); aspect-ratio:1;
  background:var(--office-loading-art,${image('light')}) center / contain no-repeat;
}
.office-editor-loading .office-loading-progress {
  position:absolute; top:calc(50% + var(--office-loading-size) / 2); inset-inline:8px;
  text-align:center; font:13px/1.4 system-ui,sans-serif;
}
:is(:root[data-office-theme=dark],body[data-ds-dark-theme]) .office-editor-loading {${dark}}
@media(prefers-color-scheme:dark) {
  :root:not([data-office-theme]):not([data-ds-theme-source]) .office-editor-loading {${dark}}
}
@media(prefers-reduced-motion:reduce) {
  .office-editor-loading::before {background-image:url("${still}")}
}
@media print { .office-editor-loading:not([hidden]) {display:none} }
`;
}
