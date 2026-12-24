// The document canvas stays white in both themes. Apply the dark palette to
// Writer controls only. Preserve the SDK's hover visibility and disabled states.
export const writerCommentCSS = `
#editor-root[data-office-v31-writer] [data-office-avatar] {
  background:var(--author-tint) var(--author-picture,none) center/cover no-repeat!important;
  color:white!important;
  border-radius:50%;
}
#editor-root[data-office-v31-writer] [data-office-avatar="photo"] {color:transparent!important}
#editor-root[data-office-v31-writer] rect[data-office-comment-selection]{fill-opacity:0!important}
#editor-root[data-office-v31-writer] {
  --wc-paper:#fff;
  --wc-field:#f3f5f7;
  --wc-text:#20252d;
  --wc-dim:#566071;
  --wc-edge:#d9dfe7;
  --wc-hover:#eef1f5;
  --wc-disabled:#67717d;
  --wc-action:#41464b;
  --wc-action-text:white;
}
:root[data-office-theme=dark] #editor-root[data-office-v31-writer] {
  --wc-paper:#2b2e32;
  --wc-field:var(--office-workspace,#191b1e);
  --wc-text:var(--office-label,#ebedf0);
  --wc-dim:var(--office-secondary,#bac1ca);
  --wc-edge:var(--office-divider,#464b54);
  --wc-hover:var(--office-hover,#393d43);
  --wc-disabled:#a3abb6;
  --wc-action:var(--office-action,#ebedf0);
  --wc-action-text:var(--office-action-label,#202226);
  & :is([data-testid="panel.right.sidebar.close"],.suite-comment-next__input-clear) :is(svg,img) {
    filter:brightness(0) invert(82%);
    opacity:1;
  }
}
#editor-root[data-office-v31-writer] {
  & .writer-comment-panel__toolbar {margin:10px 16px}
  & .suite-comment-next {
    --ui-suite-comment-card-background:var(--wc-paper);
    --ui-suite-comment-card-background-muted:transparent;
    --ui-suite-comment-card-border:var(--wc-edge);
    --ui-suite-comment-card-border-hover:var(--wc-edge);
    --ui-suite-comment-card-shadow:none;
    --ui-suite-comment-card-radius:10px;
    --ui-suite-comment-card-inset-inline:12px;
    --ui-suite-comment-card-divider:var(--wc-edge);
    --ui-suite-comment-card-icon:var(--wc-dim);
    --ui-suite-comment-card-icon-hover:var(--wc-text);
    --ui-suite-comment-card-background-hover:var(--wc-hover);
    --ui-suite-comment-card-text-secondary:var(--wc-dim);
    --ui-suite-comment-card-text-strong:var(--wc-text);
    --ui-suite-comment-card-text-disabled:var(--wc-dim);
    color:var(--wc-text);
    &:focus-visible {outline:2px solid var(--wc-dim);outline-offset:-2px}
  }
  & .suite-comment-next__header {padding-top:4px}
  & .suite-comment-next__reference {font-size:12px;color:var(--wc-dim)}
  & .suite-comment-next__author {font-weight:600;color:var(--wc-text)}
  & .suite-comment-next__time {font-size:12px;color:var(--wc-dim);padding-right:0}
  & .suite-comment-next__content {font-size:13px;line-height:20px;color:var(--wc-text)}
  & .suite-comment-next__comment:last-child::after {display:none}
  & .suite-comment-next__composer--footer {padding-bottom:12px}
  & .suite-comment-next__input {
    background:var(--wc-field)!important;
    color:var(--wc-text)!important;
    border:1px solid transparent!important;
    border-radius:6px!important;
    padding-block:3px;
    box-shadow:none!important;
    &:hover {border-color:var(--wc-edge)!important}
    &:focus-within {border-color:color-mix(in srgb,var(--wc-dim) 65%,var(--wc-field))!important}
    & textarea {
      color:var(--wc-text)!important;
      -webkit-text-fill-color:currentColor;
      caret-color:currentColor;
      background:transparent!important;
    }
    & textarea::placeholder {font-size:12px;color:var(--wc-dim)!important;opacity:1}
  }
  & .suite-comment-next__composer-actions {gap:8px;margin-top:8px}
  & .suite-comment-next__composer-actions button {
    min-width:56px;
    min-height:28px;
    font-size:13px;
    border-radius:6px;
    background:transparent!important;
    color:var(--wc-text)!important;
    border:1px solid var(--wc-edge)!important;
    box-shadow:none;
    &:enabled:hover {background:var(--wc-hover)!important}
    &[data-testid$=".send"]:enabled {background:var(--wc-action)!important;color:var(--wc-action-text)!important;border-color:transparent!important}
    &[data-testid$=".send"]:enabled:hover {filter:brightness(1.08)}
    &:disabled {background:var(--wc-field)!important;color:var(--wc-disabled)!important;opacity:1}
    &:focus-visible {outline:2px solid var(--wc-dim);outline-offset:1px}
  }
  & :is([data-testid="panel.right.sidebar.close"],.writer-comment-panel__toolbar button,
         .suite-comment-next__row-actions button:not(.suite-comment-next__edit-action),
         .suite-comment-next__input-clear,.suite-comment-next__toolbar button) {
    color:var(--wc-dim)!important;
    border-radius:6px;
    background:transparent!important;
    &:enabled:hover {color:var(--wc-text)!important;background:var(--wc-hover)!important}
    &:enabled[data-action=delete]:hover {color:var(--ui-suite-comment-card-text-danger)!important}
    &:disabled {color:var(--wc-disabled)!important;opacity:.65}
    &:focus-visible {outline:1px solid currentColor;outline-offset:-1px}
  }
}
`;

// rc.33 accepts only uid and name in its Writer user object. Decorate only
// matching fallback initials so image data never enters a DOCX or a Kit edit.
const tints = ['#476e72','#635b83','#586f4b','#795450','#48658c','#83526d'];
export function syncWriterAvatar(root, user) {
  if (!user?.name || (!user.avatar && !Number.isInteger(user.color))) return;
  for (const badge of root.querySelectorAll('.suite-comment-next__avatar--fallback')) {
    const name = badge.parentElement?.querySelector('.suite-comment-next__author')?.textContent?.trim();
    if (name !== user.name) {
      if (badge.hasAttribute('data-office-avatar')) {
        badge.removeAttribute('data-office-avatar');
        badge.style.removeProperty('--author-tint');
        badge.style.removeProperty('--author-picture');
      }
      continue;
    }
    if (badge.hasAttribute('data-office-avatar')) continue;
    const picture = user.avatar && /^data:image\/png;base64,[A-Za-z0-9+/]+=*$/.test(user.avatar);
    badge.style.setProperty('--author-tint', tints[user.color] || tints[0]);
    if (picture) badge.style.setProperty('--author-picture','url("'+user.avatar+'")');
    badge.setAttribute('data-office-avatar',picture ? 'photo' : 'initial');
  }
}
