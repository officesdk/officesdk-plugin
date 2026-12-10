// Host adapters set data-office-theme on the editor without reloading the document.
// Ribbon popovers can be portalled outside the editor root.
const ribbonChrome = 'html[data-office-theme=dark] :is(.toolbar-root,.toolbar-single-line,.toolbar-more-menu__panel,.toolbar-collapsed-section-panel,.toolbar-extra-menu__panel,.editor-left-panel__header)';
export const workspaceSurfaces = `
@media screen {
  :root[data-office-theme=dark] {color-scheme:dark;--office-panel:#232528;--office-workspace:#191b1e;--office-label:#ebedf0;--office-secondary:#bac1ca;--office-divider:#40444b;--office-hover:#363a41}
  html[data-office-theme=dark] body {background:var(--office-workspace)}
  html[data-office-theme=dark] .ppt-shell__workspace:has(#ppt-editor-main[inert]) div:has(> [data-component="slide-thumbnail-list"]) {background-color:var(--office-panel)}
  html[data-office-theme=dark] :is(.writer-next-workbench__body,.writer-next-workbench__viewport,.writer-document-preview,.writer-document-preview__scroll,.writer-document-preview__render-surface,.ppt-shell__canvas,.ppt-shell__workspace) {background-color:var(--office-workspace)!important}
  html[data-office-theme=dark] :is(.toolbar-ribbon-header,.toolbar-ribbon-header__tabs,.toolbar-single-line,.toolbar-root,.editor-statusbar,.editor-left-panel,.writer-next-workbench__left-panel,.ppt-shell__navigator,.ppt-shell__statusbar) {background-color:var(--office-panel)!important;color:var(--office-label);border-color:var(--office-divider)}
  html[data-office-theme=dark] :is(.office-writer-outline,.ui-dialog,.ui-dropdown-menu) {background-color:var(--office-panel);color:var(--office-secondary);border-color:var(--office-divider)}
  html[data-office-theme=dark] :is(.writer-document-preview__page,.writer-document-preview__page-content,svg[data-paint-key^="page:"],#ppt-editor-main svg,.sm-sheet-canvas-wrapper) {color-scheme:light}
  html[data-office-theme=dark] :is(#office-toolbar,header:has(#officeWebsite),#notice:not([hidden]),dialog) {background-color:var(--office-panel);color:var(--office-label);border-color:var(--office-divider)}
  :is(html[data-office-theme=dark],body[data-ds-dark-theme]) :is(.office-change-rail,.office-change-rail header,.office-change) {color-scheme:dark;background-color:var(--office-panel,#232528);color:var(--office-label,#ebedf0);border-color:var(--office-divider,#40444b)}
  :is(html[data-office-theme=dark],body[data-ds-dark-theme]) .office-change-rail :is(button,.office-change-meta,.office-change-description){color:var(--office-secondary,#bac1ca)}
  html[data-office-theme=dark] :is(#officeWebsite,.sbp-website) img {filter:invert(1);opacity:.86}
  html[data-office-theme=dark] [data-office-save-state]:not([data-office-save-state=dirty]){color:var(--office-secondary)}
  ${ribbonChrome} {
    --office-glyph:#d4dae1; --office-glyph-disabled:#8e98a5;
    --ui-toolbar-button-icon-color-default:var(--office-glyph);
    --ui-toolbar-button-icon-color-disable:var(--office-glyph-disabled);
    --ui-color-background-frame-white:var(--office-panel);
    --ui-color-text-gray-primary:var(--office-label);
    --ui-color-border-outline-default:var(--office-divider);
  }
  ${ribbonChrome} :is(.ui-toolbar-button__icon,.ui-toolbar-button__chevron,.ui-button__icon,.editor-left-panel__header-icon,.toolbar-more-menu__icon,.toolbar-extra-menu__icon) {color:var(--office-glyph)!important}
  ${ribbonChrome} :is([data-active=true],[aria-pressed=true],[aria-selected=true]) {--office-glyph:#f3f5f8}
  ${ribbonChrome} :is(:disabled,.is-disabled,[aria-disabled=true],[data-disabled=true]) {--office-glyph:var(--office-glyph-disabled)}
  /* Writer ships its neutral glyphs as SVG images with baked-in dark ink.
     Only the icon artwork is filtered. Colour-picker swatches and document imagery keep their paints. */
  ${ribbonChrome} :is(.ui-toolbar-button__icon>img,.ui-button__icon img,img.editor-left-panel__header-icon,img.toolbar-input-number__prefix-icon,img.toolbar-collapsed-section-trigger__icon,img.toolbar-more-menu__icon,img.ui-toolbar-button__chevron-icon) {
    filter:invert(1) hue-rotate(180deg) brightness(1.12);
  }
  ${ribbonChrome} :is(:disabled,.is-disabled,[aria-disabled=true],[data-disabled=true]) :is(.ui-toolbar-button__icon>img,.ui-button__icon img,.toolbar-input-number__prefix-icon) {opacity:.60!important}
  ${ribbonChrome} :is(svg.ui-toolbar-button__chevron-icon,.editor-left-panel__close-icon,.ui-button__icon svg,.ui-toolbar-button__icon svg,.toolbar-more-menu__icon) [fill="#41464b" i] {fill:var(--office-glyph);fill-opacity:1}
  ${ribbonChrome} :is(svg.ui-toolbar-button__chevron-icon,.ui-button__icon svg,.ui-toolbar-button__icon svg,.toolbar-more-menu__icon) [stroke="#41464b" i] {stroke:var(--office-glyph);stroke-opacity:1}
  ${ribbonChrome} .ui-checkbox-field {
    --ui-checkbox-label-color-default:var(--office-label);
    --ui-checkbox-label-color-disable:#949da8;
    --ui-checkbox-container-color-default:#292c31;
    --ui-checkbox-container-color-hover:#343a42;
    --ui-checkbox-container-border-color-default:#89939f;
    --ui-checkbox-container-border-color-hover:#b7c2cf;
    --ui-checkbox-container-color-disable:#282b30;
    --ui-checkbox-container-border-color-disable:#59616b;
    --ui-checkbox-indicator-check-color:#172536;
    --ui-checkbox-indicator-mixed-color:#172536;
    --ui-checkbox-indicator-check-disable-color:#ccd2da;
    --ui-checkbox-indicator-mixed-disable-color:#ccd2da;
  }
  ${ribbonChrome} .ui-checkbox-field:has(.ui-checkbox:is([data-state=checked],[data-state=indeterminate])) {
    --ui-checkbox-container-color-default:#99bded;--ui-checkbox-container-color-hover:#afcefa;
    --ui-checkbox-container-border-color-default:#99bded;--ui-checkbox-container-border-color-hover:#afcefa;
    --ui-checkbox-container-color-disable:#535c68;
  }
  ${ribbonChrome} .ui-checkbox:focus-visible {outline:2px solid var(--office-focus,#91beff);outline-offset:-1px}
  /* Sheet samples these CSS classes before drawing its coordinate headers onto canvas. */
  html[data-office-theme=dark] :is(.sm-sheet-rowHeader-normal,.sm-sheet-columnHeader-normal) {--ui-color-background-frame-subtle:#f7f7f7}
  html[data-office-theme=dark] .sm-sheet-corner-triangle-normal {--ui-color-border-divider-light:rgba(65,70,75,.2)}
  /* Keep the formula editor in the worksheet's light palette. */
  html[data-office-theme=dark] #editor-root .fx-editor-wrap {
    color-scheme:light;
    --office-panel:#fff;--office-workspace:#f7f7f7;--office-label:#41464b;
    --office-secondary:rgba(65,70,75,.8);--office-disabled:rgba(65,70,75,.3);
    --office-divider:rgba(65,70,75,.2);--office-hover:rgba(65,70,75,.05);--office-focus:#5da4e3;
    --ui-color-text-gray-strong:#2c3033;--ui-color-text-gray-primary:#41464b;
    --ui-color-text-gray-medium:rgba(65,70,75,.8);--ui-color-text-gray-secondary:rgba(65,70,75,.6);
    --ui-color-text-gray-disable:rgba(65,70,75,.3);--ui-color-background-frame-white:#fff;
    --ui-color-background-frame-muted:#f9f9f9;--ui-color-background-frame-subtle:#f7f7f7;
    --ui-color-background-frame-tertiary:#f1f1f1;--ui-color-background-frame-hover:rgba(65,70,75,.05);
    --ui-color-background-frame-selected:rgba(65,70,75,.1);--ui-color-background-frame-active:rgba(65,70,75,.05);
    --ui-color-border-divider-lighter:rgba(65,70,75,.1);--ui-color-border-divider-light:var(--office-divider);
    --ui-color-border-outline-default:rgba(65,70,75,.1);--ui-color-border-outline-hover:var(--office-divider);
    --ui-color-border-outline-selected:var(--office-focus);
    color:var(--office-label);
  }
  html[data-office-theme=dark] #editor-root :is(.fx-editor-wrap,.fx-main) {background-color:#fff!important}
  html[data-office-theme=dark] #editor-root .ui-tabs__scroll-button {
    --ui-tabs-scroll-button-background:var(--office-panel);
    --ui-tabs-scroll-button-shadow-left:2px 0 4px #0003;
    --ui-tabs-scroll-button-shadow-right:-2px 0 4px #0003;
  }
  html[data-office-theme=dark] #editor-root .toolbar-single-line .ui-select__trigger {
    --ui-select-trigger-background-default:var(--office-panel);
    --ui-select-trigger-background-hover:var(--office-hover);
    --ui-select-trigger-background-active:var(--office-hover);
    --ui-select-trigger-border-color-default:var(--office-divider);
    --ui-select-trigger-border-color-hover:var(--office-secondary);
    --ui-select-trigger-border-color-active:var(--office-focus);
    --ui-select-trigger-color:var(--office-label);
    --ui-select-icon-color:var(--office-secondary);
  }
  html[data-office-theme=dark] #editor-root .sm-sheet-footer {
    background-color:var(--office-panel);
    color:var(--office-label);
    --ui-color-background-frame-white:var(--office-hover);
    --ui-color-text-gray-medium:var(--office-label);
    --ui-color-text-gray-secondary:var(--office-secondary);
    --ui-color-border-divider-light:var(--office-divider);
    --ui-palette-gray-alpha-5:#ffffff12;
    --ui-palette-gray-alpha-10:#ffffff20;
  }
  html[data-office-theme=dark] #editor-root :is(.sm-sheet-footer .ui-button,.ui-tabs__scroll-button-control) {
    --ui-tabs-scroll-button-icon-color-default:var(--office-secondary);
    --ui-button-icon-color:var(--office-secondary);
    --ui-button-icon-color-hover:var(--office-label);
    --ui-button-icon-color-active:var(--office-label);
    --ui-button-icon-color-disable:var(--office-disabled);
    --ui-button-container-background-hover:var(--office-hover);
    --ui-button-container-background-active:var(--office-divider);
  }
  /* The ribbon and portalled style list set their palette aliases inline. */
  html[data-office-theme=dark] :is(.ui-preset-gallery-select,.ui-preset-gallery-select__dropdown-panel):has([data-role=style-preview-text]) {
    --ui-preset-gallery-select-container-color-default:var(--office-panel)!important;
    --ui-preset-gallery-select-container-color-hover:var(--office-panel)!important;
    --ui-preset-gallery-select-container-border-color-default:var(--office-divider)!important;
    --ui-preset-gallery-select-container-border-color-hover:var(--office-secondary)!important;
    --ui-preset-gallery-select-item-color-default:transparent!important;
    --ui-preset-gallery-select-item-color-hover:var(--office-hover)!important;
    --ui-preset-gallery-select-item-color-active:var(--office-hover)!important;
    --ui-preset-gallery-select-item-color-press:var(--office-divider)!important;
    --ui-preset-gallery-select-item-border-color-hover:var(--office-secondary)!important;
    --ui-preset-gallery-select-item-border-color-active:var(--office-focus,#91beff)!important;
    --ui-preset-gallery-select-item-border-color-press:var(--office-focus,#91beff)!important;
    --ui-preset-gallery-select-dropdown-trigger-color-default:var(--office-panel)!important;
    --ui-preset-gallery-select-dropdown-trigger-color-hover:var(--office-hover)!important;
    --ui-preset-gallery-select-dropdown-trigger-color-active:var(--office-hover)!important;
    --ui-preset-gallery-select-dropdown-trigger-color-press:var(--office-divider)!important;
    --ui-preset-gallery-select-dropdown-trigger-icon-color-default:var(--office-secondary)!important;
  }
  /* Writer supplies each run's document colour inline. Lift only the preview ink, retaining its hue and typography. */
  html[data-office-theme=dark] .ui-preset-gallery-select__item [data-role=style-preview-text] {
    -webkit-text-fill-color:var(--office-label);
    -webkit-text-fill-color:oklch(from currentColor max(l, .84) c h);
  }
  html[data-office-theme=dark] .toolbar-font-select__search {
    --ui-input-container-background-default:var(--office-panel);
    --ui-input-container-background-hover:var(--office-hover);
    --ui-input-container-background-focus:var(--office-panel);
    --ui-input-container-border-color-default:var(--office-divider);
    --ui-input-container-border-color-hover:var(--office-secondary);
    --ui-input-container-border-color-focus:var(--office-focus,#91beff);
    --ui-input-field-color-default:var(--office-label);
    --ui-input-field-color-placeholder:var(--office-secondary);
    --ui-input-field-color-selection:#355477;
    --ui-input-affix-color:var(--office-secondary);
    --ui-input-clear-button-background-default:var(--office-hover);
    --ui-input-clear-button-background-hover:var(--office-divider);
    --ui-input-clear-button-background-press:var(--office-divider);
    --ui-input-clear-button-icon-color:var(--office-label);
  }
  ${ribbonChrome} .ui-input-number {
    --ui-input-number-container-color-default:#2c2f34;
    --ui-input-number-container-color-hover:#34383e;
    --ui-input-number-container-color-focus:#2c2f34;
    --ui-input-number-container-border-color-default:#575e68;
    --ui-input-number-container-border-color-hover:#82909e;
    --ui-input-number-container-border-color-focus:#91beff;
    --ui-input-number-container-shadow-default:none;
    --ui-input-number-container-shadow-hover:none;
    --ui-input-number-container-shadow-focus:none;
    --ui-input-number-input-color-default:var(--office-label);
    --ui-input-number-input-color-placeholder:var(--office-secondary);
    --ui-input-number-affix-color:var(--office-secondary);
    --ui-input-number-stepper-button-border-color:var(--office-divider);
    --ui-input-number-stepper-button-background-default:transparent;
    --ui-input-number-stepper-button-background-disabled:transparent;
    --ui-input-number-stepper-button-background-hover:#414750;
    --ui-input-number-stepper-button-background-press:#515863;
    --ui-input-number-stepper-icon-color-default:var(--office-glyph);
    --ui-input-number-stepper-icon-color-disabled:var(--office-glyph-disabled);
  }
  ${ribbonChrome} .ui-input-number[data-disabled=true] {--ui-input-number-input-color-default:var(--office-glyph-disabled);--ui-input-number-affix-color:var(--office-glyph-disabled)}
  html[data-office-theme=dark] .editor-toast.ui-toast {
    --ui-toast-container-background:var(--office-panel);
    --ui-toast-container-border-color:var(--office-divider);
    --ui-toast-title-color:var(--office-label);
    --ui-toast-description-color:var(--office-secondary);
  }
  html[data-office-theme=dark] :is(.toolbar-more-menu__panel,.toolbar-collapsed-section-panel,.toolbar-extra-menu__panel) {background:var(--office-panel);color:var(--office-label);border-color:var(--office-divider)}

}`;
