import {applyOfficeLanguage} from '../../../../packages/workspace/ui-locale.mjs';
const systemTheme = matchMedia('(prefers-color-scheme: dark)');
let clientTheme;
const hostColors = {
  '--color-background-primary': '--office-surface',
  '--color-background-secondary': '--office-canvas',
  '--color-background-tertiary': '--office-hover',
  '--color-text-primary': '--office-text',
  '--color-text-secondary': '--office-muted',
  '--color-border-primary': '--office-border',
  '--color-ring-primary': '--office-focus',
};
function apply() {
  const root = document.documentElement;
  root.dataset.officeTheme = clientTheme ?? (systemTheme.matches ? 'dark' : 'light');
  root.dataset.officeThemeSource = clientTheme ? 'client' : 'system';
}
export function applyHostContext(context = {}) {
  if (context.locale || !document.documentElement.dataset.officeLocale) applyOfficeLanguage(document, context.locale || navigator.language);
  if ('theme' in context) clientTheme = ['light', 'dark'].includes(context.theme) ? context.theme : undefined;
  if (context.styles && 'variables' in context.styles) {
    const vars = context.styles.variables || {};
    const font=vars['--font-text-md-size'];
    if(font&&CSS.supports('font-size',font))document.documentElement.style.setProperty('--office-client-font',font);
    for (const [source, target] of Object.entries(hostColors)) {
      const value = vars[source];
      if (
        typeof value === 'string' &&
        /^(#|rgba?\(|hsla?\(|oklch\(|color\()/i.test(value) &&
        CSS.supports('color', value)
      )
        document.documentElement.style.setProperty(target, value);
      else document.documentElement.style.removeProperty(target);
    }
  }
  apply();
}
systemTheme.addEventListener('change', apply);
apply();
