// The Sheet and Writer run in a same-origin child document. Keep both theme roots in sync.
(() => {
  const root = document.documentElement;
  const media = matchMedia('(prefers-color-scheme: dark)');
  let hostTheme, hostLocale;
  function language(tag) {
    const lang = /^zh(?:[-_]|$)/i.test(tag) ? 'zh' : 'en';
    const changed = root.dataset.officeLocale !== lang;
    root.lang = root.dataset.officeLocale = lang;
    if (changed) document.dispatchEvent(new Event('office-language-changed'));
  }
  function apply() {
    const scheme = hostTheme || (media.matches ? 'dark' : 'light');
    root.dataset.officeTheme = root.style.colorScheme = scheme;
    language(hostLocale || navigator.language);
    const inner = document.querySelector('#editor-root > iframe')?.contentDocument;
    if (!inner?.head) return;
    inner.documentElement.lang = root.lang;
    inner.documentElement.dataset.officeTheme = inner.documentElement.style.colorScheme = scheme;
    const style = document.getElementById('office-zcode-workspace-theme');
    if (style && !inner.getElementById(style.id)) inner.head.append(inner.importNode(style,true));
  }
  addEventListener('message', event => {
    if (event.source !== parent || event.data?.jsonrpc !== '2.0') return;
    const ctx = event.data.result?.hostContext || (event.data.method === 'ui/notifications/host-context-changed' ? event.data.params : null);
    if (!ctx) return;
    if (ctx.locale) hostLocale = ctx.locale;
    if (ctx.theme === 'dark' || ctx.theme === 'light') hostTheme = ctx.theme;
    apply();
  });
  media.addEventListener('change', apply);
  addEventListener('DOMContentLoaded', () => {
    const editor = document.getElementById('editor-root');
    if (editor) {
      new MutationObserver(apply).observe(editor,{childList:true});
      editor.addEventListener('load', event => {
        if (event.target.matches?.('iframe')) apply();
      }, true);
    }
    apply();
  }, {once:true});
  apply();
})();
