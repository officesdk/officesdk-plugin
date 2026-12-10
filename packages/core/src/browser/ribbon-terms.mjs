// The SDK also uses "start" and "formula" as generic verbs and nouns. Only rename ribbon tabs.
export function officeRibbonTerms(doc, locale) {
  if (doc.__officeEnglishRibbon) return;
  const english = locale === 'en-US';
  const word = {'Page':'Layout', 'Reference':'References'};
  const sheet = {'Start':'Home', 'Page':'Page Layout', 'Formula':'Formulas'};
  const selector = '.toolbar-ribbon-header__tabs .ui-tabs__tab-label';
  const tabs = selector + ', ' + selector + ' > span';
  const fonts = '.toolbar-font-select__menu .ui-menu__group-label';
  const elements = english ? tabs + ', ' + fonts : fonts;
  const apply = node => {
    if (node.matches(fonts)) {
      if (node.textContent.trim() === 'font.search.results.{arg1}') {
        node.textContent = english ? 'Search results' : '搜索结果';
      }
      return;
    }
    if (!english || node.childElementCount || !node.matches(tabs)) return;
    const labels = node.classList.contains('toolbar-ribbon-header__tab-label') ? word : sheet;
    const text = labels[node.textContent.trim()];
    if (text) node.textContent = text;
  };
  const refresh = root => {
    if (root.nodeType !== 1) return;
    apply(root);
    root.querySelectorAll(elements).forEach(apply);
  };
  const observer = new MutationObserver(changes => {
    for (const change of changes) {
      if (change.type === 'characterData' && change.target.parentElement) apply(change.target.parentElement);
      for (const node of change.addedNodes) {
        if (node.nodeType === 1) refresh(node);
        else if (node.parentElement) apply(node.parentElement);
      }
    }
  });
  doc.__officeEnglishRibbon = true;
  observer.observe(doc.documentElement, {childList:true,subtree:true,characterData:true});
  refresh(doc.documentElement);
}
