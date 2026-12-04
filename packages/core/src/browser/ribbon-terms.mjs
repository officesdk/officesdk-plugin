// The SDK also uses "start" and "formula" as generic verbs and nouns. Only rename ribbon tabs.
export function officeRibbonTerms(doc, locale) {
  if (locale !== 'en-US' || doc.__officeEnglishRibbon) return;
  const word = {'Page':'Layout', 'Reference':'References'};
  const sheet = {'Start':'Home', 'Page':'Page Layout', 'Formula':'Formulas'};
  const selector = '.toolbar-ribbon-header__tabs .ui-tabs__tab-label';
  const apply = node => {
    if (node.childElementCount || !node.matches(selector+', '+selector+' > span')) return;
    const labels = node.classList.contains('toolbar-ribbon-header__tab-label') ? word : sheet;
    const text = labels[node.textContent.trim()];
    if (text) node.textContent = text;
  };
  const refresh = root => {
    if (root.nodeType !== 1) return;
    apply(root);
    root.querySelectorAll(selector+', '+selector+' > span').forEach(apply);
  };
  const observer = new MutationObserver(changes => {
    for (const change of changes) {
      for (const node of change.addedNodes) {
        if (node.nodeType === 1) refresh(node);
        else if (node.parentElement) apply(node.parentElement);
      }
    }
  });
  doc.__officeEnglishRibbon = true;
  observer.observe(doc.documentElement, {childList:true,subtree:true});
  refresh(doc.documentElement);
}
