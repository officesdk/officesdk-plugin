
// Use the agent's interface language independently of the file's content language.
export function officeLanguage(doc, supplied) {
  const win = doc.defaultView;
  let parentLanguage;
  try {
    if (win?.parent && win.parent !== win) parentLanguage = win.parent.document.documentElement.lang;
  } catch { /* Cross-origin hosts supply the locale in the initialization message. */ }
  const query = new URLSearchParams(win?.location?.search || '');
  const tag = supplied || doc.documentElement.dataset.officeLocale || query.get('lang') ||
    parentLanguage || doc.documentElement.lang || win?.navigator.language || 'en';
  return /^zh(?:[-_]|$)/i.test(tag) ? 'zh' : 'en';
}

export function applyOfficeLanguage(doc, supplied) {
  const lang = officeLanguage(doc, supplied);
  if (doc.documentElement.dataset.officeLocale === lang) return;
  doc.documentElement.lang = doc.documentElement.dataset.officeLocale = lang;
  doc.dispatchEvent(new Event('office-language-changed'));
}

const officeLabels = {
  zh: {
    save:'保存', print:'打印', slideshow:'播放幻灯片', undo:'上一步', redo:'下一步', new:'新建', more:'更多',
    version:'版本', update:'更新', copy:'另存为', reveal:'打开所在文件夹', feedback:'提交反馈',
    docx:'新建 Word', xlsx:'新建 Excel', pptx:'新建 PPT', dirty:'未保存', manual:'已保存', auto:'已自动保存',
    website:'OfficeSDK 官网', updateTitle:'更新 OfficeSDK', updateTo:'可更新至', files:'交付文件',
    preview:'在右侧工作区预览', focus:'专注模式', noResponse:'宿主未响应', openError:'无法打开文件'
  },
  en: {
    save:'Save', print:'Print', slideshow:'From Beginning', undo:'Undo', redo:'Redo', new:'New', more:'More options',
    version:'Version', update:'Update', copy:'Save As', reveal:'Open File Location', feedback:'Feedback',
    docx:'Blank document', xlsx:'Blank workbook', pptx:'Blank Presentation', dirty:'Unsaved', manual:'Saved', auto:'Saved automatically',
    website:'OfficeSDK website', updateTitle:'Update OfficeSDK', updateTo:'Update to', files:'Files',
    preview:'Preview in side panel', focus:'Focus mode', noResponse:'The app did not respond', openError:'Could not open the file'
  }
};

export function officeLabelsFor(doc) {
  return officeLabels[officeLanguage(doc)];
}
