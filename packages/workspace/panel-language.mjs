// Only bind plugin-owned UI. File names, user input and document contents are never traversed.
export function bindPanelLanguage(doc, selector) {
  const translations = {
    '文件操作':'File commands','工作区文件':'Workspace files','文件路径':'File path','工作区文件路径':'Workspace file path','选择工作区文件':'Choose a workspace file','选择文件…':'Choose a file…','办公文件名':'File name','文件名.docx':'File name.docx',
    '打开':'Open','新建':'New','保存':'Save','另存为':'Save As','保存副本':'Save a Copy','复制磁盘原件':'Copy the original file','自动保存':'AutoSave','引用到对话':'Add to chat','关闭文件':'Close File','更多':'More options','插件更新':'Update OfficeSDK','准备就绪':'Ready','正在打开…':'Opening…','确认':'OK','取消':'Cancel',
    '查看待审修改':'Review changes','待审修改':'Changes','有未保存修改':'Unsaved changes','已打开':'Opened','已关闭':'Closed','从第一页放映':'From Beginning','专注模式':'Focus','放映':'Slide Show','打印':'Print','自定义快速访问工具栏':'Customize Quick Access Toolbar','快捷工具栏':'Quick Access Toolbar',
    '页数':'Number of slides','演示页数':'Number of slides','风格':'Theme','蓝色品牌':'Brand blue','空白幻灯片':'Blank slide','空白演示':'Blank Presentation','通用演示':'General presentation','团队汇报':'Team update','团队工作汇报':'Team update','培训分享':'Training','培训与经验分享':'Training','确认并创建':'Create','确认创建':'Create',
    '正在连接 OfficeSDK…':'Connecting to OfficeSDK…','正在连接 ZCode…':'Connecting to ZCode…','OfficeSDK 官网':'OfficeSDK website','OfficeSDK 原件编辑器':'OfficeSDK editor','OfficeSDK 原生编辑区':'OfficeSDK editor','接回编辑':'Resume editing','选择并授权此文件':'Choose a file and grant access','加载磁盘版本':'Load the saved version','副本文件名':'Copy file name','选择其他位置…':'Choose another location…',
    '打开失败':'Could not open the file.','打开所在文件夹失败':'Could not open the file location.','编辑器响应超时':'The editor did not respond.','未收到保存回执':'The app did not confirm the save.','原件只读':'This file is read-only.','插件操作失败':'The plugin could not complete the operation.','此格式缺少本地编辑器':'The editor for this file type is unavailable.','内置资源校验失败':'Could not verify an editor resource.','编辑器版本校验失败':'Could not verify the editor version.','原件已有新版本，当前修改仍在编辑器中':'The file has changed on disk. Your edits are still in the editor.','宿主未能保存原件':'The app could not save the original file.','未知宿主操作':'The app does not support this action.','未知文档资源':'Unknown document resource.','此文档操作未注册':'This document action is unavailable.','Codex 未返回原件':'Codex did not return the original file.','宿主尚未载入此版本的 OfficeSDK':'The app has not loaded this version of OfficeSDK.','编辑器正在打开':'Opening the editor…','Antigravity 未返回这个原件的二进制内容':'Antigravity did not return the contents of the original file.','未收到 Antigravity 文件视图信息':'Antigravity did not provide a file view.','宿主未授权写回':'The app has not granted permission to save this file.','原件已被其他程序修改。草稿保留，请重新核对文件':'Another app changed this file. Review the original before saving your draft.','Antigravity 未确认原件写入':'Antigravity did not confirm the save.','当前面板无法向聊天发送任务，请在会话旁打开原件后重试。':'Open the file next to its chat and try again.','Antigravity 未接收这条修改请求，请重试。':'Antigravity did not receive the edit request. Try again.',
    '请选择一处可编辑的内容':'Select editable content.','聊天未接收这条修改请求，请重新提交':'The chat did not receive the edit request. Try again.','已恢复未保存的修改':'Unsaved changes restored','操作失败':'The operation failed.','编辑器连接中断，正在重新连接…':'Reconnecting to the editor…','编辑器地址无效':'Invalid editor address','已复制磁盘原件':'Original file copied','当前文件和选区已加入下一轮对话':'File and selection added to chat','此更新包已移除':'This update is no longer available'
  };
  const inverse=Object.fromEntries(Object.entries(translations).map(([zh,en])=>[en,zh]));
  const originals=new WeakMap();
  const english=()=>!/^zh(?:[-_]|$)/i.test(doc.documentElement.lang);
  function message(value) {
    if (!english() || typeof value!=='string') return value;
    if(translations[value]) return translations[value];
    for(const [prefix,en] of [['宿主未响应 ','The app did not respond: '],['已保存 ','Saved '],['副本已保存','Copy saved'],['已新建 ','Created '],['已另存为 ','Saved as '],['办公目录 ','Workspace '],['编辑器加载失败：','Could not load the editor: ']]) if(value.startsWith(prefix))return en+value.slice(prefix.length);
    return value;
  }
  function render() {
    for(const el of doc.querySelectorAll(selector)) {
      const attrs=originals.get(el)||{};
      for(const key of ['title','aria-label','placeholder']) {
        if(!el.hasAttribute(key))continue;
        const value=el.getAttribute(key);
        if(translations[value])attrs[key]=value;
        if(attrs[key])el.setAttribute(key,english()?translations[attrs[key]]:attrs[key]);
      }
      originals.set(el,attrs);
      for(const n of el.childNodes) if(n.nodeType===3){
        const current=n.nodeValue.trim();
        if(translations[current])originals.set(n,current);
        const zh=originals.get(n)||inverse[current];
        if(zh)n.nodeValue=n.nodeValue.replace(current,english()?translations[zh]:zh);
      }
    }
  }
  render();
  doc.addEventListener('office-language-changed',render);
  return message;
}
