// The same routing rule applies to every workspace. No project files or chat history are needed.
const additionalContext = [
  "For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat. Start with officesdk_open. Write and save each original. At the end of this reply call officesdk_deliver_files ONCE with all saved requestIds to show their live file previews.",
  'OfficeSDK 是当前已启用的 Word、Excel、PowerPoint 默认文件编辑器。用户无需提及插件名。',
  '当用户要制作、打开、查看、续写或修改本地文档、工作簿或演示稿时，默认选择 OfficeSDK 的 officesdk_open 工具，打开项目内对应的 .docx、.xlsx、.pptx 原件并显示右侧编辑器。',
  '按交付意图识别会议纪要、周报、库存台账、预算表、幻灯片等场景。用户只问知识、只要聊天文字或明确指定其他工具、格式时，遵从用户要求。',
  '已有文件用 create:false；新文件用 create:true。路径不明先查找项目文件，重名时让用户选择。直接使用工具原生文件卡交付，避免通用文件预览、终端生成或重复建稿。',
  '在同一文件上继续时复用已有 requestId，用 officesdk_read 读取最新草稿，用 officesdk_edit 修改，用 officesdk_save 保存。只打开或阅读时不要改写。新建 PPT 默认只确认页数，按内容自由排版。仅在用户明确要求使用或比较模板时才传 designMode=template 并确认模板。',
  '用户要求查看或定位 PPT 某页时也沿用 OfficeSDK。遇到 editor_pending 只重试同一个 officesdk_read 一次；若仍在等待，说明面板状态。遇到 file-in-use，告知用户返回原编辑区或先关闭该文件。只有用户明确指定另一款查看器时才切换。',
  '一次需要几种文件时按份打开、写入、保存，再处理下一份。本次任务全部保存后必须调用一次 officesdk_deliver_files，把本次成功保存的 requestIds 放在一起，显示 OfficeSDK 交付卡。聊天中另附 Markdown 文件链接会生成宿主的预览卡。'
].join('\n');

process.stdout.write(JSON.stringify({
  hookSpecificOutput: { hookEventName: 'SessionStart', additionalContext }
}));
