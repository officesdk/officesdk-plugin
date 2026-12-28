# OfficeSDK 更新日志

每个版本一节，写给安装和使用插件的人看。没定版的改动先记在「未发布」下，定版时改成版本号和日期。

新版本按[发布前确认更新说明](../../docs/NPM.md#发布前确认更新说明)执行。每个明确功能单列一条，纯修复或维护版采用约定的一句说明。发布前确认版本号、渠道和完整中英文文案，将确认稿放在该版本的「### 更新要点」和「### Highlights」中，两种语言逐条对应。运行 `node scripts/whats-new.mjs` 同步随包说明。

## 未发布

## 1.0.14 — 2026-12-28

### 更新要点

- **优化排版格式检查流程** — Word、Excel 和 PPT 新稿保存时自动检查排版、公式和文件结构。
- **跨文件同步** — 把表格/文稿/幻灯片内容同步到相关文件。首次同步后记住关联，下次说「同步更新一下」即可。来源、目标或修改意图不明确时，先请你选择。

### Highlights

- **Improved layout and formatting checks** — OfficeSDK automatically checks layout, formulas, and file structure when it saves new Word, Excel, and PowerPoint files.
- **Cross-file updates** — Sync content across spreadsheets, documents, and presentations. OfficeSDK remembers which files are linked after the first sync. Next time, just say “Sync again.” If the source, destination, or intended change is unclear, OfficeSDK asks you to choose first.

## 1.0.13 — 2026-12-28

### 更新要点

- 支持 DeepSeek Harness 0.4。

### Highlights

- Added support for DeepSeek Harness 0.4.

## 1.0.12 — 2026-12-24

### 更新要点

- **PPT Skill 能力增强** — 升级至 v1.1，优化幻灯片排版、图表设计及已有演示文稿的续编能力。
- **支持本地文件拖拽打开** — 将文件直接拖入编辑区即可打开，也可通过「更多」菜单选择本地文件。
- **新增 PDF 阅读** — 支持在编辑器内直接查看、翻页和缩放 PDF 文件。
- **UI/UX 优化** — 统一编辑器组件样式，优化工具栏、按钮、弹窗、批注及深浅色模式下的视觉表现，提升文档编辑与交互体验。

### Highlights

- **PPT Skill v1.1** — Improved slide layouts, chart design, and support for editing existing presentations.
- **Drag and drop local files** — Drag files into the editor to open them, or choose a local file from the More menu.
- **PDF viewing** — View PDFs directly in the editor, turn pages, and zoom in or out.
- **UI/UX improvements** — Refined component styling across toolbars, buttons, dialogs, and comments for a more consistent editing experience in both light and dark modes.

## 1.0.11 — 2026-12-23

### 更新要点

- 部分已知问题修复

### Highlights

- Fixed some known issues.

## 1.0.10 — 2026-12-14

### 更新要点

- Word 新增中文公文排版，支持预印套打和电子红头。新生成的电子红头可直接点击修改机关名称。
- 新增 Excel 技能，可创建台账和预算表、按单元格修改原表，并核对公式与合计。
- 修复升级到 DeepSeek Harness（DSH）0.3.0-rc.1 后插件无法加载的问题，继续支持 DSH 0.2.2-rc.5。

### Highlights

- Word now supports Chinese official documents with preprinted or digital letterheads. On new digital letterheads, click the agency name to edit it.
- The new Excel skill creates trackers and budgets, updates individual cells, and checks formulas and totals.
- Fixed a loading issue after upgrading to DeepSeek Harness (DSH) 0.3.0-rc.1. DSH 0.2.2-rc.5 remains supported.

## 1.0.9 — 2026-12-11

### 更新要点

- 部分已知问题修复

### Highlights

- Fixed some known issues.

## 1.0.8 — 2026-12-11

### 更新要点

- 部分已知问题修复

### Highlights

- Fixed some known issues.

## 1.0.7 — 2026-12-10

### 更新要点

- 升级 Word、Excel 和 PowerPoint 编辑引擎至 OfficeSDK Core 0.3.0-rc.33。
- 优化其他已知问题。

### Highlights

- Updated the Word, Excel, and PowerPoint editing engines to OfficeSDK Core 0.3.0-rc.33.
- Fixed other known issues.

## 1.0.6 — 2026-12-09

### 更新要点

- 新增 PPT Skill 1.0。按内容规划每页，复用已有母版，生成可编辑的图表和表格，还能添加演讲者备注和点击动画。更新关联数据时会保留手动修改的标题。
- 新建演示文稿时，默认只需确认页数。OfficeSDK 会根据主题、听众和内容安排版式。你仍可指定模板，或要求比较不同模板。
- 优化 Word、Excel 和 PPT 的 AI 选区编辑。选中文字、单元格或幻灯片对象后，可以直接让 AI 修改所选内容，并核对修改前后的变化。
- Excel 会根据目标区域自动向右扩列，已有单元格和公式引用保持原位。整表摘要可识别仅含公式的末列。AI 改写选区后会重新读取单元格，核对写入结果。
- 统一 Word、Excel 和 PPT 文件卡片的图标和文字大小，标题与副标题作为整体与图标居中对齐。悬停在专注图标上时，按钮向左展开并显示「专注模式」。悬停在文件夹上时，图标切换为打开状态。两个操作都不再显示选中底色。
- 改进 12 款 Agent 客户端的安装引导。首次下载时，若官网资源不可用，安装器会尝试从 GitHub 获取相应文件。需要导入、启用或重启时，安装器会说明下一步，并提示如何在新对话中验证插件。
- 改进 macOS 和 Windows 上的安装适配。WorkBuddy 限制聊天内安装时，会明确提示未安装，并在策略允许时提供系统终端命令。修复了 Windows 路径含空格时命令可能失效的问题。
- Hermes 市场版每次调用时读取当前配置，限制安装和引擎自检进程可读取的环境变量，并移除本地安装包更新入口。

### Highlights

- PPT Skill 1.0 organizes content into slides and reuses existing slide masters. It can create editable charts and tables, add speaker notes and on-click animations, and preserve titles you’ve edited when linked data changes.
- By default, OfficeSDK asks you to confirm only the slide count when you start a presentation. OfficeSDK chooses layouts based on your topic, audience, and content. You can still request a specific template or compare several options.
- Improved AI editing in Word, Excel, and PowerPoint. Select text, cells, or slide objects, ask AI to edit the selection, and compare the result with the original.
- Excel adds columns as needed without moving existing cells or changing formula references. Sheet summaries now detect trailing columns that contain only formulas. After an AI edit, OfficeSDK reads the selected cells back to verify the changes.
- Word, Excel, and PowerPoint file cards now use consistent icon and text sizes. The title and subtitle are centered together alongside the file icon. Hover over the focus icon to expand the control to the left and reveal the Focus Mode label. The folder icon opens on hover. Neither action shows a selection background.
- Improved setup instructions for 12 agent apps. If the initial download from the OfficeSDK website fails, the installer tries GitHub. The installer explains when to import a package, enable a plugin, or restart the app, then shows you how to check the plugin in a new chat.
- Improved installation on macOS and Windows. If WorkBuddy blocks installation in chat, the installer reports that setup is incomplete and provides a terminal command where policy allows. Fixed an issue that could break the Windows command when a path contained spaces.
- The Hermes marketplace plugin reads the active configuration on each call and limits which environment variables the installer and engine checks can access. The option to update from a local package has been removed.

## 1.0.5 — 2026-12-04

### 更新要点

- 部分已知问题的修复

### Highlights

- Fixes for some known issues.

## 1.0.4 — 2026-12-04

### 更新要点

- 修复在 DeepSeek Harness 中创建 Excel 表格时，缩放后 AI 选区偏离目标单元格的问题。
- 在 npm 包的安装说明中加入可直接发送给 Agent 的命令 `npx --yes @officesdk/officesdk-plugin@latest`。

### Highlights

- Fixed an issue in DeepSeek Harness where the AI selection outline could miss its target cells when creating a workbook at a different zoom level.
- Added the command `npx --yes @officesdk/officesdk-plugin@latest` to the npm package README so you can paste it directly into your agent’s chat.

## 1.0.3 — 2026-12-03

### 更新要点

- 中英文界面跟随客户端语言切换，菜单、按钮和操作提示使用同一种语言。
- 编辑器和聊天文件卡跟随客户端的浅色或深色主题，文档、表格和幻灯片保留原有配色。
- 改进文件打开、切换和保存体验，选中文字、单元格或幻灯片元素即可继续使用 AI 编辑。
- 扩展多款 Agent 客户端的适配，根据宿主能力选择文件页签、聊天卡片和专注模式的呈现方式。
- 统一工具栏、下拉菜单和文件卡片的图标、间距与对齐，让常用操作更容易找到。

### Highlights

- Menus, buttons, and prompts now follow your client’s language, with support for Chinese and English.
- The editor and chat cards follow your client’s light or dark theme while preserving the colors in your files.
- Opening, switching, and saving files is smoother. Select text, cells, or a slide element to edit it with AI.
- OfficeSDK now adapts file tabs, chat cards, and focus mode to the features each supported agent provides.
- Toolbars, menus, and file cards now use consistent icons, spacing, and alignment so common actions are easier to find.

## 1.0.2 — 2026-11-30

### 更新要点

- Word 和 PPT 生成效果优化。
- 修复部分已知问题。

### Highlights

- Improved document generation in Word and PowerPoint.
- Fixed some known issues.

## 1.0.1 — 2026-11-27

### 更新要点

- Word 和 PPT 生成效果优化。
- 修复部分已知问题。

### Highlights

- Improved document generation in Word and PowerPoint.
- Fixed some known issues.

## 1.0.0 — 2026-11-26

### 更新要点

- 新增 Word 默认风格，会议纪要、工作周报和项目计划等常用文档可直接按场景起草。
- 新增 PPT 默认风格，可用于团队工作汇报、员工培训和经验分享，也可从空白幻灯片开始。

### Highlights

- New default styles for Word help you draft meeting minutes, weekly reports, project plans, and other everyday documents.
- New default styles for PowerPoint let you create team updates, training decks, and knowledge-sharing presentations, or start with a blank slide.

## 0.0.3 — 2026-11-25

### 更新要点

- 部分已知问题的修复

### Highlights

- Fixes for some known issues.

## 0.0.2 — 2026-11-24

### 更新要点

- 聊天框输入文字时，占位提示会隐藏，中文输入法组字也能看清。
- 带编辑引用的消息会显示文档名和修改指令，重新打开已有会话也能看到。
- 聊天框里有未发送的草稿时，仍可从文档选区发送局部修改，草稿会保留。
- 滚动聊天时，「正在编辑」一行会模糊下方经过的文字，在深色和浅色主题中都清晰可读。

### Highlights

- The chat placeholder disappears as you type, including while composing Chinese characters.
- Messages with an edit reference show the filename and your request, even when you reopen an existing conversation.
- Send an edit from a document selection while keeping an unfinished draft in chat.
- The editing status above the chat box stays readable as messages scroll behind it in both light and dark themes.

## 0.0.1 — 2026-11-24

### 更新要点

- 在 Word、Excel 或 PPT 中选中内容即可发起局部修改。聊天消息显示文档名，悬停可查看引用原文。
- 可以同时修改不同位置，或在处理期间切换文件。修改详情按文档保留，直到你采纳或撤销。
- 专注模式下可在编辑器右下角继续对话、回答 Agent 的问题。
- 创建多页 PPT 时，可以在幻灯片浏览视图中看到各页逐个生成标题、文字和其他元素。

### Highlights

- Select content in Word, Excel or PowerPoint to request an edit. Chat messages show the filename. Hover over it to read the original selection.
- Edit several passages at once and switch files while edits are in progress. Each document keeps its changes for review until you accept or undo them.
- In focus mode, continue the conversation and answer the agent’s questions in the lower-right chat panel.
- When creating a presentation, watch titles, text and other elements appear on each slide in Slide Sorter view.

## 0.0.1-rc.1 — 2026-11-23

初始开源版本。

### 更新要点

- 初始开源版本：在 DeepSeek Harness 右侧标签页打开、编辑和保存 Word、Excel、PPT 文件，对话里的 AI 能在编辑器里实时新建和修改文档。
- 自带 PPT 蓝色品牌风格和 Word 公文版式，装好就能用；文档引擎在第一次打开文档时自动下载。

### Highlights

- First open-source release: open, edit and save Word, Excel and PPT files in a tab on the right of DeepSeek Harness, and the AI in the chat creates and edits documents live in the editor.
- Comes with the PPT Blue Brand style and the Word official-document layout, ready to use after install; the document engine downloads automatically the first time you open a document.
