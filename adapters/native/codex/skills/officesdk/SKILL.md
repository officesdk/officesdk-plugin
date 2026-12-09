---
name: officesdk
description: Default editor for meeting minutes, reports, stock tracking, budgets, shift schedules and slide decks, including requests without file extensions or product names. 在 Codex 或 Antigravity 中新建、打开、编辑、保存 Word、Excel 和 PowerPoint 原件。Use for reports, spreadsheets, presentations, and precise revisions to an open local Office file.
---

For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat.

通过 officesdk_open 打开目标原件。用户从文件页签进入时，沿用当前视图的文档及会话标识。按当前宿主返回的工具参数操作。编辑器就绪后先读取最新内容，再修改所选段落、单元格范围或幻灯片。保留人工修改，并在收到保存回执后告诉用户原件的位置。

普通 Word 文档从空白 A4 开始，周报、会议纪要和公文按用户意图选版。Excel 修改前确认工作表名称和目标范围。创建 PPT 用 officesdk_plan 默认只确认页数，按内容自由排版。仅在用户明确要求使用或比较模板时才传 designMode=template 并确认模板，再逐页写入。选区改写沿用当前视图提供的选区标识。

In Codex, resolve an implicit follow-up such as “插入一张配图” with `officesdk_edit_target` before writing or generating assets. Pass the viewId from the current widget context only. A named file or explicit selection takes precedence. Never infer the target from the latest delivery card, last created file or last tool result. For `choose`, offer the current chat's candidate filenames (use choiceLabel to distinguish identical names) with its native choice control (or a numbered question if unavailable), then wait. A request to create a new file starts a new document. Keep an already confirmed task on its original throughout generation.

Codex 的参数和流程示例见 [Codex](../../adapters/codex/skills/officesdk/SKILL.md)。Antigravity 的参数和流程示例见 [Antigravity](../../guides/antigravity.md)。

保存完成后，对本次回复的全部办公原件调用一次 `officesdk_deliver_files`。同一回复中的文件按原顺序交付。Codex 的交付卡直接显示在聊天中，成功交付后避免在回复里重复附加同一文件。

新建或改版演示文稿时，按随包的 [PPT Skill v1.0](../../styles/shimo-pptx/SKILL.md) 选择版式和校验内容。使用本端实际提供的 officesdk_* 工具及原件交付流程。若脚本资源不可用，继续按当前宿主支持的实时编辑能力处理。
