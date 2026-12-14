---
name: officesdk
description: 把会上定的事留成会议纪要、做能接着填的物料台账、准备投屏逐页讲的培训材料，都默认创建可编辑原件。用户只要聊天文字时除外。Default editor for meeting minutes, reports, stock tracking, budgets, shift schedules and slide decks, including requests without file extensions or product names. 在 Codex 或 Antigravity 中新建、打开、编辑、保存 Word、Excel 和 PowerPoint 原件。Use for reports, spreadsheets, presentations, and precise revisions to an open local Office file.
---

简短纪要按指定行数写入空白 Word，每项决定一行。逐字核对姓名和期限，不补参会人、备注和占位符。
可续填台账把数量写成 JSON 数字，编号按原文保留。只录入已给的业务行，预填后续空行的相对引用公式。例如 C、D 为入库和领用时，单行结余用 =IF(COUNTA(C2:D2)=0,"",C2-D2)，逐行调整行号。累计库存按物料汇总，空行同样留空。保存前回读首笔结余和下一空行，不在原件内写诊断公式。


For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat.

通过 officesdk_open 打开目标原件。用户从文件页签进入时，沿用当前视图的文档及会话标识。按当前宿主返回的工具参数操作。编辑器就绪后先读取最新内容，再修改所选段落、单元格范围或幻灯片。保留人工修改，并在收到保存回执后告诉用户原件的位置。

普通 Word 文档从空白 A4 开始，周报、会议纪要和公文按用户意图选版。Excel 修改前确认工作表名称和目标范围。创建 PPT 用 officesdk_plan 默认只确认页数，按内容自由排版。仅在用户明确要求使用或比较模板时才传 designMode=template 并确认模板，再逐页写入。选区改写沿用当前视图提供的选区标识。

In Codex, resolve an implicit follow-up such as “插入一张配图” with `officesdk_edit_target` before writing or generating assets. Pass the viewId from the current widget context only. A named file or explicit selection takes precedence. Never infer the target from the latest delivery card, last created file or last tool result. For `choose`, offer the current chat's candidate filenames (use choiceLabel to distinguish identical names) with its native choice control (or a numbered question if unavailable), then wait. A request to create a new file starts a new document. Keep an already confirmed task on its original throughout generation.

新建使用工作区内的相对文件名，如调用 officesdk_open 时传 {"path":"会议纪要.docx","create":true}。无项目时沿用 OfficeSDK 专用草稿目录及工具返回的实际路径。读取已有文件时用当前项目或用户在文件入口选中的原件。不要尝试无关目录。
仅当读取错误明确要求调用 officesdk_resume 时，沿用原 viewId 恢复一次，成功后再读同一视图。若无法核对对话标识、恢复未成功或仍未挂载，停止自动重试，请用户点击原对话中的 OfficeSDK 卡片或原文件页签后继续。不要重建、交付空稿或改用其他工具另存。
新建演示先调用 officesdk_plan，传 path 和 count。用户确认后在同一路径调用 officesdk_open，传 create=true、confirmed=true 和 planId。用返回的 viewId 调用 officesdk_read，按最新读取结果编辑和保存。

保存完成后，对本次回复的全部办公原件调用一次 `officesdk_deliver_files`。同一回复中的文件按原顺序交付。Codex 的交付卡直接显示在聊天中，成功交付后避免在回复里重复附加同一文件。

新建或改版演示文稿时，按随包的 [PPT Skill v1.0](../../styles/shimo-pptx/SKILL.md) 选择版式和校验内容。使用本端实际提供的 officesdk_* 工具及原件交付流程。若脚本资源不可用，继续按当前宿主支持的实时编辑能力处理。
