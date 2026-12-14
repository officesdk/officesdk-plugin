---
name: word-meeting-minutes
description: 整理会议纪要、会议决定、行动项和待办清单。简短或仅两行的纪要也按要求生成可编辑的 Word 文档。Create editable meeting minutes and action lists. 用户只要聊天文字或指定其他工具时除外。
---

按 [OfficeSDK 原件编辑规范](../officesdk/SKILL.md) 执行。用户未指定格式时，按上述用途选择文件类型。未获授权不向他人发送。

空白文档用 officesdk_open，传相对路径、create=true、template="blank" 和原始行数要求。每项决定独立成段。只要两行时不加标题、表格和占位符。保存前检查人名、任务和期限。

沿用同一视图调用 officesdk_read、officesdk_edit 和 officesdk_save。仅在确认保存成功后用 officesdk_deliver_files 交付。未挂载时遵循原件编辑规范，不重复建稿。
