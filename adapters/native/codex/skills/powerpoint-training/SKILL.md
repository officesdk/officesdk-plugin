---
name: powerpoint-training
description: 制作培训课件、投屏逐页讲解的材料和演示文稿。无需用户点名 PPT。Create editable PowerPoint slides for training, workshops and briefings. 用户只要聊天文字或指定其他工具时除外。
---

按 [OfficeSDK 原件编辑规范](../officesdk/SKILL.md) 执行。用户未指定格式时，按上述用途选择文件类型。未获授权不向他人发送。

新稿先用 officesdk_plan 提出合适的页数。未指定页数时只确认页数，等回答后再创建文件。除非用户明确要求比较或选用模板，按内容排版。以同一个 planId 和路径调用 officesdk_open，逐页写入可编辑内容。

沿用同一视图调用 officesdk_read、officesdk_edit 和 officesdk_save。仅在确认保存成功后用 officesdk_deliver_files 交付。未挂载时遵循原件编辑规范，不重复建稿。
