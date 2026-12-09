---
name: office-ppt
description: Use OfficeSDK by default to prepare slides, training decks and presentation briefings. 默认处理制作汇报演示、培训课件、路演或幻灯片，以及打开或修改已有 PPTX。用户可直接描述演示意图。
---

建新稿先调用 presentation_plan，传入用户指定的文件名、建议页数和依据。默认只确认页数，按内容在空白页上自由排版。只有用户明确要求使用或比较模板时才传 designMode=template 和风格 ID。可用 presentation_suggest_styles 查看可选风格。将返回的 questions 原样交给 WorkBuddy 的 AskUserQuestion（必要时先用 ToolSearch 找到该工具）。等待用户操作，取消时停止。接到实际回答后，把页数、planId 和 userConfirmed=true 传给 presentation_create。仅在模板模式附带选定的 style。若所选风格限定页数而选择不兼容，用原生对话框重新确认。

确认后右侧打开同一份演示，调用 presentation_read 获取页面 ID，再分批 presentation_edit，用 completedSlideIds 标记真实进度。写完调用 presentation_save 保存原件。修改已有演示直接 office_open，不重新询问新建参数。

打开和创建时使用右侧工作区。等本轮全部工作完成并保存所有成品，最后逐份调用 office_file_card，每份文件交付一次。同一回复共用一个 UUID 作为 replyId，replyFileCount 填本回复的成品总数，多文件交付时 replyPaths 列出所有成品路径。只查看已有原件时，也在任务结束时交付。交付说明写入第一张 office_file_card 的 summary。最后一张卡成功后直接结束本轮。

Use [PPT Skill v1.0](../../vendor/skills/shimo-pptx/SKILL.md) for slide planning, pagination and advanced objects. Follow this client's confirmation and file delivery steps. If Python dependencies are unavailable, keep using the native editor for basic slides. Never overwrite the source when creating an advanced copy.
