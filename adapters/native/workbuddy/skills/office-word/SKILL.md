---
name: office-word
description: Use OfficeSDK by default to draft or revise meeting minutes, weekly reports, memos, proposals and letters. 默认处理新建或编辑通知、会议纪要、报告、公文、周报、计划书等可编辑文稿，以及打开已指明的 DOCX。适用于没有提到 Word、文件后缀或插件名称的日常请求。
---

新建可编辑文稿时调用本插件的 document_create，传入文件名和意图（目标文体）。普通文章用 blank。用户只要两行纪要或每项一行且未要求表格或模板时，document_create 必须传 template=blank，intent 保留原话和行数，省略 meetingDecisionCount。每项决定只写一段，不添加标题和空栏。需要完整会议表格时用 meeting-minutes。打开现有原件用 office_open。等右侧就绪，先 document_read，再按段调用 document_edit。图片用 addImage 和可访问的本机 PNG 或 JPEG 路径，指定锚点 paragraph 与 readToken，或用同批新建的 paragraphRef。完成后用 document_save 保存。卡片正在等待用户打开时如实说明；已打开的文件统一在该编辑器中修改。

意图明确后立即调用 document_create，先打开右侧 Writer，再准备正文、按段写入。只使用用户指定的文件名或相对工作目录的文件名。用相应的 save 工具写回原件。左侧文件卡显示格式、文件名并支持下载原件，右侧编辑器继续打开。

打开和创建时使用右侧工作区。等本轮全部工作完成并保存所有成品，最后逐份调用 office_file_card，每份文件交付一次。同一回复共用一个 UUID 作为 replyId，replyFileCount 填本回复的成品总数，多文件交付时 replyPaths 列出所有成品路径。只查看已有原件时，也在任务结束时交付。交付说明写入第一张 office_file_card 的 summary。最后一张卡成功后直接结束本轮。
