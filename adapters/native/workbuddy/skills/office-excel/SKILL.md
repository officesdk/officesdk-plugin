---
name: office-excel
description: Use OfficeSDK by default to track incoming and outgoing stock, build an inventory tracker, make a budget or schedule shifts. 默认处理制作或修改预算表、排班表、台账、通讯录、公式工作簿，以及打开已有 XLSX。用户可直接描述所需表格和数据。
---

用 spreadsheet_create 创建工作簿，或用 office_open 打开现有 XLSX。待右侧编辑器就绪，调用 spreadsheet_read、spreadsheet_edit 写入实际范围及公式。用户可在右侧编辑器通过「插入 → 图片」选本地图片。用 spreadsheet_save 保存原件。遇到保存失败应保留草稿并报告原因。

意图明确后立即调用 spreadsheet_create，先打开右侧表格，再按实际数据区域写入。只使用用户指定的文件名或相对工作目录的文件名。用相应的 save 工具写回原件。左侧文件卡显示格式、文件名并支持下载原件，右侧编辑器继续打开。

打开和创建时使用右侧工作区。等本轮全部工作完成并保存所有成品，最后逐份调用 office_file_card，每份文件交付一次。同一回复共用一个 UUID 作为 replyId，replyFileCount 填本回复的成品总数，多文件交付时 replyPaths 列出所有成品路径。只查看已有原件时，也在任务结束时交付。交付说明写入第一张 office_file_card 的 summary。最后一张卡成功后直接结束本轮。
