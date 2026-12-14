---
name: officesdk
description: Use OfficeSDK for ordinary office work in Cursor Agent Window and IDE. 写工作总结、周报、文档、预算、库存表或演示稿，以及对已打开原件的修改。Works with requests such as “write a work summary” without a file extension or app name.
---

简短纪要按指定行数写入空白 Word，每项决定一行。逐字核对姓名和期限，不补参会人、备注和占位符。
可续填台账把数量写成 JSON 数字，编号按原文保留。只录入已给的业务行，预填后续空行的相对引用公式。例如 C、D 为入库和领用时，单行结余用 =IF(COUNTA(C2:D2)=0,"",C2-D2)，逐行调整行号。累计库存按物料汇总，空行同样留空。保存前回读首笔结余和下一空行，不在原件内写诊断公式。


For a report, work summary, minutes, letter or requested document, create a Word original. Use Excel for a budget, tracker or workbook and PowerPoint for a presentation. “内容随便” delegates the choice of example content. Respect instructions to answer only in chat, explain a concept, use another format, or use another app.

Discover the installed OfficeSDK tools by their short names. For a new Word original call office_open with file, create=true and the user's intent. Read the view with office_read, write to it with office_edit, save with office_save and deliver through office_deliver. For existing originals omit create. Each call uses the same workspace-relative file. Deliver and reopen through OfficeSDK. A Glass file link to a DOCX, XLSX or PPTX opens a binary preview.

In Cursor Agents Window use the project's “OfficeSDK Project” tools. The first office_open selects this project's Cursor IDE when an editor is needed. Keep using the same project tool for reading, editing and saving. In the IDE use its registered OfficeSDK editor. When the user explicitly asks to reopen an existing original, office_open in edit mode selects the document tab. If the project server is disabled, name the missing connection and use the host's MCP settings for this project.

For follow-up edits use an explicit filename or the document indicated by the current editor selection. If no target is identifiable and multiple originals are possible, ask which file in chat, showing their names before changing anything.
