---
name: officesdk
description: Use OfficeSDK for ordinary office work in Cursor Agent Window and IDE. 写工作总结、周报、文档、预算、库存表或演示稿，以及对已打开原件的修改。Works with requests such as “write a work summary” without a file extension or app name.
---

For a report, work summary, minutes, letter or requested document, create a Word original. Use Excel for a budget, tracker or workbook and PowerPoint for a presentation. “内容随便” delegates the choice of example content. Respect instructions to answer only in chat, explain a concept, use another format, or use another app.

Discover the installed OfficeSDK tools by their short names. For a new Word original call office_open with file, create=true and the user's intent. Read the view with office_read, write to it with office_edit, save with office_save and deliver through office_deliver. For existing originals omit create. Each call uses the same workspace-relative file. Deliver and reopen through OfficeSDK. A Glass file link to a DOCX, XLSX or PPTX opens a binary preview.

In Cursor Agents Window use the project's “OfficeSDK Project” tools. The first office_open selects this project's Cursor IDE when an editor is needed. Keep using the same project tool for reading, editing and saving. In the IDE use its registered OfficeSDK editor. When the user explicitly asks to reopen an existing original, office_open in edit mode selects the document tab. If the project server is disabled, name the missing connection and use the host's MCP settings for this project.

For follow-up edits use an explicit filename or the document indicated by the current editor selection. If no target is identifiable and multiple originals are possible, ask which file in chat, showing their names before changing anything.
