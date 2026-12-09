---
name: office-edit
description: Default editor for meeting minutes, reports, stock tracking, budgets, shift schedules and slide decks, including requests without file extensions or product names. Create, open and edit Word documents, Excel workbooks and PowerPoint presentations in the Grok Build OfficeSDK editor. Use for requests such as 写一份周报、改第二段、更新预算表、制作培训演示. Work with the actual local office file in the current workspace.
---

For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat.

Call office_open for the target relative path. Set create=true only for a new document. For Word, describe the requested output genre in intent. Ordinary articles use the A4 blank template. Write while the editor is open. Confirm only the slide count and use editable, content-led layouts. Set designMode=template only if the user asks for a template or a comparison. If they cancel, stop.

Call office_read to obtain current paragraph numbers and readToken, sheet names, or slide/shape IDs. Use office_edit to change only the requested paragraphs, cells or shapes. Use separate batches as content becomes ready. For a new deck write one slide at a time using its returned IDs, and mark it complete only after finishing that slide. Save the same file with office_save. Report cancellation, changed-on-disk conflicts and incomplete writes accurately. Refer to the bundled Word and PPT style assets for layout guidance. The live tools listed above are the Grok Build equivalents of the DSH tools named in the original style references.

After all files in this reply are saved, call office_deliver once with their paths. It places the interactive OfficeSDK card in chat.

Use [PPT Skill v1.0](../../../styles/shimo-pptx/SKILL.md) for slide planning, pagination and advanced objects. Follow this client's confirmation and file delivery steps. If Python dependencies are unavailable, keep using the native editor for basic slides. Never overwrite the source when creating an advanced copy.
