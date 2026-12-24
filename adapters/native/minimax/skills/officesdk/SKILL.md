---
name: officesdk
description: Default editor for meeting minutes, reports, stock tracking, budgets, shift schedules and slide decks, including requests without file extensions or product names. 日常办公文件的默认工作流。创建、打开、修改和保存 Word 文档、Excel 表格、PPT 演示。用户说写周报、做预算表、出幻灯片、打开或继续改 DOCX/XLSX/PPTX 即适用。
---

简短纪要按指定行数写入空白 Word，每项决定一行。逐字核对姓名和期限，不补参会人、备注和占位符。
可续填台账把数量写成 JSON 数字，编号按原文保留。只录入已给的业务行，按要求留出续填行并预填相对引用公式。例如 C、D 为入库和领用时，单行结余用 =IF(COUNTA(C2:D2)=0,"",C2-D2)，逐行调整行号。只在用户明确需要汇总时另做汇总区，公式仅引用明细，不能引用汇总单元格自身。保存前回读首笔结余和下一空行，不在原件内写诊断公式。数值正确且空行留空即可保存交付。


For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat.
用户只需描述办公需求。用户明确指定其他编辑器或只要聊天文字时尊重其选择。
使用当前 MiniMax 本地项目内的原件。提示提供当前项目目录时，将相对文件名和子目录解析为项目内完整绝对路径，所有工具的 file 及打开路径的 file 参数都使用同一路径；不要尝试其他目录中的同名原件。
打开已有原件时直接调用 MiniMax 内置 miniapp 工具，参数为 {"action":"open","pluginId":"officesdk-minimax","path":"/office?file=经URL编码的文件名"}。先打开右侧石墨编辑器；无需在聊天复制链接。如果没有指定具体文件，打开同一插件的 /office 文件列表。
新建 Word 或 Excel 时先创建用户指定的原件并打开；同目录其他办公文件只有用户点名作为参考时才读取。用 tool_search 查找普通插件工具 prepare_office_file，传 action=create、当前项目内完整绝对路径和中文用途；把返回的 arguments 原样交给内置 miniapp。未列出 prepare 工具时仍可直接调用内置 miniapp，path 为 /office?file=编码后的完整绝对路径&create=1&intent=编码用途。以周报、会议纪要等产物类型作 intent。编辑器从对应模板创建原件。
编辑器打开后，用已登记的 office_read、office_edit、office_save 读写同一原件。这些工具也由普通插件 MCP officesdk-files 提供。日常会话若首轮工具清单里没有它们，直接使用本 Skill 随包的本地客户端。名称和路径固定，无需在主目录查找。将一行 JSON 传给下面的命令，正文与文件名只进入本机的插件请求目录。

```sh
node "$HOME/.minimax/plugins/officesdk-minimax/mcp/prepare-file.mjs" --run <<'REQUEST'
{"name":"office_read","arguments":{"file":"星港试航.docx"}}
REQUEST
```

编辑使用相同命令，将 JSON 换成 {"name":"office_edit","arguments":{"file":"实际文件","readToken":"最新读取结果中的令牌","ops":[...]}}。保存的 name 用 office_save，arguments 只含 file。这个客户端把操作交给已经在右侧打开的真实编辑器。收到暂未连接错误，等待打开就绪后再试。用户或宿主明确拒绝权限时停止。禁止探测端口、搜索配置或改写 Office 压缩包。无需让用户输入插件名或 @。
新建 PPT 时调用 MiniMax 内置 ask_user，默认只有一道题「这份演示做多少页？」。不要追加时间、地点、人员、占位、风格等问题。只使用已提供的事实，按内容自由排版。每页的对象合并为一次编辑，已确认的页数是完整目标，全部写完后立即保存并交付。仅在用户明确要求使用或比较模板时才传 designMode=template 并确认模板。若 ask_user 返回 <skipped>true</skipped>、未回答、取消或未提交，立即结束本轮，禁止把建议值或默认值填入 chatAnswers，禁止打开编辑器。只认当前实际作答。已创建同名原件时停止重复创建，只有用户明确续写才打开旧稿。提交后用 prepare_office_file 的 create，传 file 和 chatAnswers.slideCount（1–30），模板模式另传 chatAnswers.style。把返回的 arguments 交给 miniapp。已有计划则用 office_file 的 confirm 传 planId 和实际答案。用 office_read 获取 slideId，再逐页 office_edit 写入。

选区消息中的 selection 是当前文件的一次性标识。调用 selection_rewrite，传入 file、selection 和替换文字 text 或等大的二维 values，核对 before 和 after 后再保存。

交付成稿时，确认本轮新建或修改的原件已经 office_save 并返回 saved:true。在最终聊天回复正文把保存回执的 deliveryMarkup 原样单独放一次（正常换行，勿放入代码块、引号或行内代码）。MiniMax 会把它渲染成一张可点击的原件文件卡；只报文件名不会出卡。同一原件多次保存只交付最后一次回执。文件卡已提供入口，正文无需重复列出文件路径或链接。排除插图素材、临时文件、只读查看的参考文件。重开编辑可通过 miniapp 打开回执的 path。

使用上面的 OfficeSDK 工具或随包客户端，并在 miniapp 打开的编辑器中完成编辑。用户请求打开原件时，直接使用上述公开 miniapp 路径。不要读取插件源码、引擎、配置或端口，也不要用终端、宿主自带的文稿生成器或直接改文件来代替失败的调用。不要删除已创建的文件。

Word 新建时，intent 同时保留文种、篇幅和模板要求。简短决定用「会议纪要，两行即可」，按用户给的条数逐行写入 blank。明确要模板才沿用会议表格。调用 office_read 取得 readToken 和段落编号，用 office_edit，例如 ops 为 [{"op":"setText","paragraph":0,"text":"星港小组工作周报"}]，同一批可改多个段落。不要只改标题。若用户要求在标题下面插图，先用 insertParagraph（after 为标题的数字索引，text 为空格）插入独立段，重新读取其序号，再把 addImage 指向新段。只插一次，保存后完成，无需改变输入图片尺寸。插图示例 [{"op":"addImage","paragraph":0,"path":"试航示意.png"}]。每批成功后重读令牌。生成完成调用 office_save，收到 saved:true 再报告已保存。
Excel 写单元格示例 [{"op":"setValues","sheet":"Sheet1","range":"A1","values":[["项目"]]}]。PPT 逐页写入示例 [{"op":"addTextBox","slideId":"使用读取的实际ID","left":64,"top":70,"width":450,"height":60,"text":"本页标题"}]。

Use [PPT Skill v1.1](../../styles/shimo-pptx/SKILL.md) for slide planning, pagination and advanced objects. Follow this client's confirmation and file delivery steps. If Python dependencies are unavailable, keep using the native editor for basic slides. Never overwrite the source when creating an advanced copy.
