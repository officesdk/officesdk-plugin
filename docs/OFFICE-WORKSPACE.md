# Office Workspace · 跨文件同步与恢复

一次对话可以使用几份指定的原件完成同一项工作。支持本地项目中的 DOCX、XLSX、PPTX。每个文件只能担当一种角色，授权只在当前插件进程、当前会话和本次清单内有效。

## 在 DSH 里使用

**第一次给出材料和要更新的对象，之后说“同步更新一下”。** 也可以打开或编辑已关联的报告，要求把其中的改动同步到其他材料。下面的自动处理适用于 DSH 当前主对话的本地工作区。Codex 的通用工作区工具继续按下方接口执行。

### 按数据更新报告和演示

> 根据江海月报文件夹里的经营数据和会议纪要，把月度经营分析和汇报 PPT 同步更新一下。数字、趋势、目标完成情况、排名和行动安排都要对得上，直接保存原文件。

插件从当前 DSH 会话取得模型，先根据目录内的文件名匹配来源和接收方，再把可核对的事实对应到各段落和文本框。模型只返回候选编号，文件内容、模型回答、历史操作都不能授予写入权限。只在用户指定的文件或单一工作区目录中查找。文件名有歧义、角色与指令冲突或方向不明确时，先列出候选项。所有待确认项都处理完才开始写入。选择“跳过”会停止这次自动同步。

- 现支持多个独立数值列或按行列出的指标、分店合计、上期及去年同期比较、正目标达成率和差额、最高和最低值、多个行动段落。计算以来源单元格的数值为准。上期为零或负数时报绝对变化。不能从销售额增长直接得出推广有效。
- 支持现有 Word 正文和 PPT 多页文本框。只改能定位的关联文字。暂不推断图表、公式、合并表头、混用单位或需要外部知识的更新。遇到小计、错误值、来源不完整、结构变化或权限问题会要求补充信息或停止。
- 当前一次最多选 12 份材料、6 个接收方。单文件最多检查 2000 条记录，模型最多比对 100 处文字和 300 项事实。单目标最多替换 24 处。当前路径没有模型自由写入代码、公式和文件路径的能力。

### 从当前文档向其他文件同步

> 同步一下其他相关文档的数据

当前纪要里只有汇总金额被修改时，沿用已核实的对应关系更新看板。明细不变，不能将一个总额随意分摊回各店。阅读模式下的当前来源只读。若只说“同步一下”且汇总和明细冲突，会列出文件名与对应数值，用户选定后直接保存、复读。用户手改的行动项可以按最新来源还原、同步给其他目标或仅保留本处。再次同步读取最新数据。已确认的手改不会因重复发送同一句话而被覆盖。

### 首次汇总并新建纪要

首次在主对话里说清来源、去向和保存意图。例如

> 把华东复盘/Sales.xlsx 里的销售额加总，单位用美元，行动项取华东复盘/Minutes.docx 的纪要原文。请把华东复盘/Review.pptx 第 1 页的“Pending”换成合计金额，把“Action”换成行动项。同时新建华东复盘/Recap.docx，写入相同的金额和行动项。两份来源只读。请把看板和纪要都保存好。

### 选择文件和以后更新

在 DSH 0.4 的单一本地工作区，受支持的首次同步可只给文件名。插件用 DSH 的 `workspaceFiles.search` 查找同名文件，用 `userQuestions` 展示对应目录、读取来源、更新对象和新建目标。跳过或给出无效答案时不写入。搜索被截断时请给出具体目录。用户只说把总额和安排填到看板、没有给出旧词时，仅匹配第一页各自唯一的“待汇总”和“待同步”。这条简易合计路径要求单列和一段原文。多指标、多个段落和现有多页报告使用上面的分析更新路径。

目标直接保存并全部从磁盘复检通过后，在插件自己的 `office-links` 目录记录工作区、相对路径、数据位置特征和版本摘要。没有保存原文、销售额明文或写入授权。用户可在首次指令里加“仅本次”跳过记忆。升级之前完成的历史任务没有自动补录。

> 同步更新一下

主对话在同一工作区可以换会话。插件重新读取来源并核对既有目标及写入位置，原位替换看板与此前新建的纪要。相同结果不重复写入。当前编辑的文件和所在会话可帮助确定关联。仍有多组时由用户选择，也可说“同步更新一下「华东复盘」”。遇到手改冲突，先让用户决定。表头或数值列改变、权限缺失、资料未保存或位置无法核实时，暂停并提示重新核对。已有副本的手动修复和任意多步编辑不进入这条自动同步路径。

`office_workspace` 的 `sync` 在一次工具调用里完成绑定、搜索、合计、引用、计划、备份、写回和复检。它适合带表头、仅有一列连续数值的单工作表，可选一段只读 Word 原文，目标是现有演示稿中明确指定的文本对象、全新 Word，或二者。先确认数据范围没有小计或隐藏汇总行。已有同名输出、公式、歧义或范围过大时需按高级流程逐步指定。与常规新建 Word 一样，模板原件会先独占创建，放弃时可能保留空白原件。新建不会覆盖旧文件。明确要求同步保存时直接执行下节所述的受限写入。预览模式按目标展示改动，确认后才执行。两种路径均回读并核验磁盘写入。

### 哪些任务不需要点击「应用」

用户在当前主对话中点名工作区里的文件，要求合计、替换或写入并保存，且来源和目标都能核对时，宿主将本轮消息和本地计算出的写入计划绑定。简易合计支持现有 PPT 中指定页的原文替换、新建 Word 的首段和可选的第二段。分析更新和后续同步使用来源已核对的原位文字替换。既有文件的原件备份会校验摘要。保存前后均核对目标和只读来源。对这条路径，不展示逐份应用弹窗，也不需要另发渲染口令。同步生成的目标自动进入 Office QA，原有 PPT 不授权自动修复。禁止渲染时只做静态检查并标明待复核。

回执中 `approval=user_request` 和 `directlyApplied` 来自实际编辑器写入结果。每个接收编辑的页签都会核对版本，禁止扩大到其他文件。工具参数不能自授此权限。会话空闲或收到新请求时授权终止。DSH 切换会话时若初次读取遇到视图被替换，可释放旧视图并重新获取一次。用户做出内容选择后或已经开始写入时不重放。权限或路径变更、范围越界、来源与目标混用、重复目标、未保存的编辑均会阻止写入。不要对不确定的保存结果重放操作。

“先预览给我看，确认后再保存”继续使用人工确认。只想看方案、不要创建或保存时，用搜索和计算，不能执行 `sync` 或 `apply`。其他组合走下文高级流程。每个目标有单独的恢复副本，跨文件写入没有整体事务保证。遇到中断按逐文件结果判断。

本机 `office-mlx` 模型处理明确的 Excel 合计、PPT 替换与保存请求时，当前轮次只向模型提供技能和 Office Workspace 工具。由模型选用并填参。下一条用户消息、会话空闲或插件退出时释放限制。明确匹配的直接同步与短指令在 Flash 上也会限定本轮可用工具，避免先用通用文件工具选定同名文件。不会切换模型或自动请求第三方。

需要预览、特定范围、任意编辑操作或使用其他格式组合时，按[高级流程](../packages/dsh-adapter/skills/office-workspace/advanced.md)操作。在同一会话中输入 `/office-workspace`，从“技能”候选中点选。用工作区内的相对路径或绝对路径点名来源和目标。可先用 DSH 原有的文件入口打开文件。P0 通过会话指令指定角色，没有独立的多选面板。

> /office-workspace 把 Sales.xlsx 和 Minutes.docx 作为只读来源。合计 Sales!B2:B3，引用纪要第一段的行动项。将 Review.pptx 第 1 页的 Pending 和 Action 分别换成销售总额和行动项，并新建 Recap.docx 写入同一组结果。先列出修改计划和出处，逐份确认后保存。不要改动来源。

1. 使用 [DSH Skill](../packages/dsh-adapter/skills/office-workspace/SKILL.md) 和 `office_workspace` 工具。先明确范围。新文件由原有的 `document_create` 或其他相应创建工具生成，已存在的原件不得重建。
2. `select` 的 files 每项使用 `path`、`role` 和可选的 Excel `area`。同一 DSH 会话的现有标签在切换前被保护，工具自动打开其余文件并绑定视图。下表其余动作共用。只支持单一本地工作区根目录内、当前所有者可访问的 DOCX、XLSX、PPTX。拒绝目录外文件、路径别名、硬链接和权限不足的目标。模型的操作受当前宿主授权约束，角色保护只覆盖 OfficeSDK 工作流。
3. 高级流程中的每份目标显示修改前后内容。点“应用”会编辑、验证并保存这份文件。点“放弃”会停止余下步骤，先前已保存的文件会保留。等待确认时请保持原会话可见。
4. 如果有外部改动、切换会话、文件关闭或新输入，先查看 `status`，不要直接重放。任务结束或放弃时用 `close` 释放文件。忘记清单 ID 时可先用 `list`。未保存的来源或失败草稿会保留在编辑器中，结束后由用户决定是否手动保存。工具不能恢复其他应用中尚未交给 DSH 的键盘输入。

### 深色版真实入口回归

当前 DSH 标准包内置[生成质检](OFFICE-QA-DSH.md#开发与分发)和跨文件同步，无需构建开关。在主对话里用测试文件名描述任务。先保留来源摘要和待填看板。使用普通聊天输入，不预置工具调用。明确要求保存时核对授权来源、两份写入、恢复副本和各自的质量回执，确认没有逐份“应用”。遇到无法证明的结论或多个可能的来源，核对选择前文件是否保持原样，再按测试方案作答。重开原件，按内容和磁盘摘要核验。另用新样本要求先预览，确认各文件都没变。

### 独立工具与预览路径回归

在 macOS arm64 的项目测试环境中运行。需要独立的 DSH 深色测试 0.4.0-rc.1、Kit rc.33、匹配的 APFS 字体缓存、tooling 中的 Playwright 和 Python 的 python-docx、python-pptx、openpyxl。仅传入从当前源码构建并核对过的本地测试包。

```sh
npm run check
node --test packages/dsh-adapter/test/office-workspace.test.mjs tooling/suite/test/office-workspace.test.mjs
bash tooling/suite/workspace/run-dsh-dark.sh /path/to/local-dsh-package.tgz
```

可用 `OFFICESDK_TEST_PYTHON` 指向 Python 程序。脚本在 `~/.dsh-officesdk-test/local-staging/office-workspace-040` 下新建隔离环境，只加载深色版自带的 Web 运行时。打开合成文件后，用 DSH 已注册工具的执行入口传入模拟参数，真实渲染、读写和保存，自动点击逐文件确认卡，最后从磁盘重开并检查。测试驱动只装在独立验收目录。不会安装到任何现用桌面配置。输出位置见终端 Results 行，包含清单、证据、计划、逐文件回执和截图。回归不验证模型选工具的能力。

### 历史测试环境的本机模型回归

以下脚本为 test.915 分立插件配置保留，验证旧版的逐份确认流程。不要对 test.935 的集成包重复挂载旧 QA 扩展。当前版本直接按本页开头的自然语言步骤复测。

深色测试桌面的本机 Qwen3 4B 服务需要已在运行。本地配置应已包含 qwen-mlx-dsh 和 office-qa-dsh。脚本仅克隆这两个测试插件，使用空白工作区和独立 Web 配置。浏览器自动输入一段自然语言，只有看到目标文件名和符合样例的具体变更才点应用。模型请求由 DSH 自己发出。脚本不预置技能选择、工具参数或响应。测试结束时关闭浏览器和 Web 进程。

```sh
bash tooling/suite/workspace/run-dsh-model.sh "/path/to/local-dsh-package.tgz"
SECOND_SAMPLE=1 bash tooling/suite/workspace/run-dsh-model.sh "/path/to/local-dsh-package.tgz"
```

`verify-model.py` 需要 zstd。它核验当前隔离会话中的用户输入、模型、实际工具调用、两次确认和保存回执。它还用独立文件库重开两份输出，核对只读来源和恢复副本的 SHA-256。轨迹中保留模型原话。以工具回执及磁盘内容为准。

## 在 Codex 会话里使用

在能加载本地开发插件并同时挂载多个 OfficeSDK 编辑器的 Codex 宿主中，指定来源、目标和写入范围。例如

> $office-workspace 用 Sales.xlsx 的 Sales!B2:B3 计算销售额，用 Minutes.docx 第一段确定下一步。两份只读。把结果写入 Review.pptx 第一页的销售额和行动项文本框，同时新建 Recap.docx。先展示计划，不要保存。

确认计划后，再发“按刚才的计划保存这两份目标，附上出处”。如果一开始就明确授权保存，按该范围执行。原插件在创建新文件时会先独占创建模板原件，因此只想看计划且不允许创建文件时，先用只读检索和计算在聊天中列计划。

只选用户点名的原件。已经打开的文档优先用原视图。有同名文件时看完整路径。文件卡片未挂载时需恢复原视图，不能悄悄退回到磁盘内容。当前不接收仅有临时附件 URI 的资源，也不支持 PDF、旧二进制格式、远端文档、其他应用尚未同步的手改。没有合适宿主时，下方示例可独立验证整条链路。

## 接口与权限

[技能入口](../adapters/native/codex/skills/office-workspace/SKILL.md) 给出了完整的计划请求。Codex 工具名为 `officesdk_workspace`。DSH 使用 `office_workspace`，由宿主将路径映射成视图。

| action | 调用要点 | 结果与约束 |
|---|---|---|
| sync（DSH） | 用户点名的原件、占位词及页码 | 单列合计和可选原话，按指令保存指定看板及新纪要 |
| relate（DSH） | 仅传动作 | 以当前消息为准推断对应关系，复算并更新已有报告和演示 |
| refresh（DSH） | 仅传动作 | 读取本机已核实的关联并检查方向、手改、位置和当前数据 |
| list | 不需要路径 | 仅列当前对话已打开的本地视图。复用 viewId，缺少时用 officesdk_open 传 workspace=true |
| select | files 每项给 viewId 与 source 或 target | 返回 workspaceId 和清单。1–12 份，至少一个来源。拒绝重复路径、硬链接、越界路径、无写权限目标及跨会话视图 |
| search | workspaceId、可选 fileId、query、offset、limit | 回查版本后在本次快照中做文字和定位检索。每页最多 50 条。长文本截到 2000 字符并标记 truncated |
| calculate | workspaceId、facts | 只返回计算或比对结果和输入证据，不改文件 |
| plan | workspaceId、facts、targets | 检查每份文件、解析引用并调用既有操作校验器。返回一次性 planId、原文、拟写内容和出处 |
| apply | workspaceId、planId、confirmed=true | 按计划顺序执行，先核对全部文件，分别备份、编辑、复读、校验、保存并复核。一次失败即停止 |
| status | workspaceId | 查看选取时的清单和执行回执。中断后先核对，不重放 |
| close | workspaceId | 释放本次清单，不关闭视图。下一轮从最新状态重新选择 |

清单含由完整路径生成的 fileId、viewId、角色、有效权限、磁盘 version 和 SHA-256、实时结构内容摘要、修订号、未保存状态和 Word readToken。同一路径的 fileId 跨轮次稳定，重命名会变化。引用绑定文件、内容摘要和位置。保留计划与清单可以定位原始依据。未保存来源只代表当时打开的版本，不能用后来的磁盘内容替代。

- Word 正文以零基段落定位，显示为 ¶1 起。可替换一段或追加正文，表格内段落不写。
- Excel 使用工作表名与 A1 地址，默认每个表最多读取 2000 格。结果标记 clipped 时，缩小范围再选。可给单个视图指定 `area:{"sheet":"Sales","range":"B2:B3"}`，适用于已存在的网格和空白单元格。单份清单中每个工作簿最多一个显式区域。
- PPT 提供页号、slideId、shapeId、对象类型和位置。可改支持文本的对象，可对页面引用传 box 新增文本框。组合对象与图表内部内容可能无法读取。
- value 使用原文或原始数值。多个引用用于核对同一事实，内容不一致则返回 SOURCE_CONFLICT 和位置。语义是否相同由用户和 Agent 确认。不能自动发现所有口径冲突。
- sum、difference、min、max 仅用编辑器给出的有限数值。加减以十进制对齐后用整数运算。公式读其当前计算结果。空白、错误、未完成计算和文本数字会中止计算。指定纯数值区域后可直接用 `{"key":"sales","method":"sum","areaFileId":"选中区域的来源 ID"}`，回传区域证据。每次最多 2000 个输入。
- 每条编辑引用已有事实。数字用 `{{sales}}` 等占位符复用，概括可用 cite 列出依据。写入 Excel 时保留原有公式单元格，拒绝公式字符串。工具能验证绑定、算术和读回结果，概括的语义、单位和版面仍需核对。

## 保存和恢复

工作区使用原插件的视图、编辑命令、保存命令、Kit 校验与交付卡。编辑期间禁止通过单文档工具绕过清单直接写入。文件仍受原宿主权限限制。DSH 通过现有会话桥接编辑器，Codex 使用 MCP，只有检索和计划所需的内容返回当前 Agent。模型辅助匹配使用 DSH 当前会话的模型，可能发送候选项、事实和文档片段。只在用户指明的工作区范围内检索，不建立向量库。数据处理遵循宿主和所选模型的设置。

DSH 将本次同步的恢复数据写入插件的 `office-recovery` 私有目录，文件以 `.bak` 结尾。不会在工作目录增加恢复目录、质检版本或重复原件。成功的直接同步在内部保留备份校验记录。历史恢复目录按原样保留。其他未指定私有恢复目录的宿主仍在目标同级建立 `.officesdk-recovery-*`，其中 original 是编辑前的磁盘内容，draft 是未保存草稿（如有）。恢复数据含原文并占用本地空间。

| 状态 | 处理 |
|---|---|
| saved | 已取得回执并读回核对，可在本轮交付 |
| pending | 尚未向该目标发送编辑 |
| not-saved | 没有进入保存，视图可能已有部分修改 |
| save-uncertain / saved-unverified | 核对磁盘原件、视图与备份，禁止自动重试或交付 |

DSH 直接同步逐份保存。先准备所有目标的备份，每次写入前核对来源、目标版本和活动草稿。中途停止时显示已保存、未写入和结果待核对的文件。选择「恢复到同步前」「保留现状」或「暂不处理」。如果会话被中断，重开后可说「处理上次未完成的同步」。同步已经完成时可以说「撤销上次同步」。恢复前要确认一次文件范围。只恢复了部分原件时，回执中的 `restored`、`kept` 分别列出已恢复和未回退的文件。首次同步要求新建的文件可能已存在，但正文尚未保存。回执会将文件创建和内容写入分开列明。

只有已确认保存且版本、内容、权限和备份仍然匹配的原件可以恢复。保留后来手改的内容、未保存的草稿和新建文件。丢失回执时先人工核对实际内容，禁止盲目重写。恢复中断后重新比对磁盘，已恢复的文件不会重复写入。关联记录不会赋予以后的写入权限。

高级计划和 Codex 路径按 completed 和 unfinished 区分进度。保留现场，先用 status 获取回执，再 close。需要恢复时，先核对备份摘要，把 original 或 draft 复制到未占用的新文件名，在编辑器中打开副本再决定是否替换。手工覆盖须另获授权。未核实的修改不会因关闭自动写入，Codex 进程正常退出会尝试将尚未保存的视图导出到本地临时恢复目录。进程异常退出无法保证最后一次手改已导出。

## Codex 本地运行与复测

使用仓库规定的 Node、tooling 锁定依赖、匹配版本的 Playwright headless shell、已安装的本地 OfficeSDK 编辑器及 Kit 0.3.0-rc.33。插件沿用 `~/.officesdk/codex/settings.json` 的 kit 路径。Python 测试需要 python-docx、python-pptx 和 openpyxl。以下命令在插件仓库根目录运行。

```sh
node tooling/kit/vendor.mjs check
node tooling/suite/build-workspace-local.mjs
node --test --test-concurrency=1 tooling/suite/test/office-workspace.test.mjs
node tooling/suite/workspace/run.mjs /path/to/python3
```

构建器默认读取 `~/.officesdk/office-kit/editor/0.3.0-rc.33`，也可传编辑器目录作为第一个参数。实际开发插件位于 `artifacts/workspace-local/codex`。本地 marketplace 指向该目录。构建结果的 .mcp.json 绑定本机路径，搬动后要重建。打包过程中产生的压缩包是中间产物，不能据此发布。

要验证 Codex 发现和安装流程，可在隔离的 CODEX_HOME 中执行下列命令。仅应用于本地测试配置。

```sh
mkdir -p artifacts/isolated-codex
export CODEX_HOME="$PWD/artifacts/isolated-codex"
codex plugin marketplace add "$PWD/artifacts/workspace-local" --json
codex plugin add officesdk@office-workspace-local --json
codex plugin list --marketplace office-workspace-local --json
node tooling/suite/workspace/run.mjs /path/to/python3 "$CODEX_HOME/plugins/cache/office-workspace-local/officesdk/1.0.14-workspace.1"
```

示例每次只在 `artifacts/workspace-example-*` 新目录中生成合成数据。使用 MCP stdio、宿主 roots、真实 HTML 小组件和 Kit。外层宿主与用户手改事件由脚本驱动，不调用模型。用独立库重开 DOCX、PPTX 和 XLSX，核对备份、同名路径、来源哈希、外部版本变化和注入的保存失败。用例中的 `test/` 专门验证二次编辑与故障，正式示例原件位于该次样本根目录。

## 接入范围

[DSH 会话桥接](../packages/dsh-adapter/src/host/office-workspace.mjs) 和 [Codex 适配器](../adapters/native/codex/src/server.mjs) 共用[清单与保存流程](../packages/core/src/agent/office-workspace.mjs)及[事实与编辑校验](../packages/core/src/agent/workspace-facts.mjs)。DSH 由原有 Kit 和宿主校验写权限，Codex 由原视图和项目边界校验。其他宿主未接入这组跨文档工具。

参考 [Microsoft 365 Copilot 的文件选择方式](https://support.microsoft.com/en-us/microsoft-365-copilot/refer-to-specific-files-and-more-in-microsoft-365-copilot) 和 [Context Mode](https://github.com/mksglu/context-mode) 的本地选择性检索思路。2026-12-28 核对其 [Elastic License 2.0](https://github.com/mksglu/context-mode/blob/main/LICENSE)。本实现未复制其代码或引入相应依赖。

### 已知边界

本机样本用 Kit 保存另一份 Excel 后，openpyxl 读回 C2 为预期的数字 2000，同时提示缺少默认样式。检查 styles.xml 发现样本输出未保留输入中的 cellStyles 和 cellStyleXfs。重要工作簿保留备份，在 Excel 端检查样式后再交付。DSH 深色测试版的本机模型从随包 Web 聊天框验证。macOS 的 1.0.14-test.934 另从 Electron 主对话使用 DeepSeek V4.1 Flash 验证了 Excel 与 Word 只读、PPT 替换和 Word 新建的直接同步。1.0.14-test.935 修正了“分别替换”误触“别替换”的问题。在该版原生桌面，一次 sync 直接保存了两份文件，两个来源的摘要未变化。关闭全部页签后又通过 Office QA 重新打开 Excel、Word 和 PPT，读回金额和行动项。原生 Codex 桌面自然语言多视图、其他模型与 Windows 待验证。
