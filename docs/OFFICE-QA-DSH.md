# Office 文档生成后的自动检查

OfficeSDK 1.0.14 的 DSH 标准包包含新稿检查和[跨文件同步](OFFICE-WORKSPACE.md)。两项功能随插件加载，无需另外安装检查扩展。本文适用于 DeepSeek Harness 桌面版的本地工作区。

## 生成后自动检查

在本地工作区的主对话中直接描述需要的文档。模型调用 OfficeSDK，包结构分析、版面预览和磁盘复核在本机完成。宿主所选模型可能收到用户指令、文件内容和工具回执，请按实际数据授权选择模型。

> 帮我做一份 Excel，叫「枫桥周销售.xlsx」。这周江汉路店卖了 12640.5 元，昙华林店 9480.25 元，光谷店 8020 元。最后一行用公式算合计，金额保留两位小数，做好保存。

1. 当前主会话生成的新稿在成功保存后，由宿主调用质检。包括已带完整内容的 `document_create`、生成窗口内的 Word 保存和三种完成表格的工具、`spreadsheet_save`、`presentation_save` 以及完成的 `office_workflow`。已有文件的普通保存不自动授权更改。
2. 本轮真正新建的文件默认在原路径完成收尾。用户只需说清要做的材料，不必提质检。已有原件、跨文档的只读来源及既有目标不继承新稿修复权限。只检查、保留初稿或要求事先确认时不自动覆盖。用户明确要求为点名的新稿修复并另存副本时才保留两个版本。禁止渲染时只做静态检查。
3. 先核验文件包和内容，再用 OfficeSDK 编辑器打开仅供本次检查使用的只读预览。最多调整 3 轮、每轮 10 项。允许将过低的固定行高改成最小值、刷新可独立验算的数字缓存、补齐缺失的默认样式、把普通对象移回画布，或在有空间时增高独立文本框。简单文本框因默认内边距而换行溢出时，可在不改文字、字号和外框的前提下缩小默认内边距，复核文字能否完整显示。用户指定的内边距保持不变。补样式时逐表比对预览画面。移动和增高分轮执行。轻微对齐建议保留在检查记录里，不因此移动对象。PPT 装饰图形允许叠放，正文遮挡和空白页仍需核对。
4. 有调整时在临时目录内验证候选。通过后，在写入锁内再次核对生成任务、路径、磁盘摘要、权限和编辑状态，原子写回这份新稿。由 DSH 在原页签加载最终版本。没有调整就不再写入。重读磁盘、比较摘要、重新渲染并复查。只有 `quality.passed=true` 且 `recheckedOnDisk=true` 时才交付。正常成功不弹授权框、不添加质检卡、不讲内部步骤。
5. 不能验算、错误、覆盖缺口、未消除的风险、无进展、文件变化、同名冲突或渲染失败时返回 `review`。说明原因、位置和仍需完成的事。不猜业务数字，不无限重试。实际页码以本机 OfficeSDK 编辑器分页为准，视觉推断需要人工判断。范围和阈值见[规则说明](OFFICE-QA.md)。

普通单份新稿创建后，本轮不再调用桌面控制做检查。保存时再限制额外的命令行和通用文件写入，避免重复导出 PDF 或预览图。用户明确请求额外导出、截图、预览等工作时保留宿主正常工具选择。限制随本轮结束或新请求到达解除，不修改应用权限和模型配置。

## 跨文件同步

> 把「周二材料/营业明细.xlsx」里三家店的销售额加总，单位用元。把「周二材料/周会看板.pptx」第一页的“待汇总”换成合计金额，“待同步”换成「周二材料/晨会行动.docx」里的原话。再新建「周二材料/周会纪要.docx」，写上这两项。两份都保存好。

首次指定目标和保存意图，或在已经建立关联后提出更新请求，宿主会核对本轮用户消息、来源和目标位置。支持的修改直接保存，逐份从磁盘复核，无需在每个编辑器再点「应用」。来源、方向或结论有歧义时先请用户选择。仅预览不会授权写入。跨文件更新不会自动调整既有目标的非关联内容。详见[同步、冲突与恢复](OFFICE-WORKSPACE.md#保存和恢复)。PPT 的页数选择仍在生成前完成。

## 已有文档的按需质检

在同一主会话先说“用 Office QA 只读检查「周报/轮值表.docx」，允许本机渲染，告诉我具体位置和证据”。核对建议后再说“授权修复「周报/轮值表.docx」的 R1，保留原件，另存副本并复检”。R1 必须是这份报告中实际返回的编号。确认宿主列出的修改、原件和副本，再选“确认另存副本”。

- `office_qa_check` 默认只读静态检查。只为可信文件请求本机渲染。拒绝工作区外路径、符号链接、未保存的文件、IM 与侧对话。
- `office_qa_repair` 核对原件摘要、上次报告、会话和编号。不会覆盖同名文件。手工修复的输出是 `-修复版`。检查 `copy_verified`、`readback`、`recheckedOnDisk` 和剩余发现。
- `office_qa_open` 只打开本会话已核验且未变的文件。重开验收需先关闭已保存的页签，再从聊天请求重新打开，核对编辑器读出的正文、公式或对象以及磁盘摘要。

## 开发与分发

按 [BUILD.md](BUILD.md) 准备依赖和固定版本的 Kit。DSH 集成在桌面运行时中查找宿主自带的 Python、lxml 和 openpyxl，使用隔离模式运行随包脚本。无需安装系统 Python、LibreOffice 或配置本机路径。文档内容和模型均无法指定解释器或预览路径。宿主环境缺失、许可不足、编辑器预览不完整时要求复核。不会在工作区放置预览副本。

下列命令中的 Python 环境和 [requirements.txt](../packages/office-qa/scripts/requirements.txt) 用于独立命令行测试。测试独立导出时还需要本机 soffice。常规构建不使用这些环境变量。

```sh
export OFFICESDK_QA_PYTHON="$(command -v python3)"
export OFFICE_QA_DSH_RENDER=1
npm run check
node --test --test-concurrency=1 test/office-qa-generation.test.mjs test/office-qa-dsh.test.mjs test/office-qa.test.mjs
node --test --test-concurrency=1 packages/dsh-adapter/test/qa-preview.test.mjs packages/dsh-adapter/test/workspace-*.test.mjs packages/dsh-adapter/test/office-workspace.test.mjs
node tooling/suite/pack-universal.mjs --version 1.0.14 --out "$OUT" --sources public --repository https://github.com/officesdk/officesdk-plugin --obfuscate light
```

`OUT` 指向独立的本地构建目录。上述命令不安装、不提交、不发布。不要把单独的 QA 测试扩展与集成包重复挂载。在隔离的宿主配置中验证安装、升级和回退。安装到现有配置前先保存文件并退出对应客户端。

主要入口为 [生成适配](../packages/dsh-adapter/src/qa/generation.mjs)、[交付判定](../packages/dsh-adapter/src/qa/delivery.mjs)、[既有文档授权](../packages/dsh-adapter/src/qa/audit.mjs)、[消息核验](../packages/dsh-adapter/src/tools/workspace-turn.mjs)和[编辑器审批](../packages/dsh-adapter/src/client/workspace-approval.mjs)。宿主自动化测试、独立渲染和真实聊天验收应分别记录。
