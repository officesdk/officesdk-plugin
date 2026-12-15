<a id="readme-top"></a>

<p align="center"><img src="./assets/cover.webp" width="960" alt="OfficeSDK 插件的 Word、Excel 和 PowerPoint 编辑器" /></p>

<h1 align="center">在 AI Agent 里编辑 Word、Excel 和 PowerPoint</h1>
<p align="center">让 AI 起草或修改文件，你可以接着改，在同一份原件里完成定稿。</p>

<p align="center"><a href="#quick-start">🚀 快速开始</a> · <a href="https://officesdk.com/zh/features">✨ 产品功能</a> · <a href="https://officesdk.com/zh">🌐 官网</a> · <a href="#examples">🎮 演示</a> · <a href="https://officesdk.com/zh/blog">📝 博客</a></p>
<p align="center"><a href="./README.md">English</a> · <strong>简体中文</strong></p>

<p align="center">
<a href="https://github.com/officesdk/officesdk-plugin/releases"><img src="https://img.shields.io/github/v/release/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=4F46E5&amp;logo=github&amp;logoColor=white&amp;label=plugin" alt="Plugin release" /></a>
<a href="#agent-install"><img src="https://img.shields.io/badge/npm-install-CB3837?logo=npm&amp;logoColor=white" alt="用 npm 安装" /></a>
<a href="https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE"><img src="https://img.shields.io/github/license/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=0F766E&amp;label=plugin+license" alt="Plugin source license" /></a>
<a href="https://officesdk.com/legal/eula"><img src="https://img.shields.io/badge/OfficeSDK-EULA-0F766E?style=flat&amp;labelColor=30363D&amp;color=0F766E" alt="OfficeSDK 最终用户许可协议" /></a>
</p>

<p align="center">
<a href="https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg"><img src="https://img.shields.io/badge/YouTube-OfficeSDK-FF0033?style=flat&amp;labelColor=30363D&amp;color=FF0033&amp;logo=youtube&amp;logoColor=white" alt="OfficeSDK on YouTube" /></a>
<a href="https://x.com/officesdk"><img src="https://img.shields.io/badge/%40officesdk-18181B?style=flat&amp;labelColor=30363D&amp;color=18181B&amp;logo=x&amp;logoColor=white" alt="OfficeSDK on X" /></a>
</p>

<a id="overview"></a>

OfficeSDK 是一款 AI Agent 插件。打开工作区里的一份文件，你可以自己调整格式，也可以让 AI 只改一个段落、一组单元格或一页幻灯片。改完回到原处核对，再保存回原文件。

<details>
<summary>目录</summary>

[快速开始](#quick-start) · [客户端设置](#host-install) · [打开第一份文件](#first-open) · [编辑示例](#editor-capabilities) · [演示视频](#examples) · [插件开发](#docs) · [反馈](#community) · [许可](#license)

</details>

<a id="quick-start"></a>
<a id="agent-install"></a>
<a id="terminal-install"></a>

## 🚀 快速开始

在 macOS 或 Windows 上安装 **OfficeSDK 1.0.10**，需要 Node.js 22.19.0 或更高版本。准备一份想打开的 Office 文件，或者使用下方的示例演示文稿。

<details>
<summary>复制给 AI Agent，让它安装插件并打开第一份文件</summary>

```text
请按 https://github.com/officesdk/officesdk-plugin 的说明，为当前客户端安装并启用 OfficeSDK 1.0.10。
请运行 npx --yes @officesdk/officesdk-plugin@1.0.10。如果平台限制安装，请告诉我当前进度、下一步点哪里或复制哪条命令。等我操作后再验证，不能仅凭下载或登记就说安装成功。
用 OfficeSDK 打开我指定的文件。如果我没有指定文件，请把下面的示例下载到当前工作区并打开。
https://raw.githubusercontent.com/officesdk/officesdk-plugin/v1.0.5/test/fixtures/sample.pptx
如果需要我导入插件或点击文件卡片，请告诉我点哪里。打开后，告诉我文件名和编辑器里显示的内容；如果你看不到编辑器，请让我确认画面。
```

</details>

### 1. 在当前客户端安装插件

把下面的命令发给正在使用的 AI Agent，请它在当前客户端运行。

```sh
npx --yes @officesdk/officesdk-plugin@1.0.10
```

<a id="desktop-install"></a>
<a id="host-install"></a>

### 2. 完成客户端的启用或导入

安装器通常能自动识别当前客户端。需要手动指定时，在 `--host` 后填入下表括号里的标识。

以 DeepSeek Harness（DSH）为例，先打开一次 DSH，保存工作并完全退出。然后在 Windows 的 PowerShell 或 macOS 的「终端」中运行以下命令。

```sh
npx --yes @officesdk/officesdk-plugin@1.0.10 --host dsh
```

安装完成后，重新打开 DSH，在「插件」中确认 OfficeSDK 已启用。新建对话，发送「请用 OfficeSDK 新建一个 Excel 文件，在 A1 写入 OK」。打开文件，确认表格可以编辑，且 A1 显示 OK。

在命令末尾加 `--guide` 可只查看安装步骤。加 `--check` 可只读检查插件版本、启用状态及与 DSH 的兼容性。

| 客户端（安装器标识） | 接下来怎么做 |
| --- | --- |
| DeepSeek Harness（`dsh`） | 按上面的步骤安装，重开 DSH 后在「插件」中确认 OfficeSDK 已启用。 |
| Codex（`codex`）、Antigravity（`antigravity`）、MiniMax Code（`minimax`）、ZCode（`zcode`） | 按提示在插件管理中启用 OfficeSDK，重开客户端。 |
| WorkBuddy（`workbuddy`） | 如果对话中限制安装，请在系统终端运行安装器提示的 `--host workbuddy` 命令。登记成功后，保存工作并完全退出，再重开 WorkBuddy。 |
| Hermes Agent（`hermes`） | 在「设置 → 插件」中启用 OfficeSDK，再新建会话。 |
| Cursor（`cursor`）、Grok Build（`grok`） | 在要编辑文件的项目中运行安装命令，接着在同一项目里打开文件。 |
| Kimi Work（`kimi`） | 若提示需要启用，在个人插件页更新并启用 OfficeSDK。 |
| 豆包工作（`doubao`） | 在「插件 · 技能 → 上传个人插件」中选择安装器输出的 ZIP。 |
| 千问办公（`qwen`） | 在「技能 · 扩展 → 专家套件 → 本地安装」中选择安装器输出的 ZIP。 |

<a id="first-open"></a>

### 3. 用 OfficeSDK 打开第一份文件

在当前工作区选一份 Word、Excel 或 PowerPoint 文件，让 AI Agent 用 OfficeSDK 打开它。如果对话中出现文件卡片，点击卡片进入编辑器。手边没有文件时，可以把[示例文件 sample.pptx](https://raw.githubusercontent.com/officesdk/officesdk-plugin/v1.0.5/test/fixtures/sample.pptx) 下载到工作区，再让 AI Agent 打开它。

**看到文件内容，快速开始就完成了。** 用自己的文件时，核对文件名和一处熟悉的正文、单元格或幻灯片。用示例时，编辑器应显示两页幻灯片，第一页标题是 **OfficeSDK sample deck**。

<a id="editor-capabilities"></a>
<a id="ai-edits"></a>

## ✏️ 和 AI 一起编辑文件

**新建文件时，先说清楚要交付什么。** 把会议记录交给 AI Agent，可以请它整理成 Word 纪要、把预算明细做成 Excel 工作簿，或为下次评审准备 PowerPoint。做表格时说明哪些列需要公式；做演示时说明听众、页数和风格。

**修改已有文件时，指出要改的位置和要保留的内容。** 打开文件，告诉 AI Agent 要改哪一段、哪块单元格或哪页幻灯片。改完后回到对应位置核对，需要时直接手动调整，再保存。

| 文件 | 可以怎样请 AI 修改 | 在编辑器里核对什么 |
| --- | --- | --- |
| **Word**（.docx） | 把月报最后一段压缩成两句话，保留交付日期和负责人。 | 对照原段落核对措辞和修订，再调整段落间距。 |
| **Excel**（.xlsx） | 在差额列写入公式，用实际支出减去预算。 | 点开一个结果单元格，核对公式引用，再将金额设为两位小数。 |
| **PowerPoint**（.pptx） | 把第 3 页的标题改成这次会议要决定的事项。 | 在第 3 页检查标题换行和文本框位置，再预览整页。 |

按三种编辑器的功能区统计，1.0.5 共有 **233 个一级入口**，其中 Word 81 个、Excel 64 个、PowerPoint 88 个。你可以在 Word 里插入脚注，在 Excel 里冻结表头，在 PowerPoint 里设置切换效果。统计按各编辑器的一级入口去重，表格函数和子菜单选项未逐项计入。

<a id="bundled-skills"></a>

<details>
<summary>工具设置、选区与撤销</summary>

如果客户端单独列出模型编辑工具，请一并启用。修改已有文件时，按客户端提示确认请求，再到文件中核对改动。

- Word 支持选中文字发起改写，Excel 支持选中最多 200 个连续单元格发起改写。
- PowerPoint 支持整批撤销一次 AI 修改。Word 或 Excel 的任务中途停止时，已经完成的修改会保留，保存前请核对。
- 新建 Word 文稿时，内置技能可以按会议纪要、周报或正式信函等版式起草。在 DeepSeek Harness 里新建 PowerPoint 时，默认只需确认页数。OfficeSDK 会根据内容逐页排版。想沿用现有模板时，可以直接说出模板名称或要求比较模板。

</details>

<a id="examples"></a>

## 🎬 插件演示

点击封面，观看用 OfficeSDK 编辑文件的英文演示，或[在 YouTube 上观看](https://www.youtube.com/watch?v=D8GwrO1wnWc)。

<p align="center"><a href="https://officesdk.com/sites/lusion/demo-v1/officesdk-demo-1.0-en-academic-v2.mp4"><img src="./assets/en-video.webp" width="960" alt="播放英文演示：在对话旁编辑 Office 文件" /></a></p>

<a id="docs"></a>

## 📚 插件开发文档

| 想了解什么 | 从这里开始 |
| --- | --- |
| 安装器如何识别客户端、选择适配包 | [通用安装器](https://github.com/officesdk/officesdk-plugin/tree/main/packages/installer) · [1.0.5 客户端安装清单](https://github.com/officesdk/officesdk-plugin/blob/v1.0.5/packages/installer/routes.json) |
| 文件页签和 AI 编辑工具如何接入不同客户端 | [文件工作区](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/packages/workspace) · [编辑工具](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/packages/core/src/agent) · [客户端适配源码](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/adapters/native) |
| 如何打包和测试插件，在哪里取正式安装包 | [打包工具](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/tooling/suite) · [测试命令](https://github.com/officesdk/officesdk-plugin/blob/v1.0.5/package.json) · [版本发布](https://github.com/officesdk/officesdk-plugin/releases) |

<a id="family"></a>

**相关产品。** OfficeSDK Desktop 用于桌面离线编辑，OfficeAPI 提供在线文件转换与预览。

<a id="community"></a>

## 💬 社区与反馈

遇到文件打不开、显示异常或保存失败，可以[提交 GitHub Issue](https://github.com/officesdk/officesdk-plugin/issues) 或发邮件到 [sdk-contact@officesdk.com](mailto:sdk-contact@officesdk.com)。请注明客户端、插件版本、文件格式和复现步骤。

[YouTube 演示频道](https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg) · [X 产品动态](https://x.com/officesdk)

<a id="license"></a>

## 📄 许可

插件源码采用 [MIT 许可证](https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE)。文档引擎和编辑器资源有各自的许可条款，详见[第三方组件声明](https://github.com/officesdk/officesdk-plugin/blob/main/NOTICE)和 [OfficeSDK 最终用户许可协议](https://officesdk.com/legal/eula)。

<p align="right"><a href="#readme-top">↑ 返回顶部</a></p>
