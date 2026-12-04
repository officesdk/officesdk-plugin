<a id="readme-top"></a>

<p align="center"><img src="./assets/zh-cover.webp" alt="OfficeSDK · plugin，右侧为 Word、Excel 和 PowerPoint 编辑器。" width="960" /></p>

<h1 align="center">在 Agent 工作区编辑 Office 文件</h1>

<p align="center">在 Agent 中安装插件，从一份word、excel、PowerPoint开始。</p>

<p align="center"><a href="#quick-start">🚀 快速开始</a> · <a href="https://officesdk.com/zh/features">✨ 产品功能</a> · <a href="https://officesdk.com/zh">🌐 官网</a> · <a href="#examples">🎮 演示</a> · <a href="https://officesdk.com/zh/blog">📝 博客</a></p>

<p align="center"><a href="./README.md">English</a> · <strong>简体中文</strong></p>

<p align="center">
<a href="https://github.com/officesdk/officesdk-plugin/releases"><img src="https://img.shields.io/github/v/release/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=4F46E5&amp;logo=github&amp;logoColor=white&amp;label=plugin" alt="Plugin release" /></a>
<a href="#agent-install"><img src="https://img.shields.io/badge/npm-install-CB3837?logo=npm&amp;logoColor=white" alt="用 npm 安装" /></a>
<a href="https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE"><img src="https://img.shields.io/github/license/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=0F766E&amp;label=plugin+license" alt="Plugin source license" /></a>
<a href="https://officesdk.com/legal/eula"><img src="https://img.shields.io/badge/Core-EULA-0F766E?style=flat&amp;labelColor=30363D&amp;color=0F766E" alt="Core license" /></a>
</p>

<p align="center">
<a href="https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg"><img src="https://img.shields.io/badge/YouTube-OfficeSDK-FF0033?style=flat&amp;labelColor=30363D&amp;color=FF0033&amp;logo=youtube&amp;logoColor=white" alt="OfficeSDK on YouTube" /></a>
<a href="https://x.com/officesdk"><img src="https://img.shields.io/badge/%40officesdk-18181B?style=flat&amp;labelColor=30363D&amp;color=18181B&amp;logo=x&amp;logoColor=white" alt="OfficeSDK on X" /></a>
</p>

<details>
<summary>目录</summary>

- [什么是 OfficeSDK for AI Agent（Plugin）？](#overview) · [使用 AI 编辑](#ai-edits) · [演示](#examples)
- [安装 OfficeSDK](#quick-start) · [指定客户端](#desktop-install) · [适配客户端](#host-install)
- [OfficeSDK 产品生态](#family) · [开发文档](#docs) · [反馈](#community) · [许可](#license)

</details>

<a id="overview"></a>

## 什么是 OfficeSDK for AI Agent（Plugin）？

OfficeSDK for AI Agent（Plugin）具备在 AI Agent 里直接编辑 Word 文稿、Excel 表格和 PowerPoint 幻灯片的能力。打开文件、修改内容和格式，再保存回原文件，整个过程都不用另开 Office 桌面软件。

<a id="editor-capabilities"></a>

### 现有编辑器能力

在 1.0.5 版本可操作 **233 项功能**（持续更新中），其中 Word 文稿 81 项、Excel 表格 64 项、PowerPoint 幻灯片 88 项。在文稿中，你可以调整段落格式、插入脚注和审阅修订。在表格中，你可以设置数据验证、使用数据透视表和冻结表头。在幻灯片中，你可以调整版式、设置切换效果和使用演示者视图。此统计覆盖功能区一级入口，未逐个计入表格函数和菜单里的详细选项。

在同一份文件里，你可以直接编辑，也可以指定 AI 修改哪段文字、哪块单元格或哪一页上的哪个文本框。比如，选中 Word 文稿的结论段让 AI 压缩篇幅，在它起草改写时继续校对前面的数据段。每处修改都可以回到原文位置核对。

| 文件 | 交给 Agent 的修改 | 在编辑器里核对 |
| --- | --- | --- |
| Word 文稿（`.docx`） | 把月报最后一段结论压缩到两句话。 | 通读上下文，调整段落间距，或查看修订。 |
| Excel 表格（`.xlsx`） | 在差额列填入「实际支出减去预算」的公式。 | 点开单元格核对公式，再把金额统一保留两位小数。 |
| PowerPoint 幻灯片（`.pptx`） | 把第 3 页标题改成这次会议需要决定的事项。 | 检查标题换行，移动文本框，再预览这一页。 |

<a id="ai-edits"></a>

### 确认与撤销 AI 修改

使用 AI 编辑前，请在插件页启用 **OfficeSDK** 和 **[OfficeSDK · 模型编辑工具](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/src/tools)**。修改已有文件时，AI 会先等你确认，再把改动逐步显示在右侧文件页签中。新建文稿或幻灯片时，你可以边生成边查看，随时停止。

PowerPoint 支持撤销 AI 的修改。处理 Word 或 Excel 时，中途停止或出错都不会自动撤销已完成的修改。保存回原文件前，可以先核对这些改动。

<a id="bundled-skills"></a>

### 内置的新建文件技能

插件内置两项新建文件技能，Agent 会根据要创建的文件类型选用。

- **Word**（`shimo-docx`）支持会议纪要、工作周报、产品需求文档、项目计划、项目建议书、正式信函和空白文档，也保留原有公文版式。正文在右侧逐段写入，会议决定、里程碑与建议书预算表在相应位置整体呈现。
- **PowerPoint**（`shimo-pptx`）可选团队工作汇报、培训与经验分享、空白幻灯片和原有蓝色品牌风格。可以在右侧查看各页生成进度，切回汇报会话继续查看已完成页。工作汇报可包含可编辑的环形图。

使用 **Excel** 时，可以请 Agent 新建工作簿或打开现有工作簿，再填写数据、写入公式。

<details>
<summary>从旧版 Skills 升级</summary>

如果曾手动安装 `dsh-docx-style` 或 `dsh-pptx-style`，升级后它们会与插件自带的新版 Skills 并列显示。可以移除手动安装的旧副本。原有的组件启用或停用设置会保留。

</details>

<a id="examples"></a>

### 插件演示视频

<p align="center"><a href="https://officesdk.com/sites/lusion/demo-v1/officesdk-demo-1.0-en-academic-v2.mp4"><img src="./assets/en-video.webp" alt="播放 OfficeSDK 插件英文演示" width="960" /></a></p>

[在 YouTube 上观看英文演示](https://www.youtube.com/watch?v=D8GwrO1wnWc)

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>

<a id="quick-start"></a>

## 安装 OfficeSDK

<a id="agent-install"></a>
<a id="terminal-install"></a>

把下面这条命令发给你正在使用的 Agent，让它为当前客户端安装 OfficeSDK。

~~~sh
npx --yes @officesdk/officesdk-plugin@latest
~~~

所有列出的客户端共用这条命令。安装器根据目标客户端和系统环境选择适配包。如果无法识别当前客户端，按提示选择即可。

也可以把[官方仓库地址](https://github.com/officesdk/officesdk-plugin)发给 Agent，请它在当前客户端执行上面的命令。

<a id="desktop-install"></a>

### 指定客户端

如果聊天环境没有提供客户端标识，可以在同一条命令中指定客户端。在 WorkBuddy 中运行 `npx --yes @officesdk/officesdk-plugin@latest --host workbuddy`，安装器会将下载的插件登记到本机 WorkBuddy。如果 WorkBuddy 提示本次聊天限制安装，请在系统终端执行这条带宿主名的命令，再重新打开 WorkBuddy。Hermes Agent 安装后，在「设置 → 插件」启用 OfficeSDK 桌面插件并新建会话。

<a id="host-install"></a>

### 适配客户端

DeepSeek Harness（DSH）、WorkBuddy、Codex、Antigravity、Grok Build、Hermes Agent、MiniMax Code、ZCode、Cursor、Kimi Work、豆包工作、千问办公。Kimi 使用个人插件库，豆包工作和千问办公按安装器提示在客户端导入个人插件包。

<a id="first-open"></a>

### 开始使用

在聊天中输入「帮我写一份会议纪要，保存为 Word 文档」。打开生成的文件，即可在 OfficeSDK 中继续编辑和保存。

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>

<a id="family"></a>

## 🌐 OfficeSDK 产品生态

<p align="center"><img src="./assets/zh-family.webp" alt="OfficeSDK Desktop 支持离线编辑，OfficeAPI 提供在线文档转换与预览" width="960" /></p>

- **OfficeSDK Desktop** 是用于离线编辑文档的桌面应用。
- **OfficeAPI** 提供文档转换和预览的在线 API。

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>

<a id="docs"></a>

## 📚 插件开发文档

| 资源 | 用途 |
| --- | --- |
| [编辑第一份 Word 文稿](https://officesdk.com/zh/docs/first-file) | 在 DeepSeek Harness 中修改一段文字，保存后重新打开文件核对。 |
| [插件问题排查](https://officesdk.com/zh/help#help-fix) | 排查打开文件和保存副本时遇到的问题。 |
| [插件架构与源码目录](https://github.com/officesdk/officesdk-plugin/blob/main/docs/OVERVIEW.md) | 了解 [DSH 适配层](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter)、[模型编辑工具](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/src/tools)和[本地文档引擎](https://github.com/officesdk/officesdk-plugin/blob/main/components/README.md)如何配合。 |
| [PowerPoint 样式模板](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/skills/shimo-pptx/styles/default) | 以默认样式为起点，自定义[配色、字体](https://github.com/officesdk/officesdk-plugin/blob/main/packages/dsh-adapter/skills/shimo-pptx/styles/default/style.json)和[版式](https://github.com/officesdk/officesdk-plugin/blob/main/packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx)。 |
| [构建与测试](https://github.com/officesdk/officesdk-plugin/blob/main/docs/BUILD.md) | 从源码打包插件，在本地运行测试并安装到 DSH。 |
| [发布、更新与回滚](https://github.com/officesdk/officesdk-plugin/blob/main/docs/NPM.md) | 查看 npm 发布渠道、GitHub Release 和版本回滚流程。 |

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>

<a id="community"></a>

## 💬 社区与反馈

- [GitHub Issues](https://github.com/officesdk/officesdk-plugin/issues) — 报告插件问题或提出功能建议。
- [sdk-contact@officesdk.com](mailto:sdk-contact@officesdk.com) — 通过邮件反馈使用问题或建议。
- [YouTube](https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg) — 观看 OfficeSDK 的文件编辑演示。
- [X · @officesdk](https://x.com/officesdk) — 关注产品更新。

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>

<a id="license"></a>

## 📄 许可

<p align="center"><img src="./assets/zh-license.webp" alt="插件源代码适用 MIT，OfficeSDK Core 适用商业 EULA；外部组件许可见正文" width="960" /></p>

[插件源码](https://github.com/officesdk/officesdk-plugin/tree/main/packages)采用 MIT 许可。插件使用的文档引擎和编辑器资源各有单独的许可条款。[插件许可证](https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE) · [组件许可说明](https://github.com/officesdk/officesdk-plugin/blob/main/NOTICE)

OfficeSDK Core 是商业软件。评估和生产使用均需取得许可文件或密钥。[Core 许可说明](https://github.com/officesdk/officesdk-core/blob/main/LICENSE.md) · [OfficeSDK 最终用户许可协议](https://officesdk.com/legal/eula)

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20%E8%BF%94%E5%9B%9E%E9%A1%B6%E9%83%A8-30363D?style=flat-square" alt="↑ 返回顶部" height="20" /></a></p>
