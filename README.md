<a id="readme-top"></a>

<p align="center"><img src="./assets/cover.webp" alt="OfficeSDK · plugin. Word, Excel, and PowerPoint editors." width="960" /></p>

<h1 align="center">Edit Office files with your AI agent</h1>

<p align="center">Edit Word documents, Excel workbooks, and PowerPoint presentations alongside your AI agent.</p>

<p align="center"><a href="#quick-start">🚀 Quick start</a> · <a href="https://officesdk.com/en/features">✨ Features</a> · <a href="https://officesdk.com/en">🌐 Website</a> · <a href="#examples">🎮 Demo</a> · <a href="https://officesdk.com/en/blog">📝 Blog</a></p>

<p align="center"><strong>English</strong> · <a href="./README.zh-CN.md">简体中文</a></p>

<p align="center">
<a href="https://github.com/officesdk/officesdk-plugin/releases"><img src="https://img.shields.io/github/v/release/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=4F46E5&amp;logo=github&amp;logoColor=white&amp;label=plugin" alt="Plugin release" /></a>
<a href="#agent-install"><img src="https://img.shields.io/badge/npm-install-CB3837?logo=npm&amp;logoColor=white" alt="Install with npm" /></a>
<a href="https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE"><img src="https://img.shields.io/github/license/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=0F766E&amp;label=plugin+license" alt="Plugin source license" /></a>
<a href="https://officesdk.com/legal/eula"><img src="https://img.shields.io/badge/Core-EULA-0F766E?style=flat&amp;labelColor=30363D&amp;color=0F766E" alt="Core license" /></a>
</p>

<p align="center">
<a href="https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg"><img src="https://img.shields.io/badge/YouTube-OfficeSDK-FF0033?style=flat&amp;labelColor=30363D&amp;color=FF0033&amp;logo=youtube&amp;logoColor=white" alt="OfficeSDK on YouTube" /></a>
<a href="https://x.com/officesdk"><img src="https://img.shields.io/badge/%40officesdk-18181B?style=flat&amp;labelColor=30363D&amp;color=18181B&amp;logo=x&amp;logoColor=white" alt="OfficeSDK on X" /></a>
</p>

<details>
<summary>Contents</summary>

- [What is OfficeSDK for AI Agent (Plugin)?](#overview) · [AI edits](#ai-edits) · [Demo](#examples)
- [Install OfficeSDK](#quick-start) · [Select a client](#desktop-install) · [Agent clients](#host-install)
- [OfficeSDK ecosystem](#family) · [Developer guides](#docs) · [Feedback](#community) · [License](#license)

</details>

<a id="overview"></a>

## What is OfficeSDK for AI Agent (Plugin)?

OfficeSDK for AI Agent (Plugin) lets you edit Word documents, Excel spreadsheets, and PowerPoint presentations directly in your AI agent. Open a file, change its content and formatting, and save your edits to the original file without opening a separate Office desktop app.

<a id="editor-capabilities"></a>

### Editor features

In version 1.0.5, the three editors offer **233 top-level ribbon controls**.

- **Word · 81 features.** Format paragraphs, insert footnotes, and review tracked changes.
- **Excel · 64 features.** Set up data validation, use PivotTables, and freeze the header row so it stays visible as you scroll.
- **PowerPoint · 88 features.** Change slide layouts, apply transitions, and use Presenter View.

The count covers top-level ribbon controls and excludes individual spreadsheet functions and submenu options. The totals may change as we continue to update the editors.

You and your AI agent can edit the same file. You can ask the agent to revise a paragraph, update a range of cells, or edit a particular text box on a slide. For example, select the concluding paragraph of a Word document and ask the agent to shorten it while you check the figures in an earlier paragraph. You can review each change right where it was made.

| File type | Example request | What to check in the editor |
| --- | --- | --- |
| Word (`.docx`) | Shorten the final paragraph of the monthly report to two sentences. | Read the revised paragraph in context. Check its spacing or review the tracked changes. |
| Excel (`.xlsx`) | In the variance column, subtract budgeted spending from actual spending using a formula. | Select a cell to check its formula, then format the amounts to two decimal places. |
| PowerPoint (`.pptx`) | Rewrite the title of slide 3 so it states the decision we need to make at this meeting. | Check how the title wraps, reposition the text box if needed, and preview the slide. |

<a id="ai-edits"></a>

### Review and undo AI edits

Enable both **OfficeSDK** and **[OfficeSDK · model editing tools](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/src/tools)** on the plugin page. The agent asks for confirmation before applying changes to an existing file. Each change appears in the file tab beside your conversation. When the agent creates a new document or presentation, you can watch each section or slide appear and stop the agent at any time.

You can undo the agent’s edits to a PowerPoint presentation. In Word and Excel, stopping the agent or encountering an error does not automatically undo edits it has already applied. Review those edits in the editor before saving to the original file.

<a id="bundled-skills"></a>

### Built-in file creation skills

The **OfficeSDK · Default style skills** component includes two skills. Your agent selects the skill for the type of file you ask it to create.

- **Word** (`shimo-docx`). Ask for meeting minutes, a weekly report, a product requirements document, a project plan, a proposal, a formal letter, or a blank document. The editor writes a section at a time and fills meeting decisions, milestones and proposal budgets in place. The original Chinese official-document style is also available.
- **PowerPoint** (`shimo-pptx`). Choose a work update or retrospective, training and knowledge sharing, a blank slide, or the original blue presentation style. Watch the slides fill in and return to a report in progress to see which pages are ready. Work reports can include an editable doughnut chart.

For **Excel**, ask the agent to create a workbook or open an existing one, enter data, and add formulas.

<details>
<summary>Upgrading from older skills</summary>

If you installed `dsh-docx-style` or `dsh-pptx-style` manually, the old skills will appear alongside the bundled ones after you upgrade. You can remove the manually installed copies. If you previously disabled the skills component, it stays disabled after the upgrade.

</details>

<a id="examples"></a>

### Plugin demo

<p align="center"><a href="https://officesdk.com/sites/lusion/demo-v1/officesdk-demo-1.0-en-academic-v2.mp4"><img src="./assets/en-video.webp" alt="Play the OfficeSDK plugin demo in English" width="960" /></a></p>

[Watch the English demo on YouTube](https://www.youtube.com/watch?v=D8GwrO1wnWc)

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>

<a id="quick-start"></a>

## Install OfficeSDK

<a id="agent-install"></a>
<a id="terminal-install"></a>

Paste this command into your agent’s chat and ask it to install OfficeSDK in the current client.

~~~sh
npx --yes @officesdk/officesdk-plugin@latest
~~~

The same command works across the clients listed below. The installer selects the package for your client and platform. If the installer cannot identify the current client, it asks you to choose one.

You can also share the [official repository](https://github.com/officesdk/officesdk-plugin) with your agent and ask it to run the command above in the current client.

<a id="desktop-install"></a>

### Select a client

If the chat shell does not identify its client, specify it in the same command. For WorkBuddy, run `npx --yes @officesdk/officesdk-plugin@latest --host workbuddy`. The installer registers the downloaded plugin with WorkBuddy locally. If WorkBuddy restricts installs in chat, run that command in a system terminal and reopen WorkBuddy. In Hermes Agent, enable the OfficeSDK desktop plugin in Settings → Plugins, then start a new chat.

<a id="host-install"></a>

### Agent clients

DeepSeek Harness (DSH), WorkBuddy, Codex, Antigravity, Grok Build, Hermes Agent, MiniMax Code, ZCode, Cursor, Kimi Work, Doubao Work, and Qwen Work. Kimi uses its personal plugin library. For Doubao Work and Qwen Work, import the private package indicated by the installer.

<a id="first-open"></a>

### Open your first file

Ask your agent to write meeting minutes and save them as a Word document. Open the resulting file to edit and save it in OfficeSDK.

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>

<a id="family"></a>

## 🌐 OfficeSDK ecosystem

<p align="center"><img src="./assets/en-family.webp" alt="OfficeSDK Desktop for offline editing and OfficeAPI for online conversion and preview" width="960" /></p>

- **OfficeSDK Desktop** lets you edit documents offline.
- **OfficeAPI** provides a hosted API for converting and previewing documents.

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>

<a id="docs"></a>

## 📚 Plugin developer guides

| Resource | Use it to |
| --- | --- |
| [Edit your first Word document](https://officesdk.com/en/docs/first-file) | Edit a paragraph in DeepSeek Harness, save the file, and reopen it to check the result. |
| [Troubleshoot the plugin](https://officesdk.com/en/help#help-fix) | Resolve problems opening a file or finding a saved copy. |
| [Plugin architecture and repository layout](https://github.com/officesdk/officesdk-plugin/blob/main/docs/OVERVIEW.md) | See how the [DeepSeek Harness adapter](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter), [model editing tools](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/src/tools), and [local document engine](https://github.com/officesdk/officesdk-plugin/blob/main/components/README.md) work together. |
| [PowerPoint style template](https://github.com/officesdk/officesdk-plugin/tree/main/packages/dsh-adapter/skills/shimo-pptx/styles/default) | Customize the default [colors and fonts](https://github.com/officesdk/officesdk-plugin/blob/main/packages/dsh-adapter/skills/shimo-pptx/styles/default/style.json) and [slide layouts](https://github.com/officesdk/officesdk-plugin/blob/main/packages/dsh-adapter/skills/shimo-pptx/styles/default/template.pptx). |
| [Build and test the plugin](https://github.com/officesdk/officesdk-plugin/blob/main/docs/BUILD.md) | Build the plugin from source, run the tests, and install it in DeepSeek Harness. |
| [Release, update, and roll back](https://github.com/officesdk/officesdk-plugin/blob/main/docs/NPM.md) | Publish to npm, create a GitHub release, or roll back to an earlier version. |

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>

<a id="community"></a>

## 💬 Community and feedback

- [GitHub Issues](https://github.com/officesdk/officesdk-plugin/issues) — Report a plugin bug or request a feature.
- [sdk-contact@officesdk.com](mailto:sdk-contact@officesdk.com) — Email us with questions or feedback.
- [YouTube](https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg) — Watch OfficeSDK editing walkthroughs.
- [X · @officesdk](https://x.com/officesdk) — Follow product updates.

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>

<a id="license"></a>

## 📄 License

<p align="center"><img src="./assets/en-license.webp" alt="MIT for plugin source and the commercial EULA for Core. See the text for external component terms." width="960" /></p>

The [plugin source code](https://github.com/officesdk/officesdk-plugin/tree/main/packages) is licensed under the MIT License. Separate license terms apply to the document engine and editor resources. [Plugin license](https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE) · [Component notices](https://github.com/officesdk/officesdk-plugin/blob/main/NOTICE)

OfficeSDK Core is commercial software. Evaluation and production use require a license file or key. [Core license notice](https://github.com/officesdk/officesdk-core/blob/main/LICENSE.md) · [OfficeSDK EULA](https://officesdk.com/legal/eula)

<p align="right"><a href="#readme-top"><img src="https://img.shields.io/badge/%E2%86%91%20Back%20to%20top-30363D?style=flat-square" alt="↑ Back to top" height="20" /></a></p>
