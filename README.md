<a id="readme-top"></a>

<p align="center"><img src="./assets/cover.webp" width="960" alt="The OfficeSDK editors for Word, Excel, and PowerPoint" /></p>

<h1 align="center">Edit Word, Excel, and PowerPoint files in your AI assistant</h1>
<p align="center">Ask your assistant for a first draft or a specific change, then finish editing in the same file.</p>

<p align="center"><a href="#quick-start">🚀 Quick start</a> · <a href="https://officesdk.com/en/features">✨ Features</a> · <a href="https://officesdk.com/en">🌐 Website</a> · <a href="#examples">🎮 Demo</a> · <a href="https://officesdk.com/en/blog">📝 Blog</a></p>
<p align="center"><strong>English</strong> · <a href="./README.zh-CN.md">简体中文</a></p>

<p align="center">
<a href="https://github.com/officesdk/officesdk-plugin/releases"><img src="https://img.shields.io/github/v/release/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=4F46E5&amp;logo=github&amp;logoColor=white&amp;label=plugin" alt="Plugin release" /></a>
<a href="#agent-install"><img src="https://img.shields.io/badge/npm-install-CB3837?logo=npm&amp;logoColor=white" alt="Install with npm" /></a>
<a href="https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE"><img src="https://img.shields.io/github/license/officesdk/officesdk-plugin?style=flat&amp;labelColor=30363D&amp;color=0F766E&amp;label=plugin+license" alt="Plugin source license" /></a>
<a href="https://officesdk.com/legal/eula"><img src="https://img.shields.io/badge/OfficeSDK-EULA-0F766E?style=flat&amp;labelColor=30363D&amp;color=0F766E" alt="License" /></a>
</p>

<p align="center">
<a href="https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg"><img src="https://img.shields.io/badge/YouTube-OfficeSDK-FF0033?style=flat&amp;labelColor=30363D&amp;color=FF0033&amp;logo=youtube&amp;logoColor=white" alt="OfficeSDK on YouTube" /></a>
<a href="https://x.com/officesdk"><img src="https://img.shields.io/badge/%40officesdk-18181B?style=flat&amp;labelColor=30363D&amp;color=18181B&amp;logo=x&amp;logoColor=white" alt="OfficeSDK on X" /></a>
</p>

<a id="overview"></a>

OfficeSDK is a plugin for editing Office files in the AI client you already use. Open a file from your workspace, adjust the formatting yourself, or ask your assistant to revise a paragraph, a range of cells, or a single slide. Review the changes in context and save them to the original file.

<details>
<summary>Contents</summary>

[Quick start](#quick-start) · [Client setup](#host-install) · [Open your first file](#first-open) · [Editing examples](#editor-capabilities) · [Demo](#examples) · [Development](#docs) · [Feedback](#community) · [License](#license)

</details>

<a id="quick-start"></a>
<a id="agent-install"></a>
<a id="terminal-install"></a>

## 🚀 Quick start

To install **OfficeSDK 1.0.11** on macOS or Windows, you’ll need Node.js 22.19.0 or later. Have an Office file ready, or use the sample presentation below.

<details>
<summary>Copy a request for your assistant to install OfficeSDK and open your first file</summary>

```text
Follow the instructions at https://github.com/officesdk/officesdk-plugin to install and enable OfficeSDK 1.0.11 in this client.
Run npx --yes @officesdk/officesdk-plugin@1.0.11. If the client blocks installation, tell me what remains and give me the exact action or command. Wait for me to finish, then verify the editor opens.
Open the file I specify in OfficeSDK. If I haven’t specified a file, download the sample below to the current workspace and open it.
https://raw.githubusercontent.com/officesdk/officesdk-plugin/v1.0.5/test/fixtures/sample.pptx
If I need to import the plugin or click a file card, tell me where to click. Once the file opens, tell me its name and what you see in the editor. If you can’t see the editor, ask me to confirm what’s on screen.
```

</details>

### 1. Install the plugin in your client

Paste this command into your assistant’s chat and ask it to run the installer for the current client.

```sh
npx --yes @officesdk/officesdk-plugin@1.0.11
```

<a id="desktop-install"></a>
<a id="host-install"></a>

### 2. Finish setup in your client

The installer usually detects your client. To choose one manually, use `--host` followed by the identifier in parentheses in the table below.

For example, to install OfficeSDK for DeepSeek Harness (DSH), open DSH once, save your work, and quit the app completely. Then run this command in PowerShell on Windows or Terminal on macOS.

```sh
npx --yes @officesdk/officesdk-plugin@1.0.11 --host dsh
```

Reopen DSH and confirm that OfficeSDK is enabled under **Plugins**. In a new chat, ask “Use OfficeSDK to create a new Excel file and put OK in A1.” Open the file and check that you can edit the spreadsheet and that A1 contains OK.

Append `--guide` to view the steps without installing, or `--check` to check the plugin version, activation status, and compatibility with DSH without changing your setup.

| Client (installer identifier) | What to do next |
| --- | --- |
| DeepSeek Harness (`dsh`) | Follow the steps above, reopen DSH, and confirm that OfficeSDK is enabled under **Plugins**. |
| Codex (`codex`), Antigravity (`antigravity`), MiniMax Code (`minimax`), ZCode (`zcode`) | Follow the prompts to enable OfficeSDK in the plugin manager, then reopen the app. |
| WorkBuddy (`workbuddy`) | If chat blocks installation, run the installer's suggested command with `--host workbuddy` in a system terminal. Once registration succeeds, save your work, quit WorkBuddy, and reopen it. |
| Hermes Agent (`hermes`) | Enable OfficeSDK under **Settings → Plugins**, then start a new session. |
| Cursor (`cursor`), Grok Build (`grok`) | Run the installer from the project where you plan to edit files, then open your file in that project. |
| Kimi Work (`kimi`) | If Kimi asks you to activate OfficeSDK, update and enable it on your personal plugins page. |
| Doubao Work (豆包工作, `doubao`) | Go to **插件 · 技能 → 上传个人插件** (upload a personal plugin) and select the ZIP file created by the installer. |
| Qwen Work (千问办公, `qwen`) | Go to **技能 · 扩展 → 专家套件 → 本地安装** (install an expert kit from a local file) and select the ZIP file created by the installer. |

<a id="first-open"></a>

### 3. Open your first file in OfficeSDK

Choose a Word, Excel, or PowerPoint file in your workspace and ask your assistant to open it in OfficeSDK. If a file card appears in chat, select it to open the editor. If you don’t have a file handy, download [sample.pptx](https://raw.githubusercontent.com/officesdk/officesdk-plugin/v1.0.5/test/fixtures/sample.pptx) to the workspace and ask your assistant to open it.

**Setup is complete when you can see the file’s contents in the editor.** For your own file, check its name and a familiar passage, cell, or slide. The sample has two slides. The title on slide 1 is **OfficeSDK sample deck**.

<a id="editor-capabilities"></a>
<a id="ai-edits"></a>

## ✏️ Edit a file with your assistant

**When starting a new file, describe what you need.** From the same meeting notes, you might ask for minutes in Word, a budget workbook in Excel, or slides for the next review in PowerPoint. For a workbook, specify which columns need formulas. For a presentation, describe the audience, slide count, and style.

**When revising a file, say where the change belongs and what to keep.** Open the file and point your assistant to a paragraph, a range of cells, or a slide. Review the edit in context, make any final adjustments yourself, and save.

| File | What you might ask | What to check in the editor |
| --- | --- | --- |
| **Word** (.docx) | Shorten the last paragraph of the monthly report to two sentences. Keep the delivery date and the name of the person responsible. | Review the wording in context, check tracked changes, and adjust paragraph spacing. |
| **Excel** (.xlsx) | In the variance column, subtract the budget from actual spending. | Open a result cell to check the formula references, then format the amounts to two decimal places. |
| **PowerPoint** (.pptx) | Rewrite the title on slide 3 to name the decision we need to make today. | Check where the title wraps, reposition the text box if needed, and preview the slide. |

In 1.0.5, the three editors have **233 top-level ribbon controls** across Word (81), Excel (64), and PowerPoint (88). For example, you can insert a footnote in Word, freeze a header row in Excel, or set a slide transition in PowerPoint. The count includes each top-level control once per editor and excludes individual spreadsheet functions and submenu options.

<a id="bundled-skills"></a>

<details>
<summary>Tool settings, selections, and undo</summary>

If your client lists model editing tools separately, enable them as well. When editing an existing file, follow the client’s confirmation prompt if one appears, then review the changes in the file.

- In Word, you can select text to rewrite. In Excel, you can request changes to a selection of up to 200 contiguous cells.
- In PowerPoint, you can undo a batch of AI edits in one step. If you stop a Word or Excel task midway through, completed edits stay in the file. Review them before saving.
- The built-in Word skill can draft meeting minutes, weekly reports, or formal letters. In DeepSeek Harness, confirm the slide count and OfficeSDK will design the slides around your content. To use a specific template, name it or ask to compare the available templates.

</details>

<a id="examples"></a>

## 🎬 Plugin demo

Select the cover to see how to edit a file with OfficeSDK in the English demo, or [watch it on YouTube](https://www.youtube.com/watch?v=D8GwrO1wnWc).

<p align="center"><a href="https://officesdk.com/sites/lusion/demo-v1/officesdk-demo-1.0-en-academic-v2.mp4"><img src="./assets/en-video.webp" width="960" alt="Play the English demo of OfficeSDK editing Office files beside the chat" /></a></p>

<a id="docs"></a>

## 📚 Plugin development

| Topic | Resources |
| --- | --- |
| How the installer detects a client and selects its adapter | [Universal installer](https://github.com/officesdk/officesdk-plugin/tree/main/packages/installer) · [Client installation routes in 1.0.5](https://github.com/officesdk/officesdk-plugin/blob/v1.0.5/packages/installer/routes.json) |
| How clients integrate file tabs and AI editing tools | [File workspace](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/packages/workspace) · [Agent tools](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/packages/core/src/agent) · [Client adapters](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/adapters/native) |
| How to package and test the plugin, and where to find releases | [Packaging tools](https://github.com/officesdk/officesdk-plugin/tree/v1.0.5/tooling/suite) · [Test scripts](https://github.com/officesdk/officesdk-plugin/blob/v1.0.5/package.json) · [Releases](https://github.com/officesdk/officesdk-plugin/releases) |

<a id="family"></a>

**Related products.** OfficeSDK Desktop supports offline document editing. OfficeAPI provides online file conversion and preview.

<a id="community"></a>

## 💬 Community and feedback

If a file won’t open, looks wrong, or fails to save, [open a GitHub issue](https://github.com/officesdk/officesdk-plugin/issues) or email [sdk-contact@officesdk.com](mailto:sdk-contact@officesdk.com). Include the client name, plugin version, file type, and steps to reproduce the problem.

[OfficeSDK on YouTube](https://www.youtube.com/channel/UCxtU8aZIS42F7-FCYkFb_Kg) · [Product updates on X](https://x.com/officesdk)

<a id="license"></a>

## 📄 License

The plugin source code is available under the [MIT License](https://github.com/officesdk/officesdk-plugin/blob/main/LICENSE). Separate terms apply to the document engine and editor resources. See the [component notices](https://github.com/officesdk/officesdk-plugin/blob/main/NOTICE) and the [License](https://officesdk.com/legal/eula).

<p align="right"><a href="#readme-top">↑ Back to top</a></p>
