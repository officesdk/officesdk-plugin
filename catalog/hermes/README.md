# OfficeSDK for Hermes

Create, edit, and save Word documents, Excel workbooks, and PowerPoint presentations alongside a Hermes Desktop conversation. Open an OfficeSDK delivery card to continue editing the file in the right-hand pane. Supported formats are DOCX, XLSX, and PPTX.

![A saved three-slide presentation in the OfficeSDK editor](docs/presentation-editor.png)

## Start

Use Hermes Agent 0.22.0 or later on an Apple silicon Mac with Node.js 22.19 or later on the Hermes process PATH. Enable OfficeSDK in Hermes and enable its Desktop UI in Settings → Plugins. In a new conversation, ask “Write a one-page meeting summary and save it as Review-notes.docx.” Open the resulting file card, change a paragraph, and save it to the original file.

The first time you open the panel or use an editing tool, OfficeSDK downloads OfficeSDK Core runtime and editor resources at the version pinned in kit-manifest.json from the official OfficeSDK GitHub release and the @officesdk/officesdk-core-editor npm package. The package includes the expected hashes in kit-manifest.json. An initial internet connection is required.

## Files, processes, and permissions

- A local Python bridge starts a Node.js process and the native OfficeSDK document engine. The editor service listens on loopback. macOS sandbox-exec limits its network access. Setup and the user's explicit website or feedback actions run separately. The plugin reads and writes Office files in the session workspace and files explicitly opened by the user. Saving updates the original.
- The Hermes profile's officesdk-data directory contains engine resources, workspace settings, local file-card references, recovery state, and the loopback service descriptor. The plugin reads the current conversation's messages and tool results from the Hermes profile's state.db to associate completed files with their delivery cards. File names and selected content can be included in the current Hermes conversation and sent to its configured model provider.
- File and folder actions can invoke Finder, macOS file dialogs, the clipboard, and Python thumbnail helpers. PDF export, where available, uses a locally installed LibreOffice. The OfficeSDK tools use the agent's existing approval settings. No separate OfficeSDK sign-in is required. The local editor service may remain running between conversations.
- The catalog build uses Hermes's transcript directive, pane, and composer APIs. Open a document from its OfficeSDK card or ask Hermes to open it by name. When the Hermes catalog pins a newer revision, run `hermes plugins update officesdk` to install it.

Support: sdk-contact@officesdk.com. The plugin integration and the separately downloaded OfficeSDK Core components have distinct licenses. See LICENSE, THIRD-PARTY-NOTICES.md, and the notices shipped with the runtime.
