# OfficeSDK for AI Agent

Open and edit Word documents, Excel workbooks, and PowerPoint presentations in your AI agent.

## Install in your agent

Paste this command into your agent’s chat and ask it to install OfficeSDK in the current client.

```sh
npx --yes @officesdk/officesdk-plugin@latest
```

The installer selects the adapter for your client. [Supported clients and installation guide](https://github.com/officesdk/officesdk-plugin#quick-start)

在当前 Agent 的对话框中发送上面的命令，即可运行 OfficeSDK 安装器。[中文安装指南](https://github.com/officesdk/officesdk-plugin/blob/main/README.zh-CN.md#quick-start)

If chat blocks installation, open PowerShell on Windows or Terminal on macOS. Use `--host workbuddy --guide` to see the steps. Use `--host workbuddy --check` to check registration without changing it, then open a file in a new chat to verify the editor.

对话受限时，按安装器提示在系统终端继续。追加 `--host workbuddy --guide` 只查看步骤，追加 `--host workbuddy --check` 只检查登记。请在新对话打开文件，确认 OfficeSDK 编辑器可以使用。
