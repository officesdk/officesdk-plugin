# OfficeSDK for MiniMax Code

macOS Apple Silicon 本机试用版。安装完整离线试用包，然后在 MiniMax Code 的本地会话打开 OfficeSDK。本地项目的普通聊天直接说“打开预算表.xlsx”，编辑器读写当前项目里的原件。未指定项目的试用目录为 ~/Documents/OfficeSDK-MiniMax。试用时使用虚构文件。
在聊天中可说「写一份工作周报，保存为星桥周报.docx，打开给我改」。右侧工具栏可保存、关闭，点文件列表里的卡片重开原件。新建 PPT 时，在聊天里的两步问卷选择页数和风格。提交后在右侧逐页写入。生成或修改完成并保存后，聊天回复会交付原件文件卡。点击文件卡进入 MiniMax 文件预览，继续编辑可回到右侧 OfficeSDK。
插件自带 Skill、默认路由 Hook、普通 MCP 和托管 MCP。普通 MCP 与 Skill 的本地命令通过当前用户独占的临时请求目录，将编辑交给已打开的同一编辑器。本机引擎由外层安装器单独安装至 ~/Library/Application Support/OfficeSDK MiniMax/engine；Mini App 包内只含可移植文件。插件不读取账号凭据，也不主动发起外部网络请求。聊天模型和授权由 MiniMax Code 管理。

## Tested environment

在 MiniMax 主窗口右上角点「最大化」即可收起聊天，左上角可收起侧边栏，让编辑器占满窗口宽度。点「还原」回到原会话，侧边栏可按原布局展开。OfficeSDK 工具栏的专注模式按钮提供这两个宿主控件的操作说明。

MiniMax Code 3.1.19（中国版），Apple Silicon Mac。本地聊天可以直接说“打开星港试航.docx”或“写一份工作周报”。插件的 UserPromptSubmit Hook 为办公请求提供默认路由，Skill 通过 MiniMax 内置 miniapp 打开右侧编辑器。宿主原生附件卡仍采用自带预览。文稿页内的返回箭头关闭文件并显示文件列表。

## Data & access

有办公请求时，插件根据宿主 Hook 提供的工作目录识别当前本地项目；读取及保存均使用该项目中的原件。项目内含子目录时可用完整文件路径。无项目上下文时可使用试用目录。自定义快速访问工具栏里的选项保存在 MiniMax 分配的插件数据目录。只有本地 updates 目录存在更高版本的安装包及相符的 release.json 版本、文件名、SHA-256 时，才会显示更新按钮。该目录在 ~/Library/Application Support/OfficeSDK MiniMax 下。
