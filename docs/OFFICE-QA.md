# Office QA 独立工具 0.1.0

OfficeSDK 的 DSH 包使用宿主自带的运行环境和内置编辑器，见[生成检查、跨文件同步和修复授权](OFFICE-QA-DSH.md)。下方依赖和独立导出命令只适用于单独运行的工具。

适用于已保存的 .docx、.xlsx 和 .pptx。独立入口在 [packages/office-qa](../packages/office-qa/SKILL.md)。Codex 测试包保留原生编辑和交付工具，增加只读的 `officesdk_qa`。本地检查、渲染和副本修复均无需上传文档。

## 使用

Python 3.10 以上，建议 3.12。静态检查需要 lxml，Excel 另需 openpyxl。渲染及修复还需本机 PATH 能找到 soffice 和当前 Python 能导入 PyMuPDF。依赖版本见 [requirements.txt](../packages/office-qa/scripts/requirements.txt)。隔离模式不会读取用户级 site-packages。优先用已有虚拟环境，只有在允许安装时才另行准备依赖。插件用 `OFFICESDK_QA_PYTHON` 指定解释器，未配置时调用 python3。不会自动装包。

在仓库根目录运行以下示例。退出码 0 表示命令产出了检查或修复报告，不能据此判定文档合格。退出码 2 表示参数、依赖、文件或修复条件不满足。

```sh
QA=packages/office-qa/scripts/office_qa.py
FILE=test/office-qa/fixtures/issues.xlsx
python3 -IB "$QA" "$FILE"
python3 -IB "$QA" "$FILE" --render --evidence review-xlsx
```

第二条命令仅用于可信的本地文件。将 JSON 和渲染的 PDF 写入新的证据目录，保留原件。对不可信文件保持静态检查。外部资源、活动内容和签名会触发限制，静态筛查无法证明文件安全。不要将 QA 当作恶意文档隔离系统。渲染使用单独的本机 LibreOffice 配置，防止修改日常配置。输出含敏感数据时按原件保护。

修复由 Skill 在用户确认具体操作后调用本地命令。把本次 JSON 的 sha256 和选中且有 repair 值的 id 传入。可重复指定 --fix。不接受脚本、报告文件或任意补丁作为修复指令。无法访问宿主允许的文件或无权写入目标目录时停止。仅凭检查请求不可自动修复。

```sh
python3 -IB "$QA" "$FILE" --apply --expect-sha256 "$SHA256" --fix "$FINDING_ID" \
  --output reviewed.xlsx --evidence repair-xlsx
```

只在内存中更新选定的 XML 部件，复用其他成员的原始内容。先后检查和渲染两次，拒绝无效编号、签名、损坏、截断、原件变化、目标未消失、新增发现、渲染失败或路径冲突。用同卷临时文件和独占链接完成落盘，要求目标文件系统支持硬链接。原件不参与链接。副本再校验 SHA-256。回退直接打开原件。发生异常时以实际文件状态和报告为准，勿覆盖同名文件。

## 结果契约

- `schema=officesdk.office-qa/1`。检测返回 file、format、sha256、scope、status、render、coverage、limitations、summary 和 findings。位置按 1 起算。docx 段落和表格分开编号，无法映射的页为 null，pageSource=adjacent-rows 表示相邻两行定位到同一页。
- 每项包含 id、code、severity、basis、location、evidence 和 suggestion。仅可执行项带 repair。id 只在同一文件版本内选用，必须同时核对文件哈希。rule 是结构或属性事实，calculation 是限定公式计算，visual 是视觉风险。error、warning 和 info 均按发现条数统计。一处可有多条证据。
- blocked 表示损坏或格式不在处理范围。issues 表示存在发现。partial 表示没有发现但检查覆盖有缺口。no_findings 只针对已执行的规则。refused 表示拒绝执行。始终核查 render.status 和 limitations，部分检查未完成时不得宣称通过。
- copy_verified 表示修复前后的 before、after 报告及文件摘要已核对。查看 fixed、changedParts、output 和剩余发现。补全 Excel 默认样式前后按页比较渲染像素摘要，差异即拒绝。其他修复仍需人工判断版式。输出的可编辑文件保留公式、原生表格和形状。
- Codex 仅提供 `officesdk_qa({path, render?})`。复用当前工作区校验，遇到插件已知的未保存编辑会拒绝。宿主没有传递工作区时使用其已配置目录或独立草稿目录。其他应用中打开的未保存更改无法感知，路径访问受宿主和系统权限约束。

## 规则边界

| 范围 | 实施内容 | 未覆盖 |
|---|---|---|
| OPC | ZIP 完整性、CRC、大小和成员路径、XML 可解析性、DTD 拒绝、内容类型、主文档类型、关系来源和目标、无绑定关系 ID | 完整 ECMA XSD、Strict、加密文件、旧二进制和全部应用版本兼容性 |
| Word | 导出空页、相邻分页、孤立标题、正文样式异常、表格网格及行内图片宽度、固定行高、跨页行首尾文字 | 复杂分节的统一版心、嵌套表格、重复或跨页文字的精确页码、浮动对象全量碰撞 |
| Excel | 错误单元格、断开或缺失表引用、手动计算、数字缓存缺失与差异、依赖链、除零和循环引用 | Excel 全函数、动态数组、宏、共享公式、外部工作簿、业务口径 |
| PPT | 幻灯片顺序、对象 ID 和边界、字号、混用字体、显式 RGB 对比度、估算文本容量、近似对齐及相交 | 母版继承、组合与旋转、字体替换、渐变与图片背景、设计意图判断 |

Excel 使用 openpyxl 分词，独立解释普通数字、A1、跨表引用、括号、加减乘除和以单元格或矩形范围为参数的 SUM。使用 Decimal，比较相对误差 1e-12、绝对误差 1e-10，缓存写入 15 位有效数字。空值、文本参与、超限或不支持项均不替代为零。计数见 coverage.excel 下的 formulas、recalculated、failed、notComputed。渲染不等于验算。保存的错误标记和导出应用的显示可不同。

只开放五种限定操作。row-minimum 更改明确指定且低于显式字号的固定行高规则。numeric-cache 仅写回验算所得的数值缓存，不改输入和公式。move-inside 只平移可以容纳的普通未旋转形状，不缩放、不改文字。grow-textbox 仅在普通独立文本框满足布局限制且下方有空间时增加高度，保留字号、文字和宽度。normal-style 仅补充同时缺失的默认样式和样式基表，并要求所有格式引用均可核对。自动处理之前确认用户意图，例如出血可能是设计要求。DSH 中新稿默认在原路径完成质检和调整，已有文件仍需授权。适用条件及三轮上限见[生成流程](OFFICE-QA-DSH.md)。

输入最大 64 MiB，ZIP 展开最大 128 MiB、4096 项，单 XML 16 MiB。报告列前 250 项。PDF 最多 200 页，转换超时 60 秒。Excel 最多 20 万格，每个范围最多 1 万格，依赖深度 50，有限计算预算。单页超过 300 个内容对象不做两两比较。Word 超过 1 万个正文段落和表格时跳过版式分析。按文件串行执行。

## 构建与验证

沿用 [BUILD.md](BUILD.md) 的工具链，使用已验证的同版 DSH 压缩包、固定版本的 Kit 和编辑器。依赖和 SDK 资源准备完成后执行下列命令。仅 QA 参数生成独立测试包，常规构建不注册该工具，DSH 的集成测试包另走专用构建参数。生产版本未发布。测试包需要安装器完成本机资源校验和组装，不能直接把归档当作安装目录。

```sh
python3 -IB test/office-qa/test_workflow.py
python3 -IB test/office-qa/demo.py packages/office-qa /new/path/demo
node tooling/suite/pack-file-hosts.mjs "$DSH_TGZ" "$OUT" --office-qa-only
node test/office-qa/install-local.mjs "$OUT/officesdk-codex-1.0.12-qa.local.1.tar.gz" "$LAB" "$KIT" "$EDITOR"
python3 -IB test/office-qa/demo.py "$LAB/home/.codex/plugins/cache/officesdk/officesdk/1.0.12-qa.local.1/skills/office-qa" "$LAB/demo"
TMPDIR="$LAB/tmp" node test/office-qa/codex.mjs "$LAB/home" "$LAB/demo"
```

LAB 取尚不存在的绝对路径。安装脚本调用插件现有 prepareMarket、独立 HOME 和 CODEX_HOME 内的 Codex CLI，依赖已缓存时可指定 npm_config_offline=true。请勿用于日常账户。测试生成的演示样本只来自 fixtures，脚本只会对这些合成件应用预设修改。用 python-docx、XlsxWriter 和 python-pptx 可运行 samples.py 在新目录重建数据。

可另测 Codex App Server 的真实工具分发。测试版本未将工作区传给 MCP 时，按宿主的项目外草稿规则在隔离配置中准备样本，不修改权限。

```sh
DRAFTS="$LAB/home/.officesdk/codex/drafts"
mkdir -p "$DRAFTS"
cp -n "$LAB/demo/"*.docx "$LAB/demo/"*.xlsx "$LAB/demo/"*.pptx "$DRAFTS/"
TMPDIR="$LAB/tmp" node test/office-qa/codex.mjs "$LAB/home" "$DRAFTS" host
```

这里的 Codex 复现脚本不执行模型对话。Codex 工具分发、MCP 服务、Kit 读回和 UI 手测分开记录。后续宿主应复用此 Skill 目录及结果契约，分别实现工作区、保存状态、工具注册和交付适配，再进入对应宿主的分发和验收流程。

OfficeSDK 的质检流程包含独立检查、重算和复检。沿用本项目原有的 LibreOffice 私有配置与渲染方式、OfficeSDK 原件权限、Kit 读回及交付接口。未将第三方运行环境打入 Skill。
