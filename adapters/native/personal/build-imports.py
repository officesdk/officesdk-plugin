"""Build only the host import descriptors; leave native registration to the host."""
import argparse
import os
import subprocess
import json
import re
import shlex
import sys
import shutil
import tempfile
import zipfile
from pathlib import Path

SOURCE = Path(__file__).resolve().parent
DESCRIPTION = "使用 OfficeSDK 创建、编辑和保存 Word、Excel、PPT 原件。Create, edit and save Word documents, Excel workbooks and PowerPoint presentations."
NAMES = {"kimi": "Kimi Work", "qwen": "千问办公", "doubao": "豆包工作"}

FORMAT_SKILLS = {
    "officesdk-word": "把会上定的事留成会议纪要、整理决定或待办，含只写两行、每项一行等简短要求。创建或修改周报、通知、报告，交付可编辑 Word 原件。Create or edit meeting minutes and reports in DOCX.",
    "officesdk-excel": "新建能接着填的物料台账、出入库明细或预算表，结余自动计算，交付可继续填写的 Excel 原件。Create an editable XLSX inventory or budget tracker.",
    "officesdk-ppt": "准备投屏逐页讲的材料、培训课件或汇报演示，按确认页数生成可编辑的 PPT。Create editable PowerPoint training slides and presentations.",
}


# Qwen presents the localized field separately in the skills picker. Keep
# the task trigger, the expected file and the exclusions together there.
QWEN_TASKS = {
    "officesdk": "OfficeSDK 用于一次交付多份可编辑文件、在工作台继续修改原件或用户指定 OfficeSDK 时。单份会议纪要、物料台账、投屏培训稿分别用 Word、Excel、PPT 入口。",
    "officesdk-word": "整理会议纪要、会上定的事、决议或待办并留存给同事时，默认生成可编辑的 Word 文档。两行纪要或每项一行也适用，无需指定文件格式。也可续改现有 DOCX。",
    "officesdk-excel": "做物料台账、登记入库和领用、自动计算剩余数量或做预算表时，默认生成带公式且下次能接着填的 Excel 工作簿。也可续改现有 XLSX。",
    "officesdk-ppt": "给新人或志愿者准备投屏逐页讲的培训材料、演示课件或汇报时，默认生成可编辑的 PPT 幻灯片。新稿只确认页数，按内容排版。也可续改现有 PPTX。",
}


def qwen_header(name, version, english=""):
    description = QWEN_TASKS[name] + "仅需聊天文字或已指定其他工具时除外。"
    return (f"---\nname: {name}\n" + f"description: {description}{english}\n"
            f"description_zh: {description}\nversion: {version}\n---\n")


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def skill(directory, host, runtime_path, version):
    dest = directory / "skills/officesdk"
    dest.mkdir(parents=True)
    command = f'{shlex.quote(sys.executable)} "$HOME/{runtime_path}/office.py" {host}'
    doc = f"""---
name: officesdk
description: {DESCRIPTION} Default for writing reports or meeting minutes, tracking stock or expenses, budgets, and preparing presentations. 工作总结、会议纪要、库存台账、预算、汇报演示直接使用本技能。
---

“帮我写份工作总结”或“做个预算表”的交付物分别是 Word 和 Excel。会议纪要、周报与报告用 Word，预算、台账与项目跟踪用 Excel，汇报演示用 PowerPoint。用户指定其他应用或只要聊天文本时按其要求执行。
Use the installed OfficeSDK editor for ordinary document, spreadsheet and slide tasks.
First use officesdk_start, then officesdk_schema and officesdk_call. If the host exposes only the skill, use the local command below.

```sh
office() {{ {command} "$@"; }}
```

In each shell invocation define the function above or use the full command.
Only run begin once. A session ID means the editor can be requested, not that a file has been created.
如工具失败，直接说明失败步骤和可用入口，不要重复建会话、另用脚本生成或交付空稿。
Start one editing session for this chat using `printf '%s' '{{}}' | office begin`.
If the host assigned a local task folder, send its absolute path in the JSON field
`workspace`. Reuse the returned session and the same original throughout this task.
Use `office list` for tool names. Pipe `{{"tool":"document_create"}}` to `office schema`
to inspect a tool before using it. Pipe a JSON object containing
`session`, `tool`, and `args` to `office call`. Pass JSON on stdin.

用户只要两行纪要且没有要求表格或模板时，首次 document_create 传 template="blank"，intent 保留“两行”要求，content 逐行写两项决定，省略 meetingDecisionCount。保留原始人名和日期。不要先建会议表格再另建一份。
台账数量用 JSON 数字，保留编号中的前导零。预留可续填的相对引用公式，如 =IF(COUNTA(C2:D2)=0,"",C2-D2)。空行不显示上行结余。只写用户提供的业务数据。
For Word, supply the intended filename and complete body to document_create.
For Excel, use spreadsheet_create, spreadsheet_edit, and spreadsheet_save.
For a new presentation, call presentation_plan and ask only for the slide count.
Wait for the answer. Stop on cancellation. Reuse the same session and args, including path,
and call presentation_plan again with confirmedChoices at the TOP LEVEL alongside args.
Example only if the user chose 2 pages: `"confirmedChoices":{{"slideCount":2}}`.
Continue only when status is confirmed. Call presentation_create with the same session
and path, using the confirmed numeric slideCount. Do not add a style for content-led slides.
When the editor requests opening the workbench, open it and replay that same create request
once. If creation fails, report the tool error and stop. Do not search installation files.
Use blank layouts and compose editable content. Only for an explicit request to use
or compare templates pass designMode=template, styles and the confirmed style. Use the corresponding read tool
for existing documents and follow revision tokens for edits.
For slide planning and advanced objects, consult PPT Skill v1.1 in the installed
editor at {Path.home() / runtime_path / "editor/skills/shimo-pptx/SKILL.md"}.
Follow this client's confirmation and delivery steps. Use basic live slides if
optional Python dependencies are missing. Keep the source when generating a copy.

When an operation returns open_in_kimi_workbench, load the native InAppBrowser tool
and execute the returned navigate action in this conversation before retrying the same
operation. This opens the OfficeSDK editor in Kimi's right workbench as work begins.
The launch URL is single use. Keep it out of messages, file links, and shell commands.
If the tool is unavailable, keep the file task going with workbenchUnavailable=true
and explain the Browser setting in Kimi. Do not launch a system browser.
On delivery, use the returned find_tab action to focus the existing editor. Deliver the
actual original from the returned workspace using this host's file attachment.
Report errors returned by the editor. Keep local service credentials private.
"""
    if host != "kimi":
        start = doc.index("When an operation returns")
        doc = doc[:start] + """For open_in_host_workbench, navigate directly to the one-time local URL in the current
client's built-in browser tab, then retry the operation. Keep the URL private. Use the existing
tab for subsequent edits. Deliver the original file as the host's attachment.
"""
    if sys.platform == "win32":
        exe = sys.executable.replace("'", "''")
        entry = str(Path.home() / runtime_path / "office.py").replace("'", "''")
        definition = f"function office {{ $OutputEncoding = [Text.UTF8Encoding]::new($false); & '{exe}' -X utf8 -IB '{entry}' {host} @args }}"
        doc = doc.replace('```sh\noffice() { ' + command + ' "$@"; }', '```powershell\n' + definition)
        doc = doc.replace("printf '%s' '{}'", "'{}'")
    supplements = Path(__file__).with_name("word-excel.json")
    guidance = {}
    if supplements.is_file():
        guidance = json.loads(supplements.read_text(encoding="utf-8"))
    if host in ("qwen", "doubao"):
        # Retain the original skill name for explicit invocation and existing installations.
        body = doc.split("---\n", 2)[2]
        if host == "doubao":
            body = body.replace("First use officesdk_start, then officesdk_schema and officesdk_call. If the host exposes only the skill, use the local command below.",
                                "Use the local command below. If local execution is unavailable, explain that this session cannot reach the OfficeSDK desktop runtime. Do not claim an original was saved.")
        if host == "qwen":
            body = ("\n在千问办公当前任务中交付。若任务已有 outputs 文件夹，用其绝对路径作为 workspace，"
                    "文件名只写一次，直接在该目录创建和编辑同一份原件。"
                    "不要先生成临时稿再另建同名文件。交付文件即可，未获用户授权不向他人发送。\n" + body)
        for name, description in FORMAT_SKILLS.items():
            target = dest.parent / name
            target.mkdir()
            header = (qwen_header(name, version, description.rpartition("。")[2]) if host == "qwen"
                      else f"---\nname: {name}\ndescription: {description}\n---\n")
            supplement = guidance.get(name.partition("-")[2], "")
            (target / "SKILL.md").write_text(header + body + "\n" + supplement, encoding="utf-8")
        doc = "---\nname: officesdk\ndescription: OfficeSDK 可编辑原件入口。把会上定的事留成会议纪要、做能接着填且自动算结余的物料台账、准备投屏逐页讲的培训材料。支持 Word、Excel、PPT 和多文件交付，用户指定其他应用或仅要聊天文字时除外。\n---\n" + body
        if host == "qwen":
            doc = qwen_header("officesdk", version) + body
    if guidance:
        doc += "\n" + guidance["word"] + "\n\n" + guidance["excel"] + "\n"
    (dest / "SKILL.md").write_text(doc, encoding="utf-8")


def build(out, runtime_path, version, license_file, hosts):
    # The installer embeds the version and the first 16 hex digits of its runtime digest.
    if not re.fullmatch(r"[0-9]+[.][0-9]+[.][0-9]+(?:-test[.][0-9]+)?", version):
        raise ValueError("Invalid OfficeSDK runtime identity")
    runtime_prefix = f".officesdk/personal/versions/{version}-"
    if not runtime_path.startswith(runtime_prefix) or not re.fullmatch(r"[0-9a-f]{16}", runtime_path[len(runtime_prefix):]):
        raise ValueError("Invalid OfficeSDK runtime identity")
    out.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out) as temp:
        for host in (hosts or NAMES):
            folder = Path(temp) / host
            folder.mkdir()
            manifest = dict(name="officesdk", version=version, description=DESCRIPTION, author={"name":"OfficeSDK"})
            shutil.copy2(license_file, folder)
            skill(folder, host, runtime_path, version)
            runner = f"from pathlib import Path;import runpy;runpy.run_path(str(Path.home()/'{runtime_path}/office-mcp.py'),run_name='__main__')"
            server = {"command":sys.executable,"args":["-X","utf8","-IBc",runner,host]}
            if host in ("qwen", "doubao"):
                manifest["description"] = "OfficeSDK · 会议纪要、可续填台账、投屏培训稿，直接创建和编辑 Word、Excel、PPT 原件。"
                if host == "qwen":
                    manifest.update(name="officesdk-qwenwork-native", displayName="OfficeSDK", displayNameEn="OfficeSDK",
                                    displayNameCn="OfficeSDK", skills=["skills/officesdk", *(f"skills/{name}" for name in FORMAT_SKILLS)])
                    write_json(folder / ".claude-plugin/plugin.json", manifest)
                    write_json(folder / ".mcp.json", {"mcpServers":{"officesdk":server}})
                    shutil.copytree(folder, out / "Qwen Work", dirs_exist_ok=True)
                    # Normal Skills and Expert Suite commands have different discovery scopes.
                    # The local Skills importer expects one SKILL.md at the archive root.
                    text = (folder / "skills/officesdk/SKILL.md").read_text(encoding="utf-8")
                    body = text.split("---\n", 2)[2]
                    trigger = ("创建或修改可编辑的会议纪要、周报、物料台账、预算表、投屏培训稿和演示文稿。"
                               "会上定的事按要求整理成 Word，出入库登记自动计算 Excel 结余，逐页讲解生成 PPT。"
                               "仅需聊天文字或已指定其他工具时除外。")
                    header = (f"---\nname: officesdk-workbench\ndescription: {trigger} "
                              "Create editable meeting minutes, inventory trackers and slide decks with OfficeSDK.\n"
                              f"description_zh: {trigger}\nversion: {version}\n---\n")
                    with zipfile.ZipFile(out / f"OfficeSDK-QwenWork-Skill-{version}.zip", "w", compression=zipfile.ZIP_DEFLATED) as skill_zip:
                        skill_zip.writestr("SKILL.md", header + body)
                    prefix = "QwenWork"
                else:
                    manifest.update(name="officesdk-doubao-work",extensions={"com.doubao":{"displayName":{"zh":"OfficeSDK","en":"OfficeSDK"},"pluginVisiblePlatforms":["pc"]}})
                    write_json(folder / "plugin.json", manifest)
                    write_json(folder / "project.json", {"publicationType":"PERSONAL","resourceType":"plugin"})
                    prefix = "DoubaoWork"
                with zipfile.ZipFile(out / f"OfficeSDK-{prefix}-{version}.zip", "w", compression=zipfile.ZIP_DEFLATED) as archive:
                    for file in sorted(folder.rglob("*")):
                        if file.is_file():
                            archive.write(file,file.relative_to(folder))
                continue
            # Kimi accepts executable names on PATH or an entry point inside the plugin.
            if sys.platform == "win32":
                program = os.environ.get("OFFICESDK_PY_LAUNCHER", "python.exe")
                if program not in ("py.exe", "python.exe", "python3.exe"):
                    raise ValueError("Unsupported Python launcher")
                prefix = ["-3"] if program == "py.exe" else []
                server = {"command": program, "args": prefix + ["-X", "utf8", "-IBc", runner, host]}
                hook = subprocess.list2cmdline([sys.executable, "-X", "utf8", "-IB", str(Path.home() / runtime_path / "kimi-office-intent.py")])
            else:
                hook = f'{shlex.quote(sys.executable)} -IB "$HOME/{runtime_path}/kimi-office-intent.py"'
                launcher = folder / "officesdk-mcp"
                launcher.write_text(
                    f'#!/bin/sh\nexec {shlex.quote(sys.executable)} -IBc {shlex.quote(runner)} kimi\n'
                )
                launcher.chmod(0o755)
                server = {"command": "./officesdk-mcp", "args": []}
            (folder / "hooks").mkdir()
            shutil.copyfile(SOURCE / "kimi-office-intent.py", folder / "hooks/office-intent.py")
            manifest.update(author="OfficeSDK", skills="./skills/",
                            mcpServers={"officesdk":server},
                            systemPrompt="普通办公文件交付优先加载本插件的 officesdk 技能并调用本机编辑器。Follow explicit requests for another app or chat-only text.",
                            keywords=["Word", "Excel", "PowerPoint", "工作总结", "会议纪要", "预算表", "汇报演示"],
                            skillInstructions="For everyday office deliverables load the officesdk skill first, even if no app or extension is named. 工作总结、周报、会议纪要默认生成 Word 原件，预算、台账用 Excel，幻灯片用 PowerPoint。尊重用户点名的其他工具和只要聊天文字的要求。",
                            hooks=[{"event":"UserPromptSubmit", "command":hook , "timeout":3}],
                            interface={"displayName":"OfficeSDK","shortDescription":DESCRIPTION,"category":"PRODUCTIVITY"})
            write_json(folder / "kimi.plugin.json", manifest)
            dest = out / "Kimi Work"
            shutil.copytree(folder, dest, dirs_exist_ok=True)


if __name__ == "__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("out",type=Path)
    parser.add_argument("runtime")
    parser.add_argument("version")
    parser.add_argument("license",type=Path)
    parser.add_argument("--hosts",choices=NAMES,nargs="+")
    args=parser.parse_args()
    build(args.out,args.runtime,args.version,args.license,args.hosts)
