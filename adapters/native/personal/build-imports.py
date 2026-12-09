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

def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def skill(directory, host, runtime_path):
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
Start one editing session for this chat using `printf '%s' '{{}}' | office begin`.
If the host assigned a local task folder, send its absolute path in the JSON field
`workspace`. Reuse the returned session and the same original throughout this task.
Use `office list` for tool names. Pipe `{{"tool":"document_create"}}` to `office schema`
to inspect a tool before using it. Pipe a JSON object containing
`session`, `tool`, and `args` to `office call`. Pass JSON on stdin.

For Word, supply the intended filename and complete body to document_create.
For Excel, use spreadsheet_create, spreadsheet_edit, and spreadsheet_save.
For a new presentation, call presentation_plan, ask the user for the slide count
only, then repeat with confirmedChoices (slideCount) before presentation_create.
Use blank layouts and compose editable content. Only for an explicit request to use
or compare templates pass designMode=template, styles and the confirmed style. Use the corresponding read tool
for existing documents and follow revision tokens for edits.
For slide planning and advanced objects, consult PPT Skill v1.0 in the installed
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
    (dest / "SKILL.md").write_text(doc, encoding="utf-8")


def build(out, runtime_path, version, license_file, hosts):
    if not re.fullmatch(r"[0-9]+[.][0-9]+[.][0-9]+",version) or not re.fullmatch(r"[.]officesdk/personal/versions/[a-zA-Z0-9.-]+",runtime_path):
        raise ValueError("Invalid OfficeSDK runtime identity")
    out.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out) as temp:
        for host in (hosts or NAMES):
            folder = Path(temp) / host
            folder.mkdir()
            manifest = dict(name="officesdk", version=version, description=DESCRIPTION, author={"name":"OfficeSDK"})
            shutil.copy2(license_file, folder)
            skill(folder, host, runtime_path)
            runner = f"from pathlib import Path;import runpy;runpy.run_path(str(Path.home()/'{runtime_path}/office-mcp.py'),run_name='__main__')"
            server = {"command":sys.executable,"args":["-X","utf8","-IBc",runner,host]}
            if host in ("qwen", "doubao"):
                if host == "qwen":
                    manifest.update(name="officesdk-qwenwork-native", displayName="OfficeSDK", displayNameEn="OfficeSDK",
                                    displayNameCn="OfficeSDK", skills=["skills/officesdk"])
                    write_json(folder / ".claude-plugin/plugin.json", manifest)
                    write_json(folder / ".mcp.json", {"mcpServers":{"officesdk":server}})
                    shutil.copytree(folder, out / "Qwen Work", dirs_exist_ok=True)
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
