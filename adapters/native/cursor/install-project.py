"""Connect the installed OfficeSDK editor to ordinary chats in one Cursor project."""
import argparse
import json
import os
from pathlib import Path
import shutil
import tempfile

def install(project, extension, source):
    root = project.resolve(strict=True)
    if not root.is_dir() or root in (Path.home(), Path("/")):
        raise ValueError("Choose a project folder")
    adapter = extension.resolve(strict=True) / "mcp.cjs"
    if not adapter.is_file() or not adapter.with_name("cursor-project.cjs").is_file():
        raise ValueError("Install this package's OfficeSDK VSIX in Cursor first")
    node = shutil.which("node")
    if not node:
        raise ValueError("Node.js is required")
    config = root / ".cursor/mcp.json"
    config.parent.mkdir(exist_ok=True)
    data = json.loads(config.read_text()) if config.exists() else {}
    servers = data.setdefault("mcpServers", {})
    name = "OfficeSDK Project"
    previous = servers.get(name)
    if previous and "--cursor-project" not in previous.get("args", []):
        raise ValueError("A different MCP server already uses the name OfficeSDK Project")
    servers[name] = {"command":node,"args":[str(adapter),"--cursor-project",str(root)]}
    with tempfile.NamedTemporaryFile(mode="w", dir=config.parent, delete=False) as f:
        json.dump(data,f,indent=2,ensure_ascii=False)
        f.write("\n")
    os.replace(f.name, config)
    rules = config.parent / "rules"
    rules.mkdir(exist_ok=True)
    shutil.copy2(source / "office-tasks.mdc", rules / "officesdk.mdc")
    skills = Path.home() / ".cursor/skills/officesdk"
    skills.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source / "skills/officesdk/SKILL.md", skills / "SKILL.md")
    print(config)

if __name__ == "__main__":
    p=argparse.ArgumentParser()
    p.add_argument("project",type=Path)
    p.add_argument("--extension",type=Path,default=Path.home()/".cursor/extensions/officesdk.officesdk-plugin-grok-1.0.2-local.5")
    args=p.parse_args()
    install(args.project,args.extension,Path(__file__).resolve().parent)
