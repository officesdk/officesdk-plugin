"""Check packaged entry points, including the VSIX and personal renderer shared by several routes."""
import json
import re
import sys
import tarfile
import zipfile
from pathlib import Path

DSH_ONLY = (
    "office_workflow", "office_team", "office_sources", "officesdk-workflow", "sbp-side",
    "待用户确认", "Awaiting confirmation", "acceptBatch", "accept-batch", "document-chat.mjs",
    "office-audit.mjs", "file-versions.mjs", "officesdk-sidechat", "documentChat",
)
REGISTRATIONS = {
    "antigravity": ["skills/officesdk"],
    "minimax": ["skills/officesdk"],
    "hermes": ["skills/shimo-docx", "skills/shimo-xlsx"],
    "codex": ["skills/officesdk", "skills/word-meeting-minutes", "skills/excel-inventory"],
    "grok": ["agent/skills/office-edit"],
    "cursor": ["cursor/skills/officesdk"],
    "workbuddy": ["skills/office-word", "skills/office-excel"],
    "zcode": ["skills/shimo-docx", "skills/shimo-xlsx"],
}
SKILLS = ("Word 原件续改与结构检查", "Excel 原件续改与公式核对")


def members(archive):
    if archive.suffix == ".vsix":
        with zipfile.ZipFile(archive) as package:
            return {p[10:] if p.startswith("extension/") else p: package.read(p) for p in package.namelist()}
    with tarfile.open(archive, "r:gz") as package:
        return {m.name[8:] if m.name.startswith("package/") else m.name: package.extractfile(m).read() for m in package if m.isfile()}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def verify(folder, installer):
    table = json.loads(members(installer)["routes.json"])
    dsh = members(folder / table["dsh"]["asset"])
    catalog = json.loads(dsh["skills-catalog.json"])["skills"]
    checked = set()
    for host, route in table.items():
        asset = route["asset"]
        if asset in checked:
            continue
        checked.add(asset)
        files = members(folder / asset)
        text = b"\n".join(name.encode()+b"\n"+data for name,data in files.items()
                         if name.endswith((".js",".cjs",".mjs",".json",".md",".mdc",".py",".html",".yaml",".yml")))
        for token in ("sbp-side", "document-chat.mjs", "officesdk-document-chat", "dsh-resource://sidechat/",
                      "在文档旁对话", "独立文档对话", "Discuss document", "Private document chat"):
            require(token.encode() not in text, asset + " still exposes " + token)
        if host == "dsh":
            for token in ("office_workflow","office_sources","office_team","acceptBatch"):
                require(token.encode() in text, "DSH feature missing: " + token)
        else:
            for token in DSH_ONLY:
                require(token.encode() not in text, asset + " exposes " + token)
            for client, paths in REGISTRATIONS.items():
                if table[client]["asset"] != asset:
                    continue
                prompts = b"\n".join(files[p+"/SKILL.md"] for p in paths)
                for label in SKILLS:
                    require(label.encode() in prompts, client+" missing "+label)
                require(b"DSH " not in prompts or b"`present`" not in prompts, client+" uses DSH delivery")
            if table["hermes"]["asset"] == asset:
                create = next(t for t in json.loads(files["runtime/tools.json"]) if t["name"]=="document_create")
                require("gongwen" in create["parameters"]["properties"], "Missing official Word schema")
        # Some adapters register a native wrapper and others ship the shared
        # prompt directly. The underlying PPT skill and assets must match.
        slides = [k[:-8] for k in files if k.endswith("/shimo-pptx/SKILL.md")]
        require(len(slides)==1, asset+" expected exactly one presentation skill")
        slide = slides[0]
        version = catalog["shimo-pptx"][0]["version"]
        require(("version: "+version).encode() in files[slide+"SKILL.md"], asset+" outdated PPT skill")
        if host != "dsh":
            labels = re.findall(rb"PPT Skill v([0-9]+[.][0-9]+)",text)
            require(labels and set(labels)=={version.rsplit(".",1)[0].encode()}, asset+" inconsistent PPT skill reference")
            require(b"`present`" not in files[slide+"references/host.md"], asset+" uses DSH delivery")
        for name, data in dsh.items():
            prefix = "skills/shimo-pptx/"
            if name.startswith(prefix) and not name.endswith(".md"):
                require(files.get(slide+name[len(prefix):])==data, asset+" inconsistent "+name)
        for fmt in ("docx","xlsx"):
            version = catalog["shimo-"+fmt][0]["version"]
            root = next(name[:-8] for name in files if name.endswith("/shimo-"+fmt+"/SKILL.md"))
            require(("version: "+version).encode() in files[root+"SKILL.md"], asset+" outdated "+fmt)
            src = "skills/shimo-"+fmt+"/"
            for item in ["checks/LICENSE.txt","checks/guide.md","templates/blank."+fmt]:
                require(files.get(root+item) == dsh[src+item], asset+" inconsistent "+root+item)
            for name, data in dsh.items():
                if name.startswith(src) and name != src+"SKILL.md":
                    require(files.get(root+name[len(src):]) == data, asset+" inconsistent "+name)
    for client in ["kimi","qwen","doubao"]:
        require(table[client]["asset"]==table["hermes"]["asset"], client+" lacks verified renderer")
    native = members(installer)
    personal = json.loads(native["personal/word-excel.json"])
    for name, label in zip(("word","excel"),SKILLS):
        require(label in personal[name], "Personal imports missing "+name)
    print("OfficeSDK Word, Excel and PPT skills verified. DSH-only features isolated across",len(table),"host routes.")


if __name__ == "__main__":
    verify(Path(sys.argv[1]), Path(sys.argv[2]))
