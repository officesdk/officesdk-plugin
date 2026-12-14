"""Use the installed editor from a native desktop extension or skill."""
import argparse
import tempfile
import json
import os
from pathlib import Path
import re
import sys
import uuid

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "editor"))
import bridge
from native_questions import form

HOST_NAMES = {"kimi": "Kimi Work", "qwen": "千问办公", "doubao": "豆包工作"}
VERSION = json.loads((ROOT / "editor/package.json").read_text(encoding="utf-8"))["version"]
TOOLS = json.loads((ROOT / "editor/runtime/tools.json").read_text(encoding="utf-8"))


def visible(value):
    if isinstance(value, dict):
        private = {"auth", "token", "bearer", "authorization", "capability", "headers", "editorurl", "viewurl"}
        return {k: visible(v) for k, v in value.items() if k.lower() not in private}
    if isinstance(value, list):
        return [visible(item) for item in value]
    if isinstance(value, str):
        return re.sub(r"https?://(?:127\.0\.0\.1|localhost|\[::1\])[^\s\"']*", "[local editor]", value)
    return value


def lock_session(handle):
    # Serialize requests per session. Closing the handle releases the OS lock
    # even if a host disconnects or a tool raises an exception.
    if os.name == "nt":
        import msvcrt
        handle.seek(0)
        msvcrt.locking(handle.fileno(), msvcrt.LK_LOCK, 1)
    else:
        import fcntl
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX)


def execute(host, action, request):
    base = ROOT.parent.parent / "profiles" / host
    bridge.DATA = base / "services" / ROOT.name
    workspace = Path(json.loads((base / "settings.json").read_text(encoding="utf-8"))["workspace"])
    if action == "version":
        return {"host": HOST_NAMES[host], "version": VERSION}
    if action == "list":
        return [t["name"] for t in TOOLS]
    if action == "schema":
        return next(t["parameters"] for t in TOOLS if t["name"] == request["tool"])
    if action == "begin":
        session = str(uuid.uuid4())
        root = Path(request.get("workspace") or workspace).expanduser().resolve(strict=True)
        # An explicit task directory is allowed; never confer a system or home-wide grant.
        if (not root.is_dir() or root in (Path("/"), Path.home()) or
            not any(parent in root.parents or root == parent for parent in
                    (Path.home(), Path(tempfile.gettempdir()).resolve()))):
            raise ValueError("Choose a task folder inside your home or temporary workspace.")
        (base / "sessions").mkdir(exist_ok=True, mode=0o700)
        with (base / "sessions" / session).open("x") as f:
            json.dump({"workspace": str(root)}, f)
        return {"session": session, "workspace": str(root)}
    session = str(uuid.UUID(request["session"]))
    name = request["tool"]
    if name not in {t["name"] for t in TOOLS}:
        raise ValueError("Unknown OfficeSDK tool")
    args = request["args"]
    if not isinstance(args, dict):
        raise ValueError("args must be an object")
    choices = None
    if name == "presentation_plan":
        questions, pages, styles = form(args)
        choices = request.get("confirmedChoices")
        if not choices:
            return {"status": "awaiting_user", "questions": questions}
        if (not isinstance(choices, dict) or not re.fullmatch(r"[1-9][0-9]?|100", str(choices.get("slideCount")))
                or (styles and choices.get("style") not in styles.values())):
            raise ValueError("Use the plan confirmed by the user.")
        choices = {"slideCount": str(choices["slideCount"]), **({"style": choices["style"]} if styles else {})}
    with (base / "sessions" / session).open("r+") as f:
        lock_session(f)
        record = json.load(f)
        body = {"session": session, "cwd": record["workspace"]}
        if name != "presentation_plan":
            panel = bridge.call("bind", dict(body, surface="kimi-workbench"))
            if not panel.get("ready") and not request.get("workbenchUnavailable"):
                if host != "kimi":
                    return {"status":"open_in_host_workbench", "applied":False, "url":panel["launch"],
                            "instruction":"Navigate to this URL in the current client's built-in browser tab, then retry. Keep the one-time URL out of public messages and the system browser."}
                return {
                    "status": "open_in_kimi_workbench",
                    "applied": False,
                    "action": {"tool": "InAppBrowser", "action": "navigate",
                               "params": {"url": panel["launch"], "newTab": True}},
                    "instruction": "Open this in the current Kimi chat's right panel using the native InAppBrowser tool. Then repeat the same OfficeSDK operation. If browser control is unavailable, repeat with workbenchUnavailable=true and tell the user. Never open an external browser or print this link."
                }
        else:
            bridge.call("bind", body)
        result = visible(bridge.call("tool", dict(body, name=name, args=args, humanChoices=choices)))
        if isinstance(result, dict) and name != "presentation_plan" and host == "kimi" and panel.get("ready") and (name.endswith("_save") or result.get("officeFileCard")):
            result["workbench"] = {"tool": "InAppBrowser", "action": "find_tab", "params": {"url": panel["url"]},
                                   "instruction": "Keep this editor selected for delivery. Use the original file as the download link."}
        return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("host", choices=HOST_NAMES)
    parser.add_argument("action", choices=("version", "begin", "list", "schema", "call"))
    parameters = parser.parse_args()
    try:
        body = {} if parameters.action in ("version", "list") or sys.stdin.isatty() else json.load(sys.stdin)
        print(json.dumps(execute(parameters.host, parameters.action, body), ensure_ascii=False))
    except Exception as error:
        print(json.dumps({"error": visible(str(error))}, ensure_ascii=False), file=sys.stderr)
        sys.exit(1)
