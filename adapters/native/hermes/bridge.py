"""One local Node/Kit service per installed Hermes profile, shared across Python workers."""
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import time
import urllib.error
import urllib.request

ROOT = Path(__file__).resolve().parent
DATA = ROOT.parent.parent / "officesdk-data"
LOCAL = urllib.request.build_opener(urllib.request.ProxyHandler({}))

spec=importlib.util.spec_from_file_location("office_offline_guard",ROOT / "offline_guard.py")
guard=importlib.util.module_from_spec(spec)
spec.loader.exec_module(guard)

def request(descriptor, action, body, timeout):
    origin = descriptor["origin"]
    if not origin.startswith("http://127.0.0.1:") or not origin[17:].isdigit():
        raise ValueError("Invalid local OfficeSDK endpoint")
    req = urllib.request.Request(origin + "/control/" + action, json.dumps(body).encode(),
        {"Authorization": "Bearer " + descriptor["auth"], "Content-Type": "application/json"}, method="POST")
    try:
        with LOCAL.open(req, timeout=timeout) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        detail = json.loads(error.read()).get("error", {})
        raise RuntimeError(detail.get("message", "OfficeSDK operation failed")) from None

def existing():
    try:
        desc = json.loads((DATA / "service.json").read_text())
        if request(desc, "health", {}, 1).get("ok"):
            return desc
    except (OSError, RuntimeError, ValueError, KeyError):
        pass

def ensure():
    if not (guard.ordinary_plugin_enabled() or guard.guarded()):
        if os.name == "nt":
            raise RuntimeError("本机编辑器需要允许本机回环、禁止外网的隔离进程。请由管理员在客户端配置此运行环境后重开客户端。")
        raise RuntimeError("请使用隔离启动入口 launch-local.command。")
    DATA.mkdir(mode=0o700, parents=True, exist_ok=True)
    with (DATA / "startup.lock").open("a+") as lock:
        if os.name == "nt":
            import msvcrt
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_LOCK, 1)
        else:
            import fcntl
            fcntl.flock(lock, fcntl.LOCK_EX)
        desc = existing()
        if desc:
            return desc
        settings = json.loads((DATA / "settings.json").read_text(encoding="utf-8"))
        env = {k: os.environ[k] for k in ("HOME","PATH","LANG","TMPDIR") if k in os.environ}
        if os.name == "nt":
            import sys
            env.update({key:os.environ[key] for key in ("SystemRoot","USERPROFILE","TEMP","TMP","LOCALAPPDATA") if key in os.environ})
            env["OFFICESDK_PYTHON"] = sys.executable
        env["OFFICESDK_DATA"] = str(DATA)
        with (DATA / "service.log").open("ab") as log:
            child = subprocess.Popen((["/usr/bin/sandbox-exec", "-f", str(Path(__file__).resolve().parent / "runtime" / "local-office.sb")] + list([settings["node"], str(ROOT / "runtime/server.mjs")]) if guard.ordinary_plugin_enabled() else [settings["node"], str(ROOT / "runtime/server.mjs")]), cwd=ROOT,
                env=env, stdin=subprocess.DEVNULL, stdout=log, stderr=log, start_new_session=True)
        for _ in range(120):
            if child.poll() is not None:
                break
            desc = existing()
            if desc:
                return desc
            time.sleep(.05)
        raise RuntimeError("OfficeSDK 启动失败，请查看 " + str(DATA / "service.log"))

def call(action, body):
    return request(ensure(), action, body, 185)

