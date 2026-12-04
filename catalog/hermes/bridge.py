"""One local Node/Kit service per installed Hermes profile, shared across Python workers."""
import fcntl
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import shutil
import tempfile
import time
import urllib.error
import urllib.request

ROOT = Path(__file__).resolve().parent
DATA = Path(os.environ.get("HERMES_HOME") or Path.home() / ".hermes") / "officesdk-data"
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
        raise RuntimeError("请使用隔离启动入口 launch-local.command。")
    DATA.mkdir(mode=0o700, parents=True, exist_ok=True)
    with (DATA / "startup.lock").open("a+") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        desc = existing()
        if desc:
            return desc
        settings_file = DATA / "settings.json"
        if not settings_file.exists():
            node = shutil.which("node")
            if not node:
                raise RuntimeError("Install Node.js 22.19 or newer, then reopen the OfficeSDK panel.")
            result = subprocess.run([node, str(ROOT / "engine-setup/setup.mjs"), str(DATA)],
                stdout=subprocess.PIPE, timeout=240, check=True, text=True)
            settings = json.loads(result.stdout)
            with tempfile.NamedTemporaryFile(mode="w", dir=DATA, delete=False) as tmp:
                json.dump(settings, tmp)
            os.replace(tmp.name, settings_file)
        settings = json.loads(settings_file.read_text())
        env = {k: os.environ[k] for k in ("HOME","PATH","LANG","TMPDIR") if k in os.environ}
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

