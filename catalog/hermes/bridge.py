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
from hermes_constants import get_hermes_home

ROOT = Path(__file__).resolve().parent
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

def data_dir():
    return get_hermes_home() / "officesdk-data"


def existing(data):
    try:
        desc = json.loads((data / "service.json").read_text())
        health = request(desc, "health", {}, 1)
    except (OSError, RuntimeError, ValueError, KeyError):
        return None
    if health.get("ok"):
        if not health.get("catalogUpdatesOnly"):
            raise RuntimeError("Save your documents and close the OfficeSDK panels. Reopen after the previous editor service exits.")
        return desc

def ensure():
    if not (guard.ordinary_plugin_enabled() or guard.guarded()):
        raise RuntimeError("请使用隔离启动入口 launch-local.command。")
    data = data_dir()
    data.mkdir(mode=0o700, parents=True, exist_ok=True)
    with (data / "startup.lock").open("a+") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        desc = existing(data)
        if desc:
            return desc
        env = {key: os.environ[key] for key in ("HOME", "PATH", "LANG", "TMPDIR") if key in os.environ}
        settings_file = data / "settings.json"
        if not settings_file.exists():
            node = shutil.which("node")
            if not node:
                raise RuntimeError("Install Node.js 22.19 or newer, then reopen the OfficeSDK panel.")
            result = subprocess.run([node, str(ROOT / "engine-setup/setup.mjs"), str(data)],
                env=env, stdout=subprocess.PIPE, timeout=240, check=True, text=True)
            settings = json.loads(result.stdout)
            with tempfile.NamedTemporaryFile(mode="w", dir=data, delete=False) as tmp:
                json.dump(settings, tmp)
            os.replace(tmp.name, settings_file)
        settings = json.loads(settings_file.read_text())
        env = {**env, "OFFICESDK_DATA": str(data)}
        with (data / "service.log").open("ab") as log:
            child = subprocess.Popen((["/usr/bin/sandbox-exec", "-f", str(Path(__file__).resolve().parent / "runtime" / "local-office.sb")] + list([settings["node"], str(ROOT / "runtime/server.mjs")]) if guard.ordinary_plugin_enabled() else [settings["node"], str(ROOT / "runtime/server.mjs")]), cwd=ROOT,
                env=env, stdin=subprocess.DEVNULL, stdout=log, stderr=log, start_new_session=True)
        for _ in range(120):
            if child.poll() is not None:
                break
            desc = existing(data)
            if desc:
                return desc
            time.sleep(.05)
        raise RuntimeError("OfficeSDK 启动失败，请查看 " + str(data / "service.log"))

def call(action, body):
    return request(ensure(), action, body, 185)
