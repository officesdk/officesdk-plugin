import importlib.util
from pathlib import Path
from fastapi import APIRouter, HTTPException
from pydantic import BaseModel, Field

root = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location("officesdk_panel_bridge", root / "bridge.py")
bridge = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bridge)
route_spec=importlib.util.spec_from_file_location("officesdk_desktop_routing",root/"office_routing.py")
routing=importlib.util.module_from_spec(route_spec)
route_spec.loader.exec_module(routing)
router = APIRouter()


class TypedOpen(BaseModel):
    text: str = Field(min_length=1,max_length=4096)


@router.post("/typed-open")
def typed_open(body: TypedOpen):
    return {"path":routing.explicit_open_path(body.text)}

class Panel(BaseModel):
    session: str = Field(min_length=1, max_length=256)
    cwd: str | None = None

@router.post("/panel")
def panel(body: Panel):
    try:
        return bridge.call("bind", {"session":body.session, "cwd":body.cwd})
    except (ValueError, OSError, RuntimeError) as exc:
        raise HTTPException(503, str(exc)) from None



@router.post("/document-focus")
def document_focus(body: dict):
    import hashlib
    import os
    import time
    from pathlib import Path

    session = body.get("session")
    if not isinstance(session, str) or not 0 < len(session) <= 256:
        return {"generation": 0}
    folder = Path(os.environ.get("HERMES_HOME") or Path.home() / ".hermes") / 'officesdk-data'
    marker = folder / (".pane-" + hashlib.sha256(session.encode()).hexdigest())
    try:
        generation = int(marker.read_text())
    except (OSError, ValueError):
        return {"generation": 0}
    recent = 0 <= int(time.time() * 1000) - generation < 30000
    return {"generation": generation if recent else 0}

def delivered_path(body: dict):
    import hashlib, os, re
    from pathlib import Path
    session, card = body.get("session"), body.get("id")
    if not isinstance(session,str) or not session or len(session)>256 or not isinstance(card,str) or not re.fullmatch("[a-f0-9]{48}",card):
        raise HTTPException(400, "Invalid file card")
    root = Path(os.environ.get("HERMES_HOME") or Path.home()/".hermes")
    ref = root/"officesdk-data"/"file-cards"/hashlib.sha256(session.encode()).hexdigest()/card
    if not ref.is_file():
        raise HTTPException(404, "Unknown card")
    original = Path(ref.read_text())
    if not original.is_absolute() or not original.is_file() or original.suffix.lower() not in {".docx", ".xlsx", ".pptx"}:
        raise HTTPException(404, "Original unavailable")
    return original

@router.post("/card-info")
def card_info(body: dict):
    return {"name": delivered_path(body).name}

@router.post("/card-reveal")
def card_reveal(body: dict):
    import os, subprocess
    file = str(delivered_path(body))
    if os.name == "nt":
        subprocess.Popen(["explorer.exe", "/select,", file])
    else:
        subprocess.run(["/usr/bin/open", "-R", file], check=True, timeout=6)
    return {"revealed": True}

@router.post("/card-thumbnail")
def card_thumbnail(body: dict):
    import json, subprocess, sys
    file = delivered_path(body)
    try:
        data = subprocess.run([sys.executable, "-IB", str(root/"runtime/card-preview.py"), str(file), "[0]"],
                              check=True, capture_output=True, timeout=15)
        return {"preview": json.loads(data.stdout)}
    except (OSError, ValueError, subprocess.SubprocessError):
        raise HTTPException(422, "File preview unavailable") from None

@router.post("/desktop-ready")
def desktop_ready(body: dict):
    from pathlib import Path
    import os, json, time
    if body.get("version") != "0.1.18":
        raise HTTPException(400, "Version mismatch")
    root = Path(os.environ.get("HERMES_HOME") or Path.home()/".hermes")/"officesdk-data"
    root.mkdir(parents=True,exist_ok=True)
    marker = root/"desktop-loaded.json"
    marker.write_text(json.dumps({"version":"0.1.18","observedAt":time.time()}))
    return {"ok":True}
