"""Deliver verified Office originals in the final Hermes Desktop message."""
import hashlib
import json
from pathlib import Path
import re
import sqlite3
from threading import Lock
from hermes_constants import get_hermes_home

_lock = Lock()
_turns = {}
_directive = re.compile(r'::officesdk-file\{id="([a-f0-9]{48})"\}')
_warning = re.compile(r"失败|无法|未保存|缺少|跳过|不能|待确认|\b(?:failed|missing|unable|could not|unsaved)\b", re.I)
_families = {"document", "spreadsheet", "presentation"}


def _reader():
    return sqlite3.connect((get_hermes_home() / "state.db").resolve().as_uri() + "?mode=ro", uri=True, timeout=0.5)


def current_desktop_request(session):
    try:
        with _reader() as db:
            row=db.execute("""SELECT m.content FROM messages m JOIN sessions s ON s.id=m.session_id
                WHERE s.id=? AND s.source='desktop' AND m.role='user' AND m.active=1
                ORDER BY m.id DESC LIMIT 1""",(session,)).fetchone()
        return row[0] if row else None
    except (OSError,sqlite3.Error):
        return None


def _verified(session, directive):
    match = _directive.fullmatch(directive or "")
    if not match:
        return False
    bucket = hashlib.sha256(session.encode()).hexdigest()
    key = match.group(1)
    record = get_hermes_home() / "officesdk-data" / "file-cards" / bucket / key
    try:
        if record.is_symlink() or record.stat().st_size > 8192:
            return False
        target = record.read_text()
        file = Path(target)
        return (file.suffix.lower() in {".docx", ".xlsx", ".pptx"} and file.is_file()
                and hashlib.sha256((session+"\0"+target).encode()).hexdigest()[:48] == key)
    except (OSError, ValueError, UnicodeError):
        return False


def _record(files, tool, result, path=""):
    family, _, action = (tool or "").partition("_")
    if family == "document" and action in {"finish_meeting_table","finish_project_table","finish_proposal_table"}:
        action = "save"
    if tool == 'office_open' and isinstance(result, dict) and result.get('opened'):
        path = str(result.get('path') or path)
        directive = (result.get('officeFileCard') or {}).get('directive','')
        if path and _directive.fullmatch(directive):
            files[path] = directive
        return
    if family not in _families or not isinstance(result, dict) or action not in {"create","edit","save"}:
        return
    # Current tool output and a reloaded tool row can differ in whether the path is absolute.
    path = str(result.get("path") or path)
    directive = (result.get("officeFileCard") or {}).get("directive", "")
    if result.get("error"):
        return
    delivered = (action == "create" and result.get("onDiskVerified")) or (
        action == "save" and (result.get("saved") or result.get("unchanged")))
    if delivered and _directive.fullmatch(directive) and path:
        files[path] = directive
    elif action == "edit" and result.get("applied") and not result.get("pendingReview"):
        if path:
            files[path] = None
        else:
            for key in files:
                files[key] = None


def begin(session_id="", turn_id="", platform="", **kwargs):
    if not session_id or not turn_id:
        return
    watermark = None
    try:
        with _reader() as db:
            row = db.execute("SELECT source FROM sessions WHERE id=?", (session_id,)).fetchone()
            if platform != "desktop" and row != ("desktop",):
                return
            watermark = db.execute("SELECT max(id) FROM messages WHERE session_id=?", (session_id,)).fetchone()[0] or 0
    except (OSError, sqlite3.Error):
        if platform != "desktop":
            return
    with _lock:
        key = (get_hermes_home(), session_id)
        current = _turns.get(key)
        if not current or current[0] != turn_id:
            _turns[key] = (turn_id, watermark, {})
        if len(_turns) > 256:
            _turns.pop(next(iter(_turns)))
    return True


def observe(session, tool, result, path=""):
    with _lock:
        entry = _turns.get((get_hermes_home(), session))
        if entry:
            _record(entry[2], tool, result, path)


def _from_current_turn(session, watermark):
    # Desktop can execute tools in a different process from the final response hook.
    # Only replay actual Office tool results after this user message, never paths from assistant prose.
    files = {}
    with _reader() as db:
        if db.execute("SELECT source FROM sessions WHERE id=?", (session,)).fetchone() != ("desktop",):
            return {}
        user = db.execute("SELECT max(id) FROM messages WHERE session_id=? AND active=1 AND role='user'", (session,)).fetchone()[0]
        if user is None:
            return {}
        start = max(user, watermark or 0)
        last = db.execute("""SELECT role, tool_calls FROM messages WHERE session_id=? AND active=1 AND id>? ORDER BY id DESC LIMIT 1""", (session,start)).fetchone()
        if watermark is None and last and last[0] == "assistant" and not last[1]:
            return {}
        rows = db.execute("""SELECT tool_name, json_extract(content,'$.path'), json_extract(content,'$.officeFileCard.directive'),
            json_extract(content,'$.onDiskVerified'),json_extract(content,'$.saved'),json_extract(content,'$.unchanged'),
            json_extract(content,'$.applied'),json_extract(content,'$.pendingReview'),json_extract(content,'$.error'),json_extract(content,'$.opened')
            FROM messages WHERE session_id=? AND id>? AND active=1 AND role='tool'
            AND tool_name IN ('office_open','document_create','document_save','document_edit','document_finish_meeting_table','document_finish_project_table','document_finish_proposal_table','spreadsheet_create','spreadsheet_save','spreadsheet_edit','presentation_save','presentation_edit')
            AND json_valid(content) ORDER BY id""", (session,start))
        for name,path,directive,verified,saved,unchanged,applied,pending,error,opened in rows:
            _record(files,name,{"path":path,"opened":opened,"officeFileCard":{"directive":directive or ""},"onDiskVerified":verified,"saved":saved,
                                "unchanged":unchanged,"applied":applied,"pendingReview":pending,"error":error})
    return files


def finish(response_text="", session_id="", turn_id="", platform="", **kwargs):
    if not session_id or not turn_id or not isinstance(response_text,str):
        return
    with _lock:
        key = (get_hermes_home(), session_id)
        entry = _turns.get(key)
        if entry and entry[0] != turn_id:
            return
        if entry:
            _turns.pop(key)
    files = dict(entry[2]) if entry else {}
    try:
        recorded = _from_current_turn(session_id, entry[1] if entry else None)
    except (OSError, sqlite3.Error):
        recorded = {}
    # Live tool observations include a final save even when its DB row is still being flushed.
    if not files:
        files = recorded
    cards = list(dict.fromkeys(v for v in files.values() if v and _verified(session_id,v)))
    if not cards:
        return
    # The transcript directive API supplies a session, but no message id.
    # Keep a delivery distinct even when a later reply edits the same file.
    delivery = hashlib.sha256(str(turn_id).encode()).hexdigest()[:32]
    multiple = ' multiple="true"' if len(cards) > 1 else ''
    cards = [card[:-1] + f' delivery="{delivery}"{multiple}' + "}" for card in cards]
    body = re.sub(r'::officesdk-file\{id="[a-f0-9]{48}"(?: delivery="[a-f0-9]{32}")?(?: multiple="true")?\}', "", response_text).strip()
    return "\n\n".join([body, *cards] if body else cards)
