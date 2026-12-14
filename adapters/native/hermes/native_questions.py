"""Bind a confirmed slide plan to the actual Hermes clarify result in this chat."""
import copy
import json
import re
import threading
from pathlib import Path


def presentation_destination(workspace, value):
    """Validate before asking, then bind both calls to one canonical path."""
    if not isinstance(value, str) or not value.strip() or not workspace:
        raise ValueError("Provide a .pptx filename in the selected workspace.")
    root = Path(workspace).resolve(strict=True)
    requested = Path(value)
    if requested.suffix.lower() != ".pptx":
        raise ValueError("Use a .pptx filename in the selected workspace.")
    target = root / requested
    parent = target.parent.resolve(strict=True)
    if (parent != root and root not in parent.parents) or not parent.is_dir() or target.is_symlink():
        raise ValueError("请选择工作区内的新文件。请先改用相对文件名，再确认页数。")
    return str(parent / target.name)


_lock = threading.RLock()
_pending = {}

def form(args):
    english = args.get("language") == "en"
    names = {"default": "Blue Brand" if english else "品牌蓝", "slide-002": "Team report" if english else "团队汇报", "slide-008": "Training" if english else "培训演示", "slide-000": "Blank" if english else "空白演示"}
    pages = {str(item["slideCount"]): int(item["slideCount"]) for item in args.get("pages", []) if 1 <= int(item["slideCount"]) <= 100}
    styles = {names[item["style"]]: item["style"] for item in args.get("styles", []) if item.get("style") in names}
    templates = args.get("designMode") == "template"
    if not args.get("path") or not pages or (templates and not styles):
        raise ValueError("Provide the destination, suggested page counts and installed styles.")
    if not templates:
        return [{"question": "How many slides?" if english else "这份 PPT 做多少页？", "choices": list(pages)}], pages, {}
    return [{"question": "How many slides?" if english else "这份 PPT 做多少页？", "choices": list(pages)}, {"question": "Which style?" if english else "用哪种模板风格？", "choices": list(styles)}], pages, styles

def selected(entry, result):
    if isinstance(result, str):
        result = json.loads(result)
    if not isinstance(result, dict) or result.get("outcome") != "submitted":
        return None
    rows = result.get("responses", [])
    if not isinstance(rows, list) or not rows or len(rows) != len(entry["questions"]):
        return None
    for row, question in zip(rows, entry["questions"]):
        if not isinstance(row, dict) or row.get("status") != "answered" or row.get("question") != question["question"] or row.get("choices_offered") != question["choices"]:
            return None
    answer = str(rows[0].get("user_response", "")).strip()
    count = entry["pages"].get(answer)
    if count is None:
        custom = re.fullmatch(r"([1-9][0-9]?|100)(?:\s*(?:页|slides?))?", answer, re.I)
        if not custom:
            return None
        count = int(custom.group(1))
    if not entry["styles"]:
        return {"slideCount": str(count)}
    if len(rows) != 2:
        return None
    style = entry["styles"].get(str(rows[1].get("user_response", "")))
    if style:
        return {"slideCount": str(count), "style": style}

def prepare(session, args, agent):
    questions, pages, styles = form(args)
    with _lock:
        item = _pending.get(session)
        if item is None or item["args"] != args:
            item = {"args": copy.deepcopy(args), "questions": questions, "pages": pages, "styles": styles}
            _pending[session] = item
        if item.get("choices"):
            return item["choices"], None
    callback = getattr(agent, "clarify_callback", None)
    if callable(callback):
        from tools.clarify_tool import clarify_tool
        choices = selected(item, clarify_tool(questions, callback))
        if not choices:
            raise ValueError("The user did not confirm the plan.")
        with _lock:
            # The callback may return after this chat has moved to a different plan.
            if _pending.get(session) is not item:
                raise ValueError("This presentation plan is no longer active.")
            item["choices"] = dict(choices)
        return choices, None
    return None, {"status":"awaiting_user","nextTool":"clarify","arguments":{"questions":questions},"next":"Call the Hermes clarify tool now, with exactly these questions and choices. After the plan is confirmed, create the original at the planned path."}

def observe(tool_name=None, args=None, result=None, session_id=None, **kwargs):
    if tool_name != "clarify" or not session_id:
        return
    with _lock:
        entry = _pending.get(session_id)
        if not entry or not isinstance(args, dict) or args.get("questions") != entry["questions"]:
            return
        try:
            choices = selected(entry, result)
        except (TypeError, ValueError, KeyError):
            choices = None
        if choices:
            entry["choices"] = choices
        else:
            _pending.pop(session_id, None)

def confirmed(session, path):
    with _lock:
        item = _pending.get(session)
        if item and item["args"]["path"] == path and item.get("choices"):
            return copy.deepcopy(item["args"]), dict(item["choices"])
    return None

def finish(session, path):
    with _lock:
        item = _pending.get(session)
        if item and item["args"]["path"] == path:
            _pending.pop(session, None)
