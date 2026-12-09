"""Bind a confirmed slide plan to the actual Hermes clarify result in this chat."""
import copy
import json
import threading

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
    if len(rows) != len(entry["questions"]):
        return None
    for row, question in zip(rows, entry["questions"]):
        if row.get("status") != "answered" or row.get("question") != question["question"] or row.get("choices_offered") != question["choices"]:
            return None
    count = entry["pages"].get(str(rows[0]["user_response"]))
    if count and not entry["styles"]:
        return {"slideCount": str(count)}
    style = entry["styles"].get(str(rows[1]["user_response"]))
    if count and style:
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
