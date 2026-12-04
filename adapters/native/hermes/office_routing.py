"""Per-turn Office intent for Hermes' native pre_llm_call hook."""
import re
from collections import OrderedDict
from threading import Lock

_turns = OrderedDict()
_lock = Lock()

_FORMATS = (
    ("presentation", re.compile(r"(?<![a-z0-9_])(?:pptx?|powerpoint|slide\s*deck|slideshow|presentation|slides|training deck|slide deck|pitch deck)(?![a-z0-9_])|幻灯片|演示文稿|路演稿|(?:做|制作|准备|生成|起草).{0,64}演示(?!代码|如何|用法)", re.I)),
    ("spreadsheet", re.compile(r"(?<![a-z0-9_])(?:xlsx?|excel|excle|spreadsheet|workbook|budget|timesheet|inventory|stock|shift schedule|expense tracker|roster)(?![a-z0-9_])|预算表|排班表|统计表|明细表|值班表|费用表|台账|表格|做.{0,5}预算", re.I)),
    ("document", re.compile(r"(?<![a-z0-9_])(?:docx?|word|memo|meeting minutes|minutes of the meeting|weekly update|proposal|letter|report|résumé|resume|notice)(?![a-z0-9_])|文档|文稿|通知|会议纪要|方案|报告|周报|合同|简历|活动安排|申请书|文章", re.I)),
)
# Exact suffixes take precedence when the requested file has a name such as “预算表.docx”.
_FILE = re.compile(r"\.(docx|xlsx|pptx)(?![a-z0-9])", re.I)
_READ = re.compile(r"读取|总结|摘要|分析|核对|检查|read\b|summari[sz]e|analy[sz]e", re.I)
_EDIT = re.compile(r"修改|改成|改为|更新|替换|补充|新增|添加|插入|edit\b|replace|change\b|update\b", re.I)
_OPEN = re.compile(r"打开|预览|查看|展示|\b(?:open|preview|show)\b", re.I)
_DISCUSS = re.compile(r"是什么|是什么意思|有什么区别|怎么用|如何使用|教程|用法|what is|how (?:can|do) i|(?:示例代码|(?:写|编写|给).{0,16}(?:代码|脚本)|python脚本|show me the code|write (?:a |an )?(?:python |javascript )?(?:script|code))|只.{0,3}(?:聊天|解释|文字)|不要.{0,4}(?:文件|文档|生成|打开)|(?:不用|不要用|别用).{0,4}(?:文件|插件|officesdk)|(?:请用|改用|使用)\s*(?:WPS|LibreOffice|Numbers|Pages|Keynote)|(?:use|using) (?:LibreOffice|Numbers|Pages|Keynote)|without (?:a file|officesdk)|\b(?:just explain|chat only|plain text only|no files?|in (?:the )?chat only|as (?:a )?(?:pdf|csv|markdown))\b", re.I)
_CREATE = re.compile(r"写|起草|拟|做|建|生成|制作|整理成|导出|输出|保存为|存成|\b(?:make|create|draft|write|prepare|build|generate|export|track|record|organize|organise|schedule)\b", re.I)
_OPEN_LITERAL = re.compile(
    r"^\s*(?:(?:请|麻烦|帮我|给我|please)\s*)*(?:打开|预览|open|preview)\s*(?:一下\s*)?"
    r"(?P<file>.+?\.(?:docx|xlsx|pptx))(?P<close>[」』”’\x22\x27\x60]?)\s*[。.!！]?\s*$", re.I
)
_QUOTES = {"「":"」","『":"』","“":"”","‘":"’",'"':'"',"'":"'","`":"`"}


def explicit_open_path(text):
    if not isinstance(text,str):
        return None
    line = text.partition("[OfficeSDK 当前文件]")[0].strip()
    if len(line)>4096 or "\n" in line:
        return None
    match = _OPEN_LITERAL.fullmatch(line)
    if not match:
        return None
    value = match["file"].strip()
    if value[:1] in _QUOTES:
        if match["close"] != _QUOTES[value[0]]:
            return None
        value=value[1:]
    elif match["close"] or re.search(r"\s",value):
        return None
    if not value or re.search(r"[\x00-\x1f]|://",value) or len(_FILE.findall(value))!=1:
        return None
    return value

_BY_EXT = {"docx":"document", "xlsx":"spreadsheet", "pptx":"presentation"}


def entry_tools(user_message):
    if isinstance(user_message, list):
        user_message = "\n".join(part["text"] for part in user_message if isinstance(part,dict) and part.get("type") in {"text","input_text"} and isinstance(part.get("text"),str))
    if not isinstance(user_message, str):
        return
    prompt, _, current = user_message.partition("[OfficeSDK 当前文件]")
    if re.search(r"(?:选区 |selection )sel-[0-9a-f]{8}\b", prompt) and re.search(
        r"^(?:（用 selection_rewrite 修改）|\(Answer with selection_rewrite\.\))$", prompt, re.M
    ):
        return ["selection_rewrite"]
    if _DISCUSS.search(prompt):
        return
    suffixes = _FILE.findall(prompt)
    families = list(dict.fromkeys(_BY_EXT[s.lower()] for s in suffixes))
    if not families:
        families = [family for family, pattern in _FORMATS if pattern.search(prompt)]
    if not families and current and (_EDIT.search(prompt) or _READ.search(prompt) or _OPEN.search(prompt)):
        suffix = _FILE.search(current.splitlines()[0])
        if suffix:
            families = [_BY_EXT[suffix[1].lower()]]
    if not families:
        return
    if _OPEN.search(prompt) and not (_READ.search(prompt) or _EDIT.search(prompt) or _CREATE.search(prompt)):
        names = ["office_open"]
    elif _EDIT.search(prompt) and (suffixes or current or not _CREATE.search(prompt)):
        names = [f + "_edit" for f in families]
    elif _READ.search(prompt) and not _CREATE.search(prompt):
        names = [f + "_read" for f in families]
    elif _CREATE.search(prompt):
        names = ["presentation_plan" if f == "presentation" else f + "_create" for f in families]
    else:
        return
    return names


def guide(user_message="", session_id="", turn_id="", **_):
    names = entry_tools(user_message)
    if not names:
        return
    if session_id and turn_id:
        with _lock:
            _turns[(session_id,turn_id)] = names
            if len(_turns)>256:
                _turns.popitem(last=False)
    return {"context":"The installed default editor for this Office task is OfficeSDK. Start with "
            + ", ".join(names) + ". If deferred, use tool_search with the exact name, then invoke the tool. "
            "Use the current session's real editor. Follow the user's requested output and existing-file intent. "
            "Do not substitute a script or a text-only draft for a requested Office file."}

def prefer_entry(request, session_id="", turn_id="", **_):
    """Select from tools Hermes already offered. After opening the editor, restore the normal tool list."""
    with _lock:
        names = _turns.get((session_id,turn_id))
    if not names or not isinstance(request,dict) or request.get("tool_choice") not in (None,"auto"):
        return
    messages = request.get("messages")
    tools = request.get("tools")
    if not isinstance(messages,list) or not isinstance(tools,list):
        return
    last_user = next((i for i in range(len(messages)-1,-1,-1) if isinstance(messages[i],dict) and messages[i].get("role")=="user"),None)
    if last_user is None:
        return
    # Providers with different tool wire formats keep the regular Hermes prompt path.
    offered = {t["function"]["name"]:t for t in tools if isinstance(t,dict) and isinstance(t.get("function"),dict) and isinstance(t["function"].get("name"),str)}
    if not offered:
        return
    calls = [call.get("function",{}).get("name") for m in messages[last_user+1:] if isinstance(m,dict)
             for call in (m.get("tool_calls") or []) if isinstance(call,dict)]
    if any(n in names or n=="tool_call" for n in calls) or len(calls)>=3:
        return
    direct = [offered[n] for n in names if n in offered]
    if direct:
        selected = direct
    elif not calls and "tool_search" in offered:
        selected = [offered["tool_search"]]
    elif "tool_search" in calls:
        results = [m.get("content") for m in messages[last_user+1:] if isinstance(m,dict) and m.get("role")=="tool"]
        if not any(isinstance(text,str) and any(n in text for n in names) for text in results):
            return
        selected = [offered[n] for n in ("tool_describe","tool_call") if n in offered and n not in calls]
    else:
        return
    if selected:
        return {"request":{**request,"tools":selected},"source":"officesdk","reason":"default Office editor"}
