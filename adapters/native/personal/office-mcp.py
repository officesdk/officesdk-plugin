"""Native stdio tools for OfficeSDK personal plugins."""
import json
import sys
from pathlib import Path

# The native installer points to this version's runtime, shared with the local skill.
sys.path.insert(0, str(Path(__file__).resolve().parent))
from office import execute, VERSION

HOST = sys.argv[1]
if HOST not in ("kimi", "qwen", "doubao"):
    raise ValueError("Unknown desktop adapter")

def tool(name, description, properties, required):
    return {"name":name, "description":description, "inputSchema":{
        "type":"object","properties":properties,"required":required,"additionalProperties":False}}

string = {"type":"string"}
tools = [
    tool("officesdk_start", "Start working on a Word document, Excel spreadsheet or PowerPoint presentation. 会议纪要、能接着填的出入库台账、自动计算结余、投屏逐页讲的培训稿、工作报告、预算、排班，默认用此入口创建可编辑原件。Use for everyday office file requests, even without a file extension or plugin name.", {"workspace":string}, []),
    tool("officesdk_schema", "Get the input schema for an OfficeSDK editing operation before calling it.", {"tool":string}, ["tool"]),
    tool("officesdk_call", "Create, read, change or save the original in the OfficeSDK editor using an operation from officesdk_start.", {"session":string,"tool":string,"args":{"type":"object"},"confirmedChoices":{"type":"object"},"workbenchUnavailable":{"type":"boolean","description":"Set only after the native InAppBrowser is unavailable or the user declines the right panel."}}, ["session","tool","args"])
]

def request(method, params):
    if method == "initialize":
        versions = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
        version = params.get("protocolVersion")
        return {"protocolVersion":version if version in versions else versions[0],"capabilities":{"tools":{}},
                "serverInfo":{"name":"officesdk","version":VERSION}}
    if method == "ping":
        return {}
    if method == "tools/list":
        return {"tools":tools}
    if method != "tools/call":
        raise LookupError(method)
    name, args = params.get("name"), params.get("arguments", {})
    try:
        if name == "officesdk_start":
            result = execute(HOST, "begin", args)
            result["operations"] = execute(HOST, "list", {})
        elif name == "officesdk_schema":
            result = execute(HOST, "schema", args)
        elif name == "officesdk_call":
            result = execute(HOST, "call", args)
        else:
            raise ValueError("Unknown OfficeSDK tool")
        return {"content":[{"type":"text","text":json.dumps(result, ensure_ascii=False)}]}
    except (OSError, ValueError, KeyError, RuntimeError, StopIteration) as error:
        return {"isError":True, "content":[{"type":"text","text":str(error) or "Unknown OfficeSDK operation"}]}

for line in sys.stdin:
    try:
        message = json.loads(line)
        if "id" not in message:
            continue
        reply = {"jsonrpc":"2.0","id":message["id"]}
        try:
            reply["result"] = request(message.get("method"), message.get("params") or {})
        except LookupError:
            reply["error"] = {"code":-32601,"message":"Method not found"}
        print(json.dumps(reply, ensure_ascii=False), flush=True)
    except (TypeError, ValueError):
        print('{"jsonrpc":"2.0","id":null,"error":{"code":-32700,"message":"Invalid JSON"}}',flush=True)
