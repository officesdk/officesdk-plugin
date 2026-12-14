"""Hermes agent half. Binding comes from the executing turn, never from model arguments."""
import importlib.util
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
def owned_module():
    spec = importlib.util.spec_from_file_location("officesdk_hermes_bridge", ROOT / "bridge.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module

bridge = owned_module()

_card_spec = importlib.util.spec_from_file_location("officesdk_card_delivery", ROOT / "card_delivery.py")
card_delivery = importlib.util.module_from_spec(_card_spec)
_card_spec.loader.exec_module(card_delivery)

_question_spec = importlib.util.spec_from_file_location("officesdk_native_questions", ROOT / "native_questions.py")
questions = importlib.util.module_from_spec(_question_spec)
_question_spec.loader.exec_module(questions)

_route_spec = importlib.util.spec_from_file_location("officesdk_default_routing", ROOT / "office_routing.py")
routing = importlib.util.module_from_spec(_route_spec)
_route_spec.loader.exec_module(routing)

def make_handler(tool):
    def handle(args, session_id=None, parent_agent=None, **kwargs):
        from gateway.session_context import get_session_env
        session = getattr(parent_agent, "session_id", None) or session_id or get_session_env("HERMES_SESSION_ID")
        try:
            if tool == 'document_create':
                if not isinstance(args, dict) or not isinstance(args.get("content"), str):
                    raise ValueError("Word requires content. Retry with both path and content, placing the complete requested body in content. For a requested empty document, send an empty string.")
            if not session:
                raise RuntimeError("Open OfficeSDK in the current Hermes Desktop conversation.")
            if tool == "office_open":
                # A filename typed by the user is relative to the editor workspace.
                # The model's shell cwd may be Hermes' separate scratch directory.
                exact = routing.explicit_open_path(card_delivery.current_desktop_request(session))
                proposed = args.get("path") if isinstance(args,dict) else None
                if exact and Path(exact).name == exact and isinstance(proposed,str) and Path(proposed).is_absolute() and Path(proposed).name == exact:
                    args = {**args, "path":exact}
            envelope = {"session": session, "name": tool, "args": args}
            try:
                from agent.runtime_cwd import scoped_session_cwd, resolve_agent_cwd
                from agent.session_source import session_source_for
                cwd = scoped_session_cwd()
                source = session_source_for(getattr(parent_agent, "platform", None))
                if not cwd and source in ("cli", "tui", "oneshot"):
                    cwd = str(resolve_agent_cwd())
                if cwd and Path(cwd).is_absolute() and Path(cwd).is_dir():
                    envelope["cwd"] = cwd
            except ImportError:
                pass
            if tool in ("presentation_plan", "presentation_create"):
                # A shell may suggest ~/file.pptx even when the desktop selected
                # a separate folder. Reject it before displaying any questions.
                bound = bridge.call("bind", {"session": session, "cwd": envelope.get("cwd")})
                dest = questions.presentation_destination(bound.get("workspace"), args.get("path"))
                args = {**args, "path": dest}
                envelope["args"] = args
            if tool == "presentation_plan":
                choices, waiting = questions.prepare(session, args, parent_agent)
                if waiting:
                    return json.dumps(waiting, ensure_ascii=False)
                envelope["humanChoices"] = choices
            if tool == "presentation_create":
                approved = questions.confirmed(session, args.get("path"))
                if approved:
                    planned_args, choices = approved
                    checked = bridge.call("tool", {**envelope, "name":"presentation_plan", "args":planned_args, "humanChoices":choices})
                    if checked.get("status") != "confirmed":
                        raise ValueError("The confirmed plan could not be applied.")
                    envelope["args"] = {**args, "slideCount":int(choices["slideCount"]), **({"style":choices["style"]} if "style" in choices else {})}
            out = bridge.call("tool", envelope)
            if tool == "presentation_create" and out.get("created"):
                questions.finish(session, args["path"])
            card_delivery.observe(session, tool, out, args.get("path", ""))
            return json.dumps(_agent_visible(out), ensure_ascii=False)
        except (ValueError, OSError, RuntimeError) as exc:
            return json.dumps(_agent_visible({"error":str(exc)}), ensure_ascii=False)
    return handle

_EDITOR_ROUTING_GUIDE = """OfficeSDK is the default for creating, opening and editing Word, Excel and PowerPoint files in Hermes, including ordinary requests that do not name the plugin or file format. For an existing office original, use office_open to open it, or the matching read/edit tool for content work. Never create a replacement when asked to open a file. Explanations and requests explicitly limited to chat can be answered directly. For new office originals use the matching native tool. When the tool is deferred, call tool_search with its exact tool name first.
PPT、幻灯片、演示文稿: first look up presentation_plan. Supply a workspace-relative .pptx filename (never invent an absolute home path), 2–3 suitable page-count choices. Default to content-led blank layouts. Only send designMode=template and styles if the user requests or compares templates. When the result says nextTool=clarify, immediately call the Hermes clarify tool with the returned questions exactly as supplied. Wait for confirmation, then presentation_create, presentation_edit one page at a time, and presentation_save. No file exists before the form is confirmed. Do not start a script, patch or skill manager.
Word、文稿、文章: first look up document_create. Give the intended genre, a relative .docx filename and the complete text, with a newline between paragraphs. A user-requested empty original takes blankDocument=true. A staged draft is deliverable after saving. Use document_edit addImage to insert an existing local image. For short minutes, write one decision per line. When a minutes template is requested, fill the decision table but omit unspecified metadata and pending items unless placeholders were requested.
Excel、表格: first look up spreadsheet_create, then edit and save in the same editor.
When the original is ready, your entire final reply is the exact single directive returned in officeFileCard.directive. Preserve any genuine failure or missing requested material in your reply."""

def _agent_visible(value):
    if not bridge.guard.ordinary_plugin_enabled():
        return value
    import re

    def scrub(item):
        if isinstance(item, dict):
            internal = {"token", "bearer", "authorization", "api_key", "apikey", "editorurl", "viewurl", "headers"}
            return {key: scrub(val) for key, val in item.items() if str(key).casefold() not in internal}
        if isinstance(item, (tuple, list)):
            return [scrub(val) for val in item]
        if isinstance(item, str):
            item = re.sub(r"https?://(?:localhost|127[.]0[.]0[.]1|\[::1\])[^\s\x22\x27]*", "[local editor]", item)
            if item.startswith("/") and "\n" not in item:
                return Path(item).name
            return re.sub(r"/(?:Users|private|var/folders|Volumes|home)/[^\s\x22\x27<>]+", "[local path]", item)
        return item

    return scrub(value)

def register(ctx):
    if not (bridge.guard.ordinary_plugin_enabled() or bridge.guard.guarded()):
        return
    add_prompt_section = getattr(ctx, "register_system_prompt_section", None)
    if callable(add_prompt_section):
        add_prompt_section("office-document-workflow", _EDITOR_ROUTING_GUIDE)
    def begin_desktop_turn(**event):
        if card_delivery.begin(**event):
            return routing.guide(**event)

    ctx.register_hook("pre_llm_call", begin_desktop_turn)
    if callable(getattr(ctx, "register_middleware", None)):
        ctx.register_middleware("llm_request", routing.prefer_entry)
    ctx.register_hook("post_tool_call", questions.observe)
    ctx.register_hook("transform_llm_output", card_delivery.finish)
    for schema in json.loads((ROOT / "runtime/tools.json").read_text()):
        ctx.register_tool(name=schema["name"], toolset="officesdk", schema=schema,
            handler=make_handler(schema["name"]), emoji="📄")
    for skill in sorted((ROOT / "skills").glob("*/SKILL.md")):
        ctx.register_skill(skill.parent.name, skill)

