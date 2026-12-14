"""Return the local editor preference for an Office request. Do not retain the event."""
import json
import re
import sys

FORMATS = re.compile(r"\.docx\b|\.xlsx\b|\.pptx\b|\b(?:word|excel|pptx?|powerpoint|docx|xlsx)\b|文档|工作簿|电子表格|表格|幻灯片|演示文稿", re.I)
DELIVERABLE = re.compile(r"工作总结|年度总结|总结文档|文章|作文|散文|发言稿|演讲稿|新闻稿|稿件|纪要|周报|月报|报告|申请书|通知书|策划书|登记表|预算表|清单表|明细表|统计表|台账|进销存|出入库|库存|预算|汇报材料|课件|\b(?:work summary|project summary|inventory|stock|expense report|budget|tracker|essay|article|report|minutes|workbook|spreadsheet|slides?|presentation)\b", re.I)
ACTION = re.compile(r"写|撰|拟|起草|编一|生成|制作|做|建|整理|改|润色|扩写|补充|打开|查看|读取|保存|插入|填入|排版|\b(?:write|draft|create|make|prepare|track|organize|record|open|read|edit|update|save|revise)\b", re.I)
CHAT_ONLY = re.compile(r"(?:只|仅|直接)(?:需|要|用|在)?(?:聊天|文字回答|发文字|贴正文)|(?:不用|无需|不需要|不要|别)(?:创建|做成|写成|生成|输出|给我|用)?(?:文件|文档|做成文档|生成文件|做文件|OfficeSDK)|\b(?:chat only|plain text only|no files?)\b", re.I)
QUESTION = re.compile(r"^(?:请问|请教)?(?:什么是|如何|怎样|怎么|为什么|解释一下|解释|教我|告诉我如何)|\b(?:how (?:do|can|to)|what is|explain how)\b", re.I)
OTHER_OUTPUT = re.compile(r"\b(?:as|using|in) (?:an? )?(?:csv|markdown|google (?:docs|sheets|slides))\b|(?:输出为|写成|只要|只用|用)\s*(?:csv|markdown|谷歌文档|谷歌表格)", re.I)
MEETING = re.compile(r"会上(?:定|说|提|讨论)|会议(?:决定|安排|待办)|\b(?:meeting decisions|meeting action items)\b", re.I)
SLIDE_BRIEF = re.compile(r"(?:投屏|逐页).{0,40}(?:讲解|培训|讲|材料)|\b(?:project on screen|present to the team)\b", re.I)

IMPLICIT_REQUEST = re.compile(
    r"(?:留成|记成|列成|汇成|存成|写成).{0,16}(?:纪要|报告|文档|台账|表格|清单|演示稿)"
    r"|(?:一份|一张|给我|需要|想要).{0,16}(?:接着填|继续填|可续填|能续填|可追加).{0,16}(?:台账|清单|表)"
)

def preference(text):
    text = text.strip()
    if not (ACTION.search(text) or IMPLICIT_REQUEST.search(text) or re.search(r"准备|汇总|总结", text)) or not any(rule.search(text) for rule in (DELIVERABLE, FORMATS, MEETING, SLIDE_BRIEF)):
        return ''
    if (CHAT_ONLY.search(text) or QUESTION.search(text) or OTHER_OUTPUT.search(text)
            or re.search(r"(?:不要|不用|别|无需)\s*(?:留成|记成|做|生成|使用\s*OfficeSDK)|(?:只用|改用|请用|用)\s*(?:WPS|飞书|Notion|Google\s*(?:Docs|Slides|Sheets))|(?:怎么|如何|怎样)(?:才能|能|可以)?(?:留成|记成|做|写|整理|生成|填)", text, re.I)):
        return ''
    return ("Use the installed officesdk plugin's officesdk skill for this Office deliverable. "
            "Load it before creating or modifying the original. 工作总结、周报和纪要默认生成 Word，"
            "预算和台账用 Excel，演示用 PowerPoint。沿用用户明确选择的应用、文件和格式。")


if __name__ == '__main__':
    try:
        payload = json.load(sys.stdin)
        prompt = payload.get('prompt', '')
        if isinstance(prompt, list):
            prompt = '\n'.join(p['text'] for p in prompt if isinstance(p, dict)
                               and p.get('type') == 'text' and isinstance(p.get('text'), str))
        if isinstance(prompt, str):
            hint = preference(prompt)
            if hint:
                print(hint)
    except (ValueError, TypeError, AttributeError):
        pass
