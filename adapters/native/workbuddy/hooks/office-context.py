"""One delivery group per user turn; never store the prompt or chat contents."""
import json
from pathlib import Path
from uuid import uuid4

output = json.loads(Path(__file__).with_suffix('.json').read_text())
output['hookSpecificOutput']['additionalContext'] += (
    ' 本轮 OfficeSDK 文件交付编号为 ' + str(uuid4()) +
    '。仅调用 office_file_card 时传入这个 replyId 和实际文件数 replyFileCount。第一张卡用 summary 携带交付说明。最后一张卡成功后结束本轮，卡下不重复发送文字。'
)
print(json.dumps(output, ensure_ascii=False))
