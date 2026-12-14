'use strict';

// Local, advisory routing only. Never echo user text or emit a tool call.
const read = require('node:fs').readFileSync;
function route(event) {
  if (event?.hook_event_name !== 'UserPromptSubmit' || typeof event.prompt !== 'string') return;
  const s = event.prompt.trim();
  if (!s || s.length > 4096) return;
  if (/只(?:要|需|在|给|写|输出|回复)|纯文本|不(?:用|要|需|生成|建稿)|别(?:用|生成|创建)|无需|禁止|暂不|先不|改用|指定用|如何|怎么|为什么|能否|插件|调试|修复|代码|脚本|测试|示例|教程|markdown|pdf|html|python|google (?:docs|sheets|slides)|飞书|腾讯文档|石墨文档|wps|canva|keynote|numbers|pages|(?:don't|do not|no|only|just|without|instead|how to|debug|plugin|test|example|code|script|text only)\b/i.test(s)) return;
  if (!/(整理|生成|新建|准备|做|制作|留成|写|建一|拟一|出一|汇总|制成|列一|\b(?:create|build|make|prepare|write|draft|generate|turn)\b)/i.test(s)) return;
  const targets = [
    [/会议纪要|两行纪要|会上定的事|会议决定|meeting minutes|minutes of (?:the )?meeting/i, 'word-meeting-minutes'],
    [/物料台[账帐]|库存台[账帐]|入库.{0,40}领用|可续填.{0,10}台[账帐]|inventory (?:sheet|tracker|ledger)|stock ledger/i, 'excel-inventory'],
    [/培训课件|演示文稿|投屏.{0,16}逐页|逐页.{0,16}投屏|培训.{0,30}讲解材料|training (?:slides|deck|presentation)/i, 'powerpoint-training'],
  ].filter(([pattern]) => pattern.test(s));
  if (targets.length !== 1) return;
  const name = targets[0][1];
  if ((name !== 'word-meeting-minutes' && /word|docx/i.test(s)) ||
      (name !== 'excel-inventory' && /excel|xlsx/i.test(s)) ||
      (name !== 'powerpoint-training' && /ppt|powerpoint/i.test(s))) return;
  return name;
}

function hint(event) {
  const name = route(event);
  if (!name) return;
  return {hookSpecificOutput: {
    hookEventName: 'UserPromptSubmit',
    additionalContext: '本地 OfficeSDK 提供对应的可编辑原件技能 officesdk:' + name +
      '。若用户希望生成原件且未另选工具，可先读取该技能，使用 OfficeSDK 的编辑、保存与交付流程。尊重用户指定的格式和工具，未成功保存不要报告交付。',
  }};
}
if (require.main === module) {
  try {
    const result = hint(JSON.parse(read(0, 'utf8')));
    if (result) process.stdout.write(JSON.stringify(result) + '\n');
  } catch { /* Invalid input must not interrupt a chat. */ }
}
module.exports = {route, hint};
