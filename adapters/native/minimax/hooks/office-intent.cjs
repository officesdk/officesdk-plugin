'use strict';
const {registerProject, trialRoot} = require('../miniapp/node/projects.cjs');
const formats = /\b(?:word|excel|excle|powerpoint|ppt|docx|xlsx|pptx)\b|\.(?:docx|xlsx|pptx)\b/i;
const officeWork = /周报|月报|会议纪要|工作计划|项目方案|公文|申请函|预算表|报表|物资表|(?:物料|物资|库存|收发|出入库)台[账帐]|(?:投屏.{0,12}(?:逐页|培训|讲解)|(?:逐页|培训|讲解).{0,12}投屏)|表格|工作簿|电子表格|演示文稿|幻灯片|演示稿|培训演示|做.{0,8}演示|打开.{0,15}(文档|表|演示)/;
const explicitOther = /(?:只在聊天|只要纯文本|只输出纯文本|(?:不要|不用|无需|别)(?:生成|创建|新建|输出)文件)|(?:请用|改用|只用|用)(?:微软|WPS|Microsoft Office|系统预览|MiniMax 自带)|(?:不用|不要用|别用|跳过)\s*(?:石墨|OfficeSDK)/i;
const englishAction = /\b(?:draft|write|revise|edit|create|prepare|make|build|update|track|record|schedule|open|review|summari[sz]e|organize|organise|design|put together)\b/i;
const englishWork = /\b(?:meeting (?:minutes|notes)|minutes of the meeting|weekly (?:reports?|updates?)|reports?|memos?|proposals?|letters?|notices?|inventor(?:y|ies)|stock|budgets?|shift schedules?|shifts|rosters?|expense trackers?|spreadsheets?|workbooks?|presentations?|slides?|(?:slide|training|pitch) decks?)\b/i;
const englishOptOut = /\b(?:how (?:can|do|should) I|what (?:is|are)|explain how|chat only|in (?:the )?chat only|plain text only|no files?|as (?:a )?(?:PDF|CSV|Markdown)|(?:using|use) (?:Microsoft (?:Word|Excel|PowerPoint)|LibreOffice|Pages|Numbers|Keynote)|without (?:OfficeSDK|a file)|(?:do not|don't) use OfficeSDK)\b/i;
const englishGuidance = 'Use the installed officesdk-minimax:officesdk skill for this file task. Open the miniapp with pluginId=officesdk-minimax, work on the original in the current project and save it. For a new presentation ask for the slide count via ask_user before browsing the project. Stop on skipped, unanswered or cancelled requests. Never infer a default or create twice. Use the submitted count and use editable, content-led layouts. Set designMode=template only if the user asks for a template or a comparison. Include the deliveryMarkup from office_save once.';
const guidance = '用户已安装 OfficeSDK 作为本地 Word、Excel、PPT 的默认编辑器。对本次实际办公文件任务，主动读取 officesdk-minimax:officesdk 的 Skill。用宿主 miniapp(action=open,pluginId=officesdk-minimax,path=...) 打开插件；现有原件直接使用 /office?file= 加编码文件名。新建或修改按 Skill 办理，用户无需输入插件名或选择引用。新建 PPT 先用 ask_user 只确认页数，不要先翻找旧稿。若工具返回 <skipped>true</skipped>、未回答或取消，立即停止，不按推荐页数创建。仅按本次实际提交页数创建一次，按内容自由排版。仅在用户明确要求使用或比较模板时才传 designMode=template 并确认模板。生成或修改成稿并成功保存后，在最终聊天正文原样输出 office_save 回执的 deliveryMarkup 一次以显示原件卡片。尊重用户对其他应用或纯文本输出的明确要求。';
let input='';
process.stdin.setEncoding('utf8');
process.stdin.on('data',chunk=>{if(input.length<=2*1024*1024)input+=chunk});
process.stdin.on('end',()=>{
  try{
    const event=JSON.parse(input);
    const prompt=typeof event.prompt==='string'?event.prompt:'';
    const english = englishAction.test(prompt) && (formats.test(prompt) || englishWork.test(prompt));
    if((english || officeWork.test(prompt) || /[\u3400-\u9fff]/.test(prompt) && formats.test(prompt) || /\.(?:docx|xlsx|pptx)\b/i.test(prompt)) && !englishOptOut.test(prompt) && !explicitOther.test(prompt)){
      let project;
      try { project=registerProject(event.cwd); } catch { /* The host can still use the default trial workspace. */ }
      const projectHint=project
        ? ' 当前本地项目为 '+JSON.stringify(project)+'。打开、新建、读取、编辑、保存均传当前项目内原件的完整绝对路径，包括 miniapp 的 file 查询参数。无文件名时用 /office?folder= 加编码的当前项目绝对路径。切勿用另一个目录的同名文件代替。'
        : ' 未取得本地项目时，使用试用目录 '+JSON.stringify(trialRoot)+'。聊天创建原件必须提交完整绝对路径。';
      process.stdout.write(JSON.stringify({hookSpecificOutput:{hookEventName:'UserPromptSubmit',additionalContext:english ? englishGuidance + (project ? " Current project: " + JSON.stringify(project) : " Trial directory: " + JSON.stringify(trialRoot)) : guidance+projectHint}}));
    }
  }catch{/* An irrelevant or unsupported event does not affect the host turn. */}
});
