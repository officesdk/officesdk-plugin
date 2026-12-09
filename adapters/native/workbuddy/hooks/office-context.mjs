import {randomUUID} from 'node:crypto';
import {readFileSync} from 'node:fs';
const result=JSON.parse(readFileSync(new URL('./office-context.json',import.meta.url),'utf8'));
result.hookSpecificOutput.additionalContext += ' 本轮 OfficeSDK 文件交付编号为 '+randomUUID()+
  '。仅调用 office_file_card 时传入这个 replyId 和实际文件数 replyFileCount。第一张卡用 summary 携带交付说明。最后一张卡成功后结束本轮，卡下不重复发送文字。';
console.log(JSON.stringify(result));
