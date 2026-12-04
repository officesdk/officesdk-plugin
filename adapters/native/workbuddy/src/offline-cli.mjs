// Local stdio caller. It does not use a model, WorkBuddy account, or remote service.
import {spawn} from 'node:child_process';
import readline from 'node:readline';
import path from 'node:path';
import {project} from './common.mjs';
const [tool='office_status',encoded='{}']=process.argv.slice(2);
let args;try{args=JSON.parse(encoded)}catch{throw Error('参数应为 JSON 对象。')}
const child=spawn(process.execPath,[path.join(project,'src/mcp.mjs')],{stdio:['pipe','pipe','inherit']});
const messages=readline.createInterface({input:child.stdout})[Symbol.asyncIterator]();
async function request(id,method,params){
 child.stdin.write(JSON.stringify({jsonrpc:'2.0',id,method,params})+'\n');
 const msg=await messages.next();if(msg.done)throw Error('本地服务已关闭。');
 const response=JSON.parse(msg.value);if(response.error)throw Error(response.error.message);return response.result;
}
try{
 await request(1,'initialize',{clientInfo:{name:'office-local-cli',version:'1'},protocolVersion:'2025-11-25',capabilities:{}});
 const result=await request(2,'tools/call',{name:tool,arguments:args});
 if(result.isError)throw Error(result.content[0].text);
 console.log(JSON.stringify(result.structuredContent,null,2));
}finally{child.stdin.end()}
