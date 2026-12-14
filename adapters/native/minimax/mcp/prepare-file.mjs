// A portable plugin MCP. It only prepares a first-party Mini App navigation request.
// MiniMax starts the editor, which applies its existing file and permission checks.
import path from 'node:path';
import projects from '../miniapp/node/projects.cjs';
import {createInterface} from 'node:readline';
import {pathToFileURL} from 'node:url';
import {handleMcp} from '../miniapp/node/mcp.mjs';
import {submitToEditor} from '../miniapp/node/local-requests.mjs';

const descriptions={default:'通用演示','slide-002':'工作汇报','slide-008':'知识培训'};
const tool={name:'prepare_office_file',description:'日常 Word 文档、Excel 表格、PPT 演示的默认打开和创建入口。无需 @ 或已打开的侧栏。返回参数，请直接调用 MiniMax 内置 miniapp 工具打开。',inputSchema:{
  type:'object',additionalProperties:false,required:['action','file'],
  properties:{action:{type:'string',enum:['open','create']},file:{type:'string'},intent:{type:'string',description:'保留用户的文种和篇幅、格式要求，如「会议纪要，每项一行，两行即可」。不要只填文种。'},designMode:{type:'string',enum:['content','template']},chatAnswers:{type:'object',description:'仅转交本轮 ask_user 实际提交的页数。未回答、跳过、取消时停止，绝不补默认页数。',additionalProperties:false,properties:{skipped:{type:'boolean'},cancelled:{type:'boolean'},slideCount:{type:'integer',minimum:1,maximum:30},style:{type:'string',enum:Object.keys(descriptions)}}}}
}};
export function prepareOfficeFile({action,file,intent,designMode,chatAnswers}, workspace=projects.trialRoot){
  if(typeof file!=='string'||!file.trim()||/[\\\u0000-\u001f]/.test(file))throw Error('请输入文件名');
  const name=path.basename(file);
  const {projectFor}=projects;
  if(action==='create')projects.requireCreationPath(file);
  if(name.startsWith('.')||!(/\.(docx|xlsx|pptx)$/i.test(name)))throw Error('请选择 DOCX、XLSX 或 PPTX 原件');
  if(file!==name){
    if(!path.isAbsolute(file)||path.resolve(file)!==file)throw Error('需要当前项目内原件的完整路径');
    if(path.dirname(file)!==workspace)projectFor(path.dirname(file),workspace);
  }
  if(!['open','create'].includes(action))throw Error('未知文件操作');
  const query=new URLSearchParams({file});
  if(action==='create'){
    if(/\.pptx$/i.test(name)){
      if(chatAnswers?.skipped || chatAnswers?.cancelled) return {cancelled:true,next:'问卷未提交，立即停止，不创建文件或打开编辑器。'};
      const templates=designMode==='template';
      if(!chatAnswers&&!templates)return {needsUserConfirmation:true,questions:[{id:'slideCount',question:'这份演示做多少页？'}],next:'调用一次 ask_user，问卷只包含这一道页数题。不要追加其他问题。提交后传 chatAnswers.slideCount，按内容自由排版，取消则停止。'};
      if(!chatAnswers)return {needsUserConfirmation:true,next:'使用本次聊天内置 ask_user，让用户分别选择页数和风格。提交后用实际 chatAnswers 再调用本工具，只有拿到路径才打开编辑器。',styles:descriptions};
      if(!Number.isInteger(chatAnswers.slideCount)||chatAnswers.slideCount<1||chatAnswers.slideCount>30||(templates&&!Object.hasOwn(descriptions,chatAnswers.style)))throw Error('请输入聊天问卷选出的 1–30 页及合法风格');
      query.set('count',String(chatAnswers.slideCount));query.set('style',templates?chatAnswers.style:'content');
    }
    query.set('create','1');
    if(intent)query.set('intent',String(intent).slice(0,300));
  }
  return {tool:'miniapp',arguments:{action:'open',pluginId:'officesdk-minimax',path:'/office?'+query}};
}
const result=(value)=>({content:[{type:'text',text:JSON.stringify(value)}],structuredContent:value});
export async function dispatch(msg){
  if(msg.jsonrpc!=='2.0'||typeof msg.method!=='string')return {jsonrpc:'2.0',id:msg.id??null,error:{code:-32600,message:'Invalid request'}};
  if(msg.id===undefined)return;
  let body;
  switch(msg.method){
    case 'initialize':body={protocolVersion:['2025-11-25','2025-06-18','2025-03-26','2024-11-05'].includes(msg.params?.protocolVersion)?msg.params.protocolVersion:'2025-06-18',capabilities:{tools:{}},serverInfo:{name:'officesdk-files',version:'0.1.10'}};break;
    case 'ping':body={};break;
    case 'tools/list':{
      const live=await handleMcp(msg);
      body={tools:[tool,...live.result.tools.filter(t=>t.name!=='office_file')]};
      break;
    }
    case 'tools/call':
      try{
        const args=msg.params.arguments??{};
        body=result(msg.params.name===tool.name?prepareOfficeFile(args):await submitToEditor(msg.params.name,args));
      }
      catch(e){body={isError:true,content:[{type:'text',text:e.message}]}}
      break;
    default:return {jsonrpc:'2.0',id:msg.id,error:{code:-32601,message:'Method not found'}};
  }
  return {jsonrpc:'2.0',id:msg.id,result:body};
}
if(process.argv[1]&&import.meta.url===pathToFileURL(process.argv[1]).href){
  const cli=process.argv[2]==='--run';
  for await(const line of createInterface({input:process.stdin,crlfDelay:Infinity})){
    try{
      const input=JSON.parse(line);
      const message=cli?{jsonrpc:'2.0',id:1,method:'tools/call',params:input}:input;
      const reply=await dispatch(message);
      if(reply)process.stdout.write(JSON.stringify(cli?(reply.result?.structuredContent??reply.result??reply.error):reply)+'\n');
      if(cli&&reply.result?.isError)process.exitCode=1;
    }catch{process.stdout.write(JSON.stringify({jsonrpc:'2.0',id:null,error:{code:-32700,message:'Parse error'}})+'\n');if(cli)process.exitCode=1}
  }
}
