import {fileZoomPreference} from '../../../../packages/workspace/stored-zoom.mjs';
import {portableUpdate} from '../../../shared/registry-update.mjs';
import {createBlankOfficeFile,chooseCopyTarget,revealOriginal,copyFeedbackEmail} from '../../../../packages/workspace/native-file-actions.mjs';
import {constants} from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import {createServer} from 'node:http';
import {fileURLToPath} from 'node:url';
import {randomUUID,randomBytes} from 'node:crypto';
import {setTimeout as delay} from 'node:timers/promises';
import {McpServer} from '@modelcontextprotocol/sdk/server/mcp.js';
import {StdioServerTransport} from '@modelcontextprotocol/sdk/server/stdio.js';
import {z} from 'zod';
import {extensions,styles,wordStyles,suggestStyle,target,mount,perform,release} from './documents.mjs';
import {SelectionStore} from '@baseline/dsh-adapter/src/host/selection.mjs';
import {SELECTION_ID,validateSelectionRequest,selectionMessage,checkRewriteText,checkRewriteValues} from '@baseline/core/src/agent/selection.mjs';

const plugin=fileURLToPath(new URL('../',import.meta.url));
let data=process.env.PLUGIN_DATA;
if(!path.isAbsolute(data||''))throw Error('Open OfficeSDK as a local Antigravity plugin (PLUGIN_DATA is required).');
await fs.mkdir(data,{recursive:true,mode:0o700});
data=await fs.realpath(data);
const drafts=path.join(data,'Office files');
await fs.mkdir(drafts,{recursive:true,mode:0o700});
const mcp=new McpServer({name:'OfficeSDK',version:JSON.parse(await fs.readFile(path.join(plugin,'plugin.json'),'utf8')).version});
const sessions=new Map(),routes=new Map(),claimed=new Map();
const web=path.join(plugin,'web'),ui='ui://officesdk/editor.html';
const server=createServer(serve);
await new Promise((ok,no)=>server.once('error',no).listen(0,'127.0.0.1',ok));
const origin='http://127.0.0.1:'+server.address().port;
const text=value=>({content:[{type:'text',text:typeof value==='string'?value:JSON.stringify(value)}]});
const result=(value,meta)=>({...text(value),structuredContent:value,...(meta&&{_meta:meta})});
function tool(name,description,inputSchema,meta,fn){
  mcp.registerTool(name,{description,inputSchema,_meta:meta},async(args,extra)=>{
    try{return await fn(args,extra)}catch(e){return {isError:true,...text(e.message)}}
  });
}
const entry=(type,extra={})=>({ui:{resourceUri:ui},'com.google.antigravity/ui':{entrypoints:[{type,title:'OfficeSDK',...extra}]}});
async function workspace(){
  if(process.env.OFFICESDK_WORKSPACE)return {folder:await fs.realpath(process.env.OFFICESDK_WORKSPACE),fromHost:true};
  if(mcp.server.getClientCapabilities()?.roots){
    const {roots}=await mcp.server.listRoots(undefined,{timeout:2000}).catch(()=>({roots:[]}));
    const local=roots.filter(r=>r.uri.startsWith('file:'));
    if(local.length===1)return {folder:await fs.realpath(fileURLToPath(local[0].uri)),fromHost:true};
  }
  return {folder:await fs.realpath(drafts),fromHost:false};
}
function get(id){const s=sessions.get(id);if(!s)throw Error('编辑会话已结束，请重新打开原件');return s}
function descriptor(s){
  return result({session:s.session,name:s.name,...(!s.hostFile&&{path:s.input}),...(s.create&&!s.created&&s.name.toLowerCase().endsWith('.pptx')&&{confirmation:s.designMode==='template'?'等待在侧栏确认页数与风格':'等待在侧栏确认页数'})},
    {office:{issuedAt:Date.now(),url:origin+s.prefix+'/shell',hostFile:s.hostFile,uri:s.uri,intent:s.intent,count:s.count,style:s.style,designMode:s.designMode,plan:s.create&&s.name.toLowerCase().endsWith('.pptx')&&!s.created}});
}
async function session(spec){
  const scope=await workspace();
  // The App can pass an absolute file in its user-visible, permissioned tool call
  // while omitting MCP roots. Bind that session to the named original.
  const folder=!scope.fromHost&&!spec.hostFile&&path.isAbsolute(spec.input)
    ? await fs.realpath(path.dirname(spec.input)) : scope.folder;
  const input=spec.hostFile?undefined:await target(folder,spec.input);
  const key=spec.hostFile?spec.uri:input;
  if(claimed.has(key)){
    const s=get(claimed.get(key));
    if(spec.create&&!s.create)throw Error('已有原件已打开');
    return descriptor(s);
  }
  if(input){
    const st=await fs.stat(input).catch(e=>{if(e.code!=='ENOENT')throw e;return null});
    if(spec.create&&st)throw Error('同名文件已存在，请打开原件或换一个文件名');
    if(!spec.create&&!st)throw Error('未找到原件。当前办公目录为 '+folder+'。也可从宿主文件列表打开');
  }
  const id=randomUUID(),prefix='/'+randomBytes(32).toString('hex');
  if(spec.create&&spec.name.toLowerCase().endsWith('.pptx')&&spec.designMode==='template'&&!spec.style)spec.style=suggestStyle(spec.intent,spec.name,spec.count);
  const s={...spec,key,session:id,prefix,workspace:folder,input, jobs:new Map(),queue:Promise.resolve(),last:Date.now()};
  sessions.set(id,s);routes.set(prefix,s);claimed.set(key,id);return descriptor(s);
}
tool('officesdk_open','Open OfficeSDK next to chat to create or edit a local Word, Excel or PowerPoint original. For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat. Use the returned session for read, edit and save. A new PPT needs user confirmation in the pane.',{
  path:z.string().min(1).max(4096).optional(),create:z.boolean().optional(),intent:z.string().max(2000).optional(),slideCount:z.number().int().min(1).max(30).optional(),designMode:z.enum(['content','template']).optional().describe('Only choose template for an explicit template request or comparison.'),style:z.enum(styles).optional(),wordStyle:z.enum(wordStyles).optional()
},entry('aux_pane'),async a=>a.path?session({input:a.path,name:path.basename(a.path),create:!!a.create,intent:a.intent,count:a.slideCount,designMode:a.designMode,style:a.designMode==='template'?a.style:undefined,wordStyle:a.wordStyle}):result({choose:true,workspace:(await workspace()).folder}));
tool('officesdk_file','Antigravity custom Office file viewer.',{file:z.object({resourceUri:z.string().max(4096),name:z.string().max(255)})},entry('file',{extensions}),async({file})=>{
  const uri=new URL(file.resourceUri);
  if(uri.protocol!=='antigravity-file:'||!uri.host||path.basename(file.name)!==file.name||!extensions.includes(path.extname(file.name).toLowerCase()))throw Error('无效的宿主文件引用');
  return session({name:file.name,uri:uri.href,hostFile:true});
});
const handle={session:z.string().uuid()};
function serial(s,fn){const job=s.queue.then(fn);s.queue=job.catch(()=>{});return job}
function callFrame(s,op,args={}){
  if(!s.stream)throw Error('请在 Antigravity App 内打开编辑器');
  const id=randomUUID();
  return new Promise((resolve,reject)=>{
    const timer=setTimeout(()=>finish(false,'编辑器响应超时，请重新读取以确认状态'),90000);
    function finish(ok,value){clearTimeout(timer);s.jobs.delete(id);ok?resolve(value):reject(Error(String(value)))}
    s.jobs.set(id,{finish});
    s.stream.write('data: '+JSON.stringify({id,op,args})+'\n\n');
  });
}
async function action(s,op,args,signal){
  for(let i=0;i<100&&!s.stream;i++)await delay(150,undefined,{signal});
  if(!s.stream)throw Error('编辑器尚未就绪。需要在 Antigravity App 2.34+ 的文件页或聊天侧栏打开并完成确认');
  return serial(s,()=>perform(s,op,args,(cmd,params)=>callFrame(s,cmd,params)));
}
tool('office_delivery_reveal','在系统文件夹中显示交付原件',handle,{ui:{visibility:['app']}},async({session})=>{
  const s=get(session);
  if(s.hostFile&&!s.file)throw Error('请先在工作区打开此文件，让客户端提供原件。');
  const file=s.hostFile?s.file:await target(s.workspace,s.input);
  return result(await revealOriginal(file,{opaque:s.hostFile,name:s.name}));
});
tool('officesdk_deliver_files','交付同一条回复中的所有已保存原件。结束回复前调用一次，使用各文件的编辑会话。',{sessions:z.array(z.string()).min(1)},{ui:{resourceUri:ui}},async({sessions:ids})=>{
  const views=[...new Set(ids)].map(id=>descriptor(get(id)));
  return result({deliveryFiles:views.map(v=>({name:v.structuredContent.name,session:v.structuredContent.session}))},{deliveryViews:views});
});
tool('officesdk_read','Inspect live paragraphs, cells or slide shapes, including manual edits. Return the Word readToken for the next edit.',handle,{},async(a,e)=>result(await action(get(a.session),'read',a,e.signal)));
tool('officesdk_edit','Revise the live original. Word example: {op:"setText",paragraph:0,text:"Revised title"}; provide the top-level readToken returned by officesdk_read. Excel example: {op:"setValues",sheet:"Sheet1",range:"A1",values:[["Budget"]]}. PPT: {op:"setText",slideId,shapeId,text} or {op:"addTextBox",slideId,text,left,top,width,height}. Use actual identifiers from the live read. Write one slide per call when creating a deck. For a newly generated project plan, meeting or proposal, finish its staged table in one finishTable operation with rows as described in the Skill.',{...handle,ops:z.array(z.record(z.string(),z.unknown())).min(1).max(100),readToken:z.string().optional()},{},async(a,e)=>result(await action(get(a.session),'edit',a,e.signal)));
tool('officesdk_save','Flush manual and agent edits and save the original. Wait for a successful host write acknowledgment.',handle,{},async(a,e)=>result(await action(get(a.session),'save',{...a,finishGeneration:true},e.signal)));
tool('selection_rewrite','Apply the requested replacement to the quoted OfficeSDK selection, using the session from the attached file and the selection id in the message. Word/PPT take text. Excel takes values matching the quoted rows and columns. Other content stays in place.',{
  ...handle,selection:z.string().regex(SELECTION_ID),text:z.string().optional(),
  values:z.array(z.array(z.union([z.string(),z.number(),z.boolean(),z.null()]))).optional()
},{},async a=>{
  const s=get(a.session);
  return serial(s,async()=>{
    if(!s.writable||!s.stream||!s.selections)throw Error('请重新打开可编辑的原件并引用选区');
    const store=s.selections,record=store.get(s.session,a.selection);
    const {kind,anchor,original,cells}=record.request;
    const replacement=kind==='xlsx'?{values:checkRewriteValues(a.values,anchor)}:{text:checkRewriteText(a.text)};
    await s.docs.checkDisk(s.id,s.peer);
    store.take(s.session,a.selection);
    try{
      const applied=await callFrame(s,'rewrite',{id:record.id,kind,anchor,original,cells,...replacement});
      record.state='used';
      return result({...applied,selection:record.id,name:s.name,session:s.session});
    }catch(error){
      record.state='stale';
      throw error;
    }
  });
});
mcp.registerResource('OfficeSDK editor',ui,{mimeType:'text/html;profile=mcp-app'},async()=>({contents:[{uri:ui,mimeType:'text/html;profile=mcp-app',text:await fs.readFile(path.join(web,'view.html'),'utf8'),_meta:{ui:{csp:{frameDomains:[origin]}}}}]}));

function json(res,status,value){res.writeHead(status,{'Content-Type':'application/json','Cache-Control':'no-store'});res.end(JSON.stringify(value))}
async function body(req,cap){
  const parts=[];let n=0;for await(const part of req){n+=part.length;if(n>cap)throw Error('请求超出大小限制');parts.push(part)}
  return JSON.parse(Buffer.concat(parts).toString()||'{}');
}
function ancestors(input){
  // Each view can be embedded by its requesting App's web origins. Opaque ancestors
  // cannot be represented by a CSP host source. The per-view URL is a bearer capability.
  const safe=(input||[]).filter(v=>typeof v==='string'&&/^(?:https?|antigravity|app):\/\/[a-z0-9.-]+(?::\d+)?$/i.test(v));
  return ["'self'",...new Set(safe)].join(' ');
}
async function serve(req,res){
  try{
    const p=new URL(req.url,origin).pathname, prefix=p.match(/^\/[0-9a-f]{64}/)?.[0],s=routes.get(prefix);
    if(req.headers.host!==new URL(origin).host||!s){json(res,404,{});return}
    const route=p.slice(prefix.length);
    if(req.headers.origin&&req.headers.origin!==origin){json(res,403,{});return}
    res.setHeader('Cache-Control','no-store');res.setHeader('Referrer-Policy','no-referrer');res.setHeader('X-Content-Type-Options','nosniff');
    s.last=Date.now();
    if(route==='/shell'&&req.method==='GET'){
      // This first document is embeddable. It has no file or Kit access until the
      // App transfers its MessagePort to the newly loaded, capability-scoped frame.
      res.setHeader('Content-Security-Policy',"default-src 'none'; script-src 'self'; style-src 'unsafe-inline'; connect-src 'self'; frame-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'");
      res.setHeader('Content-Type','text/html; charset=utf-8');res.end(await fs.readFile(path.join(web,'shell.html')));return;
    }
    if(route==='/shell.js'&&req.method==='GET'){res.setHeader('Content-Type','text/javascript');res.end(await fs.readFile(path.join(web,'shell.js')));return}
    if(req.method==='POST'&&req.headers.origin!==origin){json(res,403,{});return}
    if(route.startsWith('/kit/')&&s.handler){
      const set=res.setHeader.bind(res);
      res.setHeader=(k,v)=>set(k,k.toLowerCase()==='content-security-policy'?v.replace("frame-ancestors 'self'",'frame-ancestors '+s.ancestors):v);
      await s.handler(req,res);return;
    }
    if(route==='/cancel-plan'&&req.method==='POST'){
      await serial(s,async()=>{
        if(sessions.get(s.session)!==s || !s.create || s.created || s.id || !s.name.toLowerCase().endsWith('.pptx'))return;
        await remove(s);
      });
      json(res,200,{});return;
    }
    if(route==='/mount'&&req.method==='POST'){
      const a=await body(req,14*1024*1024);
      const out=await serial(s,async()=>{
        if(sessions.get(s.session)!==s)throw Error('演示计划已取消，请重新发起');
        if(s.stream)throw Error('此原件已在另一个 OfficeSDK 视图打开');
        if(s.id){await release(s);s.id=undefined;s.docs=undefined}
        s.ancestors=ancestors(a.ancestors);
        const view=await mount(s,{plugin,data,origin,...{blob:a.blob,count:a.count,style:a.style,writable:!s.hostFile||a.writable===true}});
        s.selections=new SelectionStore();
        return view;
      });
      json(res,200,out);return;
    }
    if(route==='/events'&&s.id&&req.method==='GET'){
      if(s.stream){json(res,409,{});return}
      res.writeHead(200,{'Content-Type':'text/event-stream','Cache-Control':'no-store'});res.write(': ready\n\n');s.stream=res;
      res.on('close',()=>{if(s.stream===res){s.stream=null;for(const j of s.jobs.values())j.finish(false,'编辑器已关闭');s.last=Date.now()}});return;
    }
    if(route==='/selection'&&req.method==='POST'){
      if(!s.writable||!s.stream)throw Error('请在可编辑的原件中重新选择内容');
      const a=await body(req,4*1024*1024);
      if(a.view!==s.id)throw Error('编辑器已重新打开，请重新选择内容');
      if(a.state){
        json(res,200,s.selections.report(s.session,a.id,a.state));return;
      }
      const request=validateSelectionRequest(a.request);
      if(path.extname(s.name).toLowerCase()!=='.'+request.kind)throw Error('选区与当前文件类型不匹配');
      const record=s.selections.create(s.session,{path:s.file,realPath:s.file,name:s.name,request});
      json(res,200,{id:record.id,message:selectionMessage(record)});return;
    }
    if(route==='/result'&&req.method==='POST'){const a=await body(req,12*1024*1024);s.jobs.get(a.id)?.finish(a.ok,a.value);json(res,200,{});return}
    if(s.id && req.method==='POST' && ['/updateStatus','/installUpdate'].includes(route)){
      const a=await body(req,1024);
      if(route==='/installUpdate' && typeof a.version!=='string') throw Error('缺少确认的版本');
      json(res,200,await portableUpdate('antigravity',plugin,route==='/installUpdate'?a.version:undefined));return;
    }
    if(s.id&&req.method==='POST'&&['/copy','/reveal','/copyFeedbackEmail','/new'].includes(route)){
      if(route==='/new'){
        const {format}=await body(req,1024);
        json(res,200,await createBlankOfficeFile(format,{folder:s.hostFile?undefined:s.workspace,
          templateDir:path.join(plugin,'templates'),wordTemplate:path.join(plugin,'templates/word/blank.docx')}));
        return;
      }
      if(route==='/copyFeedbackEmail'){json(res,200,await copyFeedbackEmail());return}
      if(route==='/reveal'){json(res,200,await revealOriginal(s.file,{opaque:s.hostFile,name:s.name}));return}
      const chosen=await chooseCopyTarget(s.name);
      if(!chosen){json(res,200,{cancelled:true});return}
      const result=await serial(s,async()=>{
        const out=await s.docs.export(s.id,s.peer,{target:'download'});
        try{await fs.copyFile(out.file,chosen,constants.COPYFILE_EXCL)}finally{await fs.rm(out.file,{force:true})}
        return {name:path.basename(chosen)};
      });
      json(res,200,result);return;
    }
    if(route==='/zoom'&&s.id&&req.method==='POST'){
      const {value}=await body(req,128);
      fileZoomPreference(data,s.hostFile?s.uri:s.file,value);
      json(res,200,{});return;
    }
    if(route==='/save'&&req.method==='POST'){json(res,200,await action(s,'save',{automatic:(await body(req,1024)).automatic===true}));return}
    if(route==='/blob'&&s.hostFile&&s.id&&req.method==='GET'){
      const bytes=await fs.readFile(s.file);if(bytes.length>10*1024*1024)throw Error('超过宿主 10 MiB 上限');json(res,200,{blob:bytes.toString('base64')});return
    }
    json(res,404,{});
  }catch(e){if(!res.headersSent)json(res,400,{error:e.message});else res.end()}
}
async function remove(s){routes.delete(s.prefix);sessions.delete(s.session);if(claimed.get(s.key)===s.session)claimed.delete(s.key);await release(s)}
const expiry=setInterval(()=>{for(const s of sessions.values())if(!s.stream&&!s.jobs.size&&Date.now()-s.last>5*60000)serial(s,()=>remove(s)).catch(()=>{})},60000).unref();
await mcp.connect(new StdioServerTransport());
let stopping;
async function stop(){if(stopping)return;stopping=true;clearInterval(expiry);await Promise.allSettled([...sessions.values()].map(remove));server.closeAllConnections();server.close();process.exit(0)}
process.stdin.on('end',stop);process.on('SIGTERM',stop);process.on('SIGINT',stop);
