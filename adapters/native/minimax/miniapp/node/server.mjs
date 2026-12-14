import {createBlankOfficeFile,revealOriginal,copyFeedbackEmail} from './native-file-actions.mjs';
import {execFile as openExternal} from 'node:child_process';
import path from 'node:path';
import os from 'node:os';
import {promisify} from 'node:util';
const runFile=promisify(openExternal);
import fs from 'node:fs/promises';
import {constants} from 'node:fs';
import {randomUUID} from 'node:crypto';
import {createServer} from 'node:http';
import {KitDocuments,KitProcess,createKitHttpHandler} from './kit-host/index.mjs';
import {wordTemplate} from './template-match.mjs';
import {summarizeDocument} from './core/agent/docx.mjs';
import projects from './projects.cjs';
import {toolbar} from './toolbar.mjs';
import {handleMcp} from './mcp.mjs';
import {listenForRequests,requestFolder,supportRoot} from './local-requests.mjs';

const styles=['default','slide-002','slide-008'];
const wordStyles=['blank','gongwen','formal-letter','meeting-minutes','weekly-report','project-plan','project-proposal','product-requirements'];
const documentExt=/\.(docx|xlsx|pptx)$/i;
// MiniMax Code 3.1.19 can serialize scalar fields inside MCP operation arrays as strings.
// Keep text and cell values verbatim, including numeric-looking labels and account codes.
function editorOperation(input){
  if(!input||typeof input!=='object'||Array.isArray(input))throw Error('编辑操作需要对象');
  const op={...input};
  const fields=op.op==='addTextBox'?['left','top','width','height']:
    op.op==='insertParagraph'?['paragraph','after']:['addImage','setText'].includes(op.op)?['paragraph']:[];
  for(const field of fields){
    const value=op[field];
    if(typeof value==='string'&&/^-?\d+(?:\.\d+)?$/.test(value.trim())){
      const number=Number(value);
      if(Number.isFinite(number))op[field]=number;
    }
  }
  return op;
}
const json=(res,status,value)=>{res.writeHead(status,{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store'});res.end(JSON.stringify(value))};
const send=(stream,event)=>stream.write('data: '+JSON.stringify(event)+'\n\n');
async function body(req){
  const chunks=[];let size=0;
  for await(const data of req){size+=data.length;if(size>4*1024*1024)throw Error('请求过大');chunks.push(data)}
  return JSON.parse(Buffer.concat(chunks).toString());
}
function resolvedName(root,name,ext=documentExt){
  if(typeof name!=='string'||!name.trim()||/[\u0000-\u001f\\]/.test(name))throw Error('请输入有效文件名');
  const leaf=path.basename(name);
  if(name!==leaf&&name!==path.join(root,leaf))throw Error('文件不在所选目录中');
  if(leaf.startsWith('.')||!ext.test(leaf))throw Error('不支持此文件类型');
  return leaf;
}
async function regular(file){
  const st=await fs.lstat(file);
  if(!st.isFile()||st.isSymbolicLink()||await fs.realpath(file)!==file)throw Error('请选择项目中的普通文件');
  return st;
}
function serial(){
  const tails=new Map();
  return async(key,fn)=>{
    const tail=(tails.get(key)??Promise.resolve()).catch(()=>{}).then(fn);
    tails.set(key,tail);
    try{return await tail}finally{if(tails.get(key)===tail)tails.delete(key)}
  };
}
export async function start(context){
  const support=supportRoot;
  const {officeKit}=JSON.parse(await fs.readFile(path.join(context.pluginRoot,'kit-manifest.json'),'utf8'));
  let paths;
  try { paths = JSON.parse(await fs.readFile(path.join(support,'settings.json'),'utf8')); }
  catch(error) { if(error.code!=='ENOENT')throw error; }
  return serve(context,{workspace:path.join(os.homedir(),'Documents/OfficeSDK-MiniMax'),engine:path.join(support,'engine',officeKit.version),kitDir:paths?.kit,editorDir:paths?.editor,requests:requestFolder});
}
export async function serve(context,{workspace,engine,kitDir=path.join(engine,'kit'),editorDir=path.join(engine,'editor'),requests,projectStore=projects.projectStore}){
  await fs.mkdir(workspace,{recursive:true}); workspace=await fs.realpath(workspace);
  await fs.mkdir(context.dataDir,{recursive:true});
  const templates=path.join(context.pluginRoot,'miniapp/node/templates');
  const client=path.join(context.pluginRoot,'miniapp/client');
  const {version}=JSON.parse(await fs.readFile(path.join(context.pluginRoot,'.minimax-plugin/plugin.json'),'utf8'));
  const settings=toolbar(context.dataDir,path.join(path.dirname(path.dirname(engine)),'updates'),version);
  const kit=new KitProcess({binary:path.join(kitDir,process.platform === 'win32' ? 'offline-kit-runtime.exe' : 'offline-kit-runtime'),work:path.join(context.dataDir,'drafts')});
  function fileKey(input){
    if(typeof input!=='string'||!path.isAbsolute(input))return resolvedName(workspace,input);
    if(path.resolve(input)!==input)throw Error('请选择项目中的原件');
    const parent=path.dirname(input),name=resolvedName(parent,input);
    projects.projectFor(parent,workspace,projectStore);
    return parent===workspace?name:input;
  }
  const absolute=file=>path.resolve(workspace,file);
  const peer={id:randomUUID(),principal:'owner',signal:context.signal};
  const checked=async(scope,file)=>{resolvedName(scope.workspaceRoot,file);fileKey(file);return regular(file)};
  const docs=new KitDocuments({kit,exportRoot:path.join(context.dataDir,'exports'),
    authorize:async(_p,_s,_sig,r)=>{await checked(_s,r.path)},
    stat:async(_scope,file)=>{const s=await checked(_scope,file);return {absolutePath:file,version:[s.dev,s.ino,s.size,s.mtimeMs,s.ctimeMs].join(':')}},
    writeAccess:async(_scope,file)=>{await checked(_scope,file);return 'allowed'}});
  const runs=new Map(), files=new Map(), newFiles=new Set(), lock=serial();
  const statePath=path.join(context.dataDir,'plans.json');
  let plans;
  try{plans=new Map(JSON.parse(await fs.readFile(statePath,'utf8')))}catch(e){if(e.code!=='ENOENT')throw e;plans=new Map()}
  const persist=()=>lock('@state',async()=>{const tmp=statePath+'.'+randomUUID();await fs.writeFile(tmp,JSON.stringify([...plans]),{mode:0o600});await fs.rename(tmp,statePath)});
  let origin;
  const kitHttp=createKitHttpHandler({documents:docs,admit:()=>({peer}),allowedOrigin:o=>o===origin,
    staticRoots:{page:path.join(client,'resources/kit-page'),editor:path.join(client,'resources/editor'),resources:editorDir,fonts:path.join(client,'resources/host-fonts')},
    meta:v=>({v:1,id:v.id,name:path.basename(v.path),suite:v.suite,mode:v.writer?'edit':'view',diskChanged:v.diskChanged,user:{uid:'local:minimax',name:'我'}})});
  const route=name=>'/office?file='+encodeURIComponent(name);
  async function fileAction(a){
    const file=fileKey(a.file), dest=absolute(file);
    if(a.action==='open'){await regular(dest);return {file,path:route(file)}}
    if(a.action==='confirm')return confirmChatPlan(file,a);
    if(a.action!=='create')throw Error('未知文件操作');
    try{await fs.lstat(dest);throw Error('同名文件已存在，请使用 open 打开原件')}catch(e){if(e.code!=='ENOENT')throw e}
    const ext=path.extname(file).toLowerCase();
    if(ext==='.pptx'){
      const count=a.slideCount??3,style=a.designMode==='template'?a.style??'default':'content';
      if(!Number.isInteger(count)||count<1||count>30||(style!=='content'&&!styles.includes(style)))throw Error('需要 1–30 页和有效风格');
      let plan=plans.get(file);
      if(!plan?.planId||plan.confirmed||plan.style!==style||plan.count!==count){
        plan={planId:randomUUID(),count,style,confirmed:false,done:[]};
        plans.set(file,plan);
        await persist();
      }
      if (plan.style==='content') return {file,planId:plan.planId,needsUserConfirmation:true,next:'在本次聊天调用一次 ask_user，且只给一道页数单选题。不要追问其他资料或模板。以用户提交页数执行 confirm，取消则停止。',suggestedSlideCount:plan.count,designMode:'content'};
      return {file,planId:plan.planId,needsUserConfirmation:true,
        next:'在本次聊天调用 MiniMax 原生 ask_user，两步单选页数和风格，等待实际提交后执行 office_file action=confirm。跳过或取消就停止。',
        suggestedSlideCount:plan.count,suggestedStyle:plan.style,
        styles:{default:'通用演示','slide-002':'工作汇报','slide-008':'知识培训'}};
    }
    const template=ext==='.docx'?(a.template??wordTemplate(a.intent,file,wordStyles)):'blank';
    if(!wordStyles.includes(template))throw Error('未知 Word 版式');
    await fs.copyFile(path.join(templates,template+ext),dest,constants.COPYFILE_EXCL);
    newFiles.add(file);
    return {file,template,path:route(file)};
  }
  async function confirmChatPlan(file,{planId,slideCount:count,style}){
    const plan=plans.get(file);
    if(plan?.style==='content')style='content';
    else if(!styles.includes(style))throw Error('请确认模板风格');
    if(!planId||plan?.planId!==planId||!Number.isInteger(count)||count<1||count>30||(style!=='content'&&!styles.includes(style)))throw Error('需要此文件的 planId 和聊天问卷提交的页数、风格');
    const dest=absolute(file);
    if(plan.confirmed){
      if(count!==plan.count||style!==plan.style)throw Error('该问卷已按先前提交的选择创建');
      await regular(dest);
    }else{
      await fs.copyFile(path.join(templates,(style==='content'?'default':style)+'.pptx'),dest,constants.COPYFILE_EXCL);
      plans.set(file,{...plan,count,style,confirmed:true});
      try{await persist()}catch(e){plans.set(file,plan);await fs.unlink(dest);throw e}
    }
    return {file,path:route(file),slideCount:count,style};
  }
  function dropStream(r){
    r.stream?.end();r.stream=null;
    for(const p of [...r.pending.values()])p.finish(false,'编辑器已断开，请重新打开原件');
  }
  async function closeView(r){
    dropStream(r);await docs.whenIdle(r.id);await docs.close(r.id,peer,{autosave:false});
    runs.delete(r.id);files.delete(r.file);
  }
  async function mount(file,mode='edit'){
    if(!['edit','view'].includes(mode))throw Error('未知的查看模式');
    const plan=plans.get(file);
    if(plan&&!plan.confirmed)return {awaitingChatAnswer:true};
    const dest=absolute(file),folder=path.dirname(dest);
    await regular(dest);
    const old=files.get(file);
    if(old?.stream)throw Error('此原件正在另一个窗口编辑，请先关闭那里的文件');
    if(old)await closeView(old);
    const scope={sessionId:'officesdk-minimax',workspaceRoot:folder};
    const view=await docs.open(scope,dest,peer,{mode});
    const r={file,folder,mode,id:view.id,pending:new Map(),selections:new Map(),stream:null};
    runs.set(r.id,r);files.set(file,r);
    const qs=new URLSearchParams({view:r.id,revision:'1',lang:'zh',parentOrigin:origin});
    if(mode==='edit'&&plan?.confirmed&&plan.done.length<plan.count){
      qs.set('generation','ppt-template');qs.set('slidePlan',JSON.stringify({slideCount:plan.count,...(plan.style==='content'&&{slideLayouts:Array(plan.count).fill('blank')})}));
      qs.set('slideProgress',JSON.stringify({done:plan.done,partial:[]}));
    }
    r.creationArea=mode==='edit'&&newFiles.delete(file)?(/\.docx$/i.test(file)?'page':'sheet'):undefined;
    return {file,mode,id:r.id,creationArea:r.creationArea,entry:'/shimo/kit/static/page/index.html?'+qs,progress:plan&&{done:plan.done.length,total:plan.count}};
  }
  function command(r,op,args={}){
    if(!r?.stream||r.stream.destroyed)throw Error('请用 miniapp.open 打开该文件的 path，等待编辑器就绪后重试');
    const id=randomUUID();
    return new Promise((resolve,reject)=>{
      const finish=(ok,value)=>{clearTimeout(timer);r.pending.delete(id);ok?resolve(value):reject(Error(String(value)))};
      const timer=setTimeout(()=>finish(false,'编辑器响应超时，请检查文件后重试'),75000);
      r.pending.set(id,{finish});send(r.stream,{id,op,args});
    });
  }
  async function update(r,a){
    if(!Array.isArray(a.ops)||!a.ops.length||a.ops.length>100)throw Error('请提交 1–100 个操作');
    const ops=[];let total=0;
    for(const input of a.ops){
      const op=editorOperation(input);
      if(op.op!=='addImage'){ops.push(op);continue}
      const imageName=resolvedName(r.folder,op.path,/\.(png|jpe?g)$/i);
      const image=path.join(r.folder,imageName), info=await regular(image);total+=info.size;
      if(info.size>10*1024*1024||total>20*1024*1024)throw Error('图片超出大小限制');
      const bytes=await fs.readFile(image), png=bytes.subarray(0,8).toString('hex')==='89504e470d0a1a0a';
      if(!png&&bytes.subarray(0,3).toString('hex')!=='ffd8ff')throw Error('需要 PNG 或 JPEG 图片');
      ops.push({...op,path:imageName,imageType:png?'image/png':'image/jpeg',imageBase64:bytes.toString('base64')});
    }
    const plan=plans.get(r.file), pending=plan?.confirmed&&plan.done.length<plan.count;
    const pages=[...new Set(ops.map(o=>o.slideId))];
    if(pending&&(pages.length!==1||!pages[0]))throw Error('请按已确认的页数，每次只写一页');
    await docs.checkDisk(r.id,peer);
    const result=await command(r,'apply',{ops,readToken:a.readToken,editId:randomUUID(),...(pending&&{completedSlideIds:pages})});
    if(pending&&result.applied>0){
      const actual=result.slideIds??[];
      if(actual.includes(pages[0])&&!plan.done.includes(pages[0]))plan.done.push(pages[0]);
      await persist();send(r.stream,{progress:{done:plan.done.length,total:plan.count}});
    }
    return {...result,...(plan&&{progress:{done:plan.done.length,total:plan.count}})};
  }
  async function save(r,{automatic=false,finished=false}={}){
    if(r.mode!=='edit')throw Error('切换至编辑模式后保存');
    if(r.creationArea || plans.get(r.file)?.confirmed)await command(r,'documentUi',{endGeneration:true});
    await command(r,'flush');await docs.checkDisk(r.id,peer);await docs.save(r.id,peer);
    if(r.stream)send(r.stream,{saved:true,automatic,finished});
    return {file:r.file,saved:true,path:route(r.file)};
  }
  async function call(tool,a){
    if(tool==='office_file'&&a.action==='create')projects.requireCreationPath(a.file);
    const file=fileKey(a.file);
    return lock(file,async()=>{
      if(tool==='office_file')return fileAction(a);
      const r=files.get(file);if(!r)throw Error('请先在本会话的 Mini App 打开 '+route(file));
      if(tool==='selection_rewrite'){
        const ref=r.selections.get(a.selection);
        if(r.mode!=='edit'||!ref)throw Error('选区已失效，请重新选择。');
        const grid=ref.kind==='xlsx';
        if(grid?!Array.isArray(a.values):typeof a.text!=='string')throw Error('请提供与选区匹配的替换内容。');
        await docs.checkDisk(r.id,peer);
        r.selections.delete(a.selection);
        return command(r,'rewrite',{...ref,id:a.selection,...(grid?{values:a.values}:{text:a.text})});
      }
      if(tool==='office_edit')return update(r,a);
      if(tool==='office_save'){
        const saved=await save(r,{finished:true});
        const original=absolute(r.file);
        // MiniMax renders this markup only in the final assistant message.
        const escape=value=>value.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
        const type=path.extname(original).slice(1).toLowerCase();
        const src=escape(original),name=escape(path.basename(original));
        return {...saved,originalPath:original,deliveryMarkup:'<deliver-assets>\n<media type="'+type+'" caption="'+name+'" name="'+name+'" src="'+src+'" />\n</deliver-assets>'};
      }
      const data=await command(r,'inspect');
      return /\.docx$/i.test(file)?summarizeDocument(data):data;
    });
  }
  const stopRequests=requests?await listenForRequests(call,requests):async()=>{};
  const server=createServer(async(req,res)=>{
    try{
      const url=new URL(req.url,'http://localhost'),p=url.pathname;
      if(req.headers.origin&&req.headers.origin!==origin)return json(res,403,{error:'来源不匹配'});
      if(p==='/mcp/officesdk'){
        if(req.method!=='POST'){res.writeHead(405,{Allow:'POST'}).end();return}
        const result=await handleMcp(await body(req),call);
        if(result===null)res.writeHead(202).end();else json(res,200,result);return;
      }
      if(p.startsWith('/shimo/kit/')){await kitHttp(req,res);return}
      if(req.method==='GET'){
        const assets={'/office':['index.html','text/html; charset=utf-8'],'/app.js':['app.js','text/javascript'],'/app.css':['app.css','text/css']};
        for(const role of ['A','B'])for(const ext of ['docx','xlsx','pptx']){const icon='icons/'+role+'/'+ext+'.png';assets['/'+icon]=[icon,'image/png']}
        if(Object.hasOwn(assets,p)){
          res.writeHead(200,{'Content-Type':assets[p][1],'Cache-Control':'no-store','X-Content-Type-Options':'nosniff'});res.end(await fs.readFile(path.join(client,assets[p][0])));return;
        }
        if(p==='/files'){
          const folder=url.searchParams.get('folder')||workspace;
          projects.projectFor(folder,workspace,projectStore);
          const list=(await fs.readdir(folder,{withFileTypes:true})).filter(f=>f.isFile()&&!f.name.startsWith('.')&&documentExt.test(f.name)).map(f=>f.name).sort();json(res,200,{workspace:folder,files:list});return}
      }
      if(p==='/toolbar'&&req.method==='GET'){json(res,200,{choices:await settings.choices(),update:await settings.latest()});return}
      if(p==='/toolbar'&&req.method==='POST'){const a=await body(req);json(res,200,await lock('@toolbar',()=>settings.setChoice(a.id,a.enabled)));return}
      if((p==='/files/reveal'||p==='/files/preview')&&req.method==='POST'){
        if(req.headers.origin!==origin)return json(res,403,{error:'来源不匹配'});
        const original=absolute(fileKey((await body(req)).file));
        await regular(original);
        if(p==='/files/preview'){
          const script=path.join(context.pluginRoot,'miniapp/node/card-preview.py');
          const {stdout}=await runFile(process.platform==='win32'?'python.exe':'/usr/bin/python3',['-IB',script,original,'[0]'],{timeout:20000,maxBuffer:2*1024*1024});
          return json(res,200,{_meta:{preview:JSON.parse(stdout)}});
        }
        return json(res,200,await revealOriginal(original));
      }
      if(p==='/mount'&&req.method==='POST'){const a=await body(req),file=fileKey(a.file);json(res,200,await lock(file,()=>mount(file,a.mode)));return}
      if(p==='/from-chat'&&req.method==='POST'){
        const a=await body(req);
        projects.requireCreationPath(a.file);
        const file=fileKey(a.file);
        const result=await lock(file,async()=>{
          const ppt=/\.pptx$/i.test(file);
          if(ppt&&(!Number.isInteger(a.count)||a.count<1||a.count>30||(a.style!=='content'&&!styles.includes(a.style))))throw Error('请先在聊天问卷中选择页数和风格');
          const proposed=await fileAction({action:'create',file,intent:a.intent,designMode:a.style==='content'?'content':'template',slideCount:a.count,style:a.style});
          return ppt?confirmChatPlan(file,{planId:proposed.planId,slideCount:a.count,style:a.style}):proposed;
        });
        return json(res,200,result);
      }
      if(p==='/create'&&req.method==='POST'){
        const a=await body(req);
        const file=fileKey(a.file);
        json(res,200,await lock(file,()=>fileAction({...a,file,action:'create'})));return;
      }
      const match=/^\/view\/([\w-]+)\/(events|result|selection|save|copy|close|new|reveal|copyFeedbackEmail|website)$/.exec(p);
      const r=match&&runs.get(match[1]);
      if(!r)return json(res,404,{error:'页面不存在或视图已关闭'});
      const action=match[2];
      if(action==='events'&&req.method==='GET'){
        if(r.stream)return json(res,409,{error:'编辑器已经连接'});
        res.writeHead(200,{'Content-Type':'text/event-stream','Cache-Control':'no-store'});res.write(': connected\n\n');r.stream=res;
        res.on('close',()=>{if(r.stream===res)dropStream(r)});return;
      }
      if(req.method!=='POST')return json(res,405,{error:'操作方式不正确'});
      if(action==='selection'){
        const {kind,anchor,original,cells}=await body(req);
        if(r.mode!=='edit'||!anchor||!['docx','xlsx','pptx'].includes(kind))throw Error('请在可编辑原件中选择内容。');
        const selection='sel-'+randomUUID().replaceAll('-','').slice(0,16);
        if(r.selections.size>=32)r.selections.delete(r.selections.keys().next().value);
        r.selections.set(selection,{kind,anchor,original,cells});
        return json(res,200,{selection});
      }
      if(action==='result'){const a=await body(req);r.pending.get(a.id)?.finish(a.ok===true,a.value);return json(res,200,{})}
      if(action==='save'){const {automatic}=await body(req);return json(res,200,await lock(r.file,()=>save(r,{automatic:automatic===true})))}
      if(action==='reveal'){const original=absolute(fileKey(r.file));await regular(original);return json(res,200,await revealOriginal(original))}
      if(action==='copyFeedbackEmail')return json(res,200,await copyFeedbackEmail());
      if(action==='website'){await new Promise((yes,no)=>openExternal(process.platform==='win32'?'explorer.exe':'/usr/bin/open',['https://officesdk.com/'],e=>e?no(e):yes()));return json(res,200,{opened:true})}
      if(action==='new'){const {format}=await body(req);projects.projectFor(r.folder,workspace,projectStore);const created=await createBlankOfficeFile(format,{folder:r.folder,wordTemplate:path.join(templates,'blank.docx'),templateDir:templates});return json(res,200,{path:route(fileKey(created.path))})}
      if(action==='copy'){
        const a=await body(req),name=resolvedName(r.folder,a.file);
        if(path.extname(name).toLowerCase()!==path.extname(r.file).toLowerCase())throw Error('请保留原文件格式');
        const dest=path.join(r.folder,name);fileKey(dest);
        await lock(r.file,async()=>{
          await command(r,'flush');const exported=await docs.export(r.id,peer,{target:'download'});
          try{await fs.copyFile(exported.file,dest,constants.COPYFILE_EXCL)}finally{await fs.unlink(exported.file)}
        });return json(res,200,{file:name,path:route(fileKey(dest))});
      }
      if(action==='close'){
        await lock(r.file,async()=>{await command(r,'flush');if(r.mode==='edit'&&docs.view(r.id,peer).unsaved)throw Error('请先保存修改，再关闭文件');await closeView(r)});
        return json(res,200,{});
      }
      json(res,404,{error:'未知操作'});
    }catch(e){if(!res.headersSent)json(res,400,{error:e.message});else res.end()}
  });
  await new Promise((ok,no)=>server.once('error',no).listen(context.listen.port,context.listen.host,ok));
  origin='http://'+context.listen.host+':'+server.address().port;
  let disposing;
  function dispose(){
    return disposing??=(async()=>{
      context.signal.removeEventListener('abort',dispose);
      const requestsDone=stopRequests();
      for(const r of [...runs.values()]){dropStream(r);await docs.whenIdle(r.id);await docs.close(r.id,peer,{autosave:false}).catch(()=>{})}
      await requestsDone;
      const closed=new Promise(resolve=>server.close(resolve));server.closeAllConnections();await closed;await kit.stop();
    })();
  }
  context.signal.addEventListener('abort',dispose,{once:true});
  if(context.signal.aborted)await dispose();
  return {dispose,origin};
}
