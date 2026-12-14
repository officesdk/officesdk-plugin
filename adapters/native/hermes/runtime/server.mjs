import {toolbarHidden, setToolbarHidden} from './toolbar-settings.mjs';
import {updateDeckProgress} from "./deck-progress.mjs";
import { localUpdate } from './local-update.mjs';
import { issueCard, cardPath } from './file-cards.mjs';
import { initializeWordBytes, verifyCreatedWord, createWordWithReceipt, wordDelivery } from './initial-word.mjs';
import { createHash as newFocusHash } from "node:crypto";
import { writeFile as recordFocus } from "node:fs/promises";
const focusFileKey = candidate => newFocusHash("sha256").update(candidate).digest("hex");
import http from 'node:http';
import path from 'node:path';
import os from 'node:os';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {setTimeout as wait} from 'node:timers/promises';
import {pathToFileURL} from 'node:url';
import { fileURLToPath } from 'node:url';
import { AsyncLocalStorage } from 'node:async_hooks';
import { randomBytes, randomUUID, createHash } from 'node:crypto';
import { readFile, realpath, stat, lstat, mkdir, link, unlink, writeFile, rename, mkdtemp, rm, access } from 'node:fs/promises';
import Office from '../lib/host/index.mjs';
import {apply} from '../lib/tools/index.mjs';
const pkg = fileURLToPath(new URL('../',import.meta.url));
const data = process.env.OFFICESDK_DATA;
const settings = JSON.parse(await readFile(path.join(data,'settings.json')));
const methods = JSON.parse(await readFile(new URL('methods.json',import.meta.url)));
const sessions = new Map(), panels = new Map(), calls = new AsyncLocalStorage(), tools = new Map();
const auth = randomBytes(32).toString('hex');
const permanent = new AbortController(), disposers = [];
const inside=(p,root)=>p===root || p.startsWith(root+path.sep);
const fail=(message,code='forbidden')=>Object.assign(new Error(message),{code:'officesdk/'+code});
async function canonical(scope,file) {
  const abs=path.resolve(scope.workspaceRoot,file);
  try { return await realpath(abs); } catch(e) {
    if(e.code!=='ENOENT') throw e;
    return path.join(await realpath(path.dirname(abs)),path.basename(abs));
  }
}
async function allowedRead(scope,file) {
  const target=await canonical(scope,file);
  if(!inside(target,scope.workspaceRoot) && !scope.grants.has(target) && !scope.tempGrants?.has(target)) throw fail('Open this file from the OfficeSDK panel to grant access.');
  return target;
}
const files={
  async stat(scope,file) {
    const absolutePath=await allowedRead(scope,file);
    const s=await stat(absolutePath);
    if(!s.isFile()) throw fail('A regular Office file is required.','invalid-path');
    return {absolutePath,version:[s.dev,s.ino,s.size,s.mtimeMs,s.ctimeMs].join(':'),size:s.size};
  },
  async readBytes(scope,file) {return {data:await readFile(await allowedRead(scope,file))};}
};
const writer={
  canWrite:()=>true,
  // Table completion and live edits must use the same workspace/read-only policy as creation.
  async writeAccess(scope,name) { return this.accessFor(scope,name); },
  async accessFor(scope,name) {
    const target=await canonical(scope,name);
    if(scope.readOnly) return 'denied';
    return inside(target,scope.workspaceRoot)?'allowed':'outside';
  },
  async create(scope,name,bytes,signal) {
    const target=await canonical(scope,name);
    if(await this.accessFor(scope,target)!=='allowed') throw fail('Create the file in the selected workspace.','sandbox-denied');
    signal?.throwIfAborted();
    const tmp=path.join(path.dirname(target),'.officesdk-'+randomUUID());
    await writeFile(tmp,await initializeWordBytes(target, bytes),{flag:'wx',mode:0o600});
    try { await link(tmp,target); } finally { await unlink(tmp); }
    const initialContentReady = await verifyCreatedWord(target);
    return { ...await files.stat(scope,target), initialContentReady };
  }
};
let handler;
const ctx={
  workspaceFiles:files, connection:{admit:()=>({peer:calls.getStore().peer})},
  get invocation(){return calls.getStore();},get:()=>undefined,
  typert:{lookups:new Map([['workspaceFileScope',{resolve:id=>sessions.get(id)?.scope}]])},
  webServer:{register(x){handler=x.handler;return ()=>{};}},
  effect(fn){disposers.push(fn());}
};
const office=new Office(ctx,{},{
  localFileActions:true,dataRoot:data,writer,kitRoot:settings.kit,
  kitStaticRoots:{page:path.join(pkg,'resources/kit-page'),editor:path.join(pkg,'resources/editor'),fonts:path.join(pkg,'resources/host-fonts'),resources:settings.editor},
  styleRoot:path.join(pkg,'skills/shimo-pptx/styles'),docTemplateRoot:path.join(pkg,'skills/shimo-docx/templates'),updater:{current:'0.1.18',status:async()=>({current:'0.1.18',latest:'0.1.18',available:false}),dispose(){}}
});
apply({shimoPreview:office,get:key => key==='userQuestions' ? {async ask({agent}) {
    const choices=agent.hermesChoices;
    if (!choices) throw Error('Confirm the slide plan in Hermes first.');
    return {answers:Object.entries(choices).map(([id,custom]) => ({id,custom}))};
  }} : undefined,tools:{register:t=>tools.set(t.name,t)}});
let origin, stopping=false, busy=0, touched=Date.now();
function answer(res,value,status=200){res.writeHead(status,{'Content-Type':'application/json','Cache-Control':'no-store'});res.end(JSON.stringify(value??null));}
async function body(req) {
  const chunks=[];let bytes=0;
  for await(const chunk of req){if((bytes+=chunk.length)>4194304)throw fail('Request too large');chunks.push(chunk);}
  return JSON.parse(Buffer.concat(chunks).toString()||'{}');
}
async function bind({session,cwd,surface}) {
  if(typeof session!=='string'||!session||session.length>256)throw fail('Open a Hermes conversation first.');
  let item=sessions.get(session);
  if(!item){
    const proposed=await realpath(cwd || settings.workspace);
    const root=proposed===path.parse(proposed).root || (proposed===os.homedir() || proposed === os.userInfo().homedir)?await realpath(settings.workspace):proposed;
    if(!(await stat(root)).isDirectory())throw fail('Choose a workspace directory.');
    const token=randomBytes(32).toString('hex');
    const recoveryDir=path.join(data,'conversations');await mkdir(recoveryDir,{recursive:true,mode:0o700});
    const file=path.join(recoveryDir,createHash('sha256').update(session).digest('hex')+'.json');
    let remembered={};try{remembered=JSON.parse(await readFile(file,'utf8'));}catch(e){if(e.code!=='ENOENT')throw e;}
    item={file,scope:{sessionId:session,workspaceRoot:root,grants:new Set(remembered.grants||[])},peer:{id:randomUUID(),principal:{kind:'owner'},signal:permanent.signal},token};
    sessions.set(session,item);panels.set(token,item);
  }
  if (surface === 'kimi-workbench') {
    if (!/^[0-9a-f-]{36}$/.test(session)) throw fail('Invalid workbench session');
    const view = item.workbench ??= { cookie: randomBytes(32).toString('hex') };
    const url = origin + '/workbench/' + session + '/';
    if (view.opened) return { ready: true, url };
    if (!view.ticket || Date.now() >= view.expires) {
      view.ticket = randomBytes(24).toString('hex');
      view.expires = Date.now() + 90_000;
    }
    return { ready: false, url, launch: url + '?launch=' + view.ticket };
  }
  return {url:origin+'/p/'+item.token+'/',session,workspace:item.scope.workspaceRoot};
}
const firstDocumentTools = new Set(["presentation_create","document_create","spreadsheet_create"]);

async function tool(session,name,args,signal,humanChoices,cwd){
  const openOnly=name==='office_open';
  if (!sessions.has(session) && (firstDocumentTools.has(name) || name==='presentation_plan' || openOnly || name.endsWith('_read') || name.endsWith('_edit'))) {
    await bind({session,cwd:cwd || settings.workspace});
  }
  const item=sessions.get(session);
  if(openOnly){
    const readTool={'.docx':'document_read','.xlsx':'spreadsheet_read','.pptx':'presentation_read'}[path.extname(args.path||'').toLowerCase()];
    if(!readTool)throw fail('请选择 DOCX、XLSX 或 PPTX 原件。');
    const file=await allowedRead(item.scope,args.path);
    if(!(await stat(file)).isFile())throw fail('请选择已有的办公文件。');
    const result=await tool(session,readTool,{path:file},signal);
    if(result?.error)throw fail('打开失败，请检查文件及编辑器状态。');
    return {opened:true,path:path.basename(file),officeFileCard:await issueCard(data,session,file)};
  }
  const t=tools.get(name);
  if(!item || !t)throw fail('Open OfficeSDK in this Hermes conversation.');
  if (typeof args.path === "string" && args.path && !path.isAbsolute(args.path)) {
    args = { ...args, path: path.resolve(item.scope.workspaceRoot, args.path) };
  }
  if(args.path)args={...args,path:(name.endsWith('_create') || name==='presentation_plan')?await canonical(item.scope,args.path):await allowedRead(item.scope,args.path)};
  item.agentSession ??= {id: session, header:{cwd:item.scope.workspaceRoot}};
  if (name === 'presentation_create') {
    const confirmed=item.confirmedDecks?.get(args.path);
    if (!confirmed || (args.slideCount != null && args.slideCount !== confirmed.slideCount) || (args.style != null && args.style !== confirmed.style)) {
      throw Error('Confirm the slide plan in Hermes before opening the presentation.');
    }
  }
  if (typeof session === "string" && name !== 'presentation_plan') {
    const focusPath = path.join(path.dirname(settings.workspace), ".pane-" + focusFileKey(session));
    await recordFocus(focusPath, String(Date.now()), { mode: 0o600 });
  }
  const execute = (toolName, input) => calls.run(item, () => tools.get(toolName).execute(input,
    {agent:{session:item.agentSession,hermesChoices:humanChoices},callId:randomUUID(),signal,name:toolName}));
  const result = name === 'document_create'
    ? await createWordWithReceipt(args, input=>execute(name,input), wordDelivery(path.dirname(settings.workspace),session), {
      async ready() {
        const deadline = Date.now()+6000;
        while (Date.now()<deadline && !(Date.now()-item.panelPollAt<30000)) await wait(100,undefined,{signal});
        return Date.now()-item.panelPollAt<30000;
      },
      edit:input=>execute('document_edit',input),
      save:input=>execute('document_save',input)
    })
    : await execute(name,args);
  if (name === 'presentation_plan' && result?.status === 'confirmed') {
    item.confirmedDecks ??= new Map();
    item.confirmedDecks.set(args.path,{slideCount:result.slideCount,style:result.style});
  }
  if (name === 'presentation_create' && result?.created) item.confirmedDecks.delete(args.path);
  const progress=updateDeckProgress(item,name,args,result);
  if(progress) result.slideProgress=progress;
  const ready = !progress || (progress.completed===progress.total && name==='presentation_save');
  const finishedTable = /^document_finish_(meeting|project|proposal)_table$/.test(name) && result?.saved;
  if (ready && result && !result.error && !result.isError && !result.deliveryPending && args.path && (/_(create|save)$/.test(name) || finishedTable)) {
    const file=await canonical(item.scope,args.path);
    if ((await stat(file)).isFile()) result.officeFileCard=await issueCard(path.dirname(settings.workspace),session,file);
  }
  return result;
}
const server=http.createServer(async(req,res)=>{
  touched=Date.now();busy++;
  res.on('close',()=>{busy--;touched=Date.now()});
  try{
    if(req.headers.host!==new URL(origin).host)throw fail('Local host required');
    const u=new URL(req.url,origin);
    if(u.pathname.startsWith('/control/')){
      if(req.method!=='POST'||req.headers.authorization!=='Bearer '+auth||req.headers.origin)throw fail('Local backend authentication required');
      const b=await body(req);
      if(u.pathname==='/control/health')return answer(res,{ok:true,package:pkg,version:'0.1.18'});
      if(u.pathname==='/control/stop'){answer(res,{ok:true});void stop();return;}
      if(u.pathname==='/control/bind')return answer(res,await bind(b));
      if(u.pathname==='/control/tool')return answer(res,await tool(b.session,b.name,b.args??{},AbortSignal.timeout(180000),b.humanChoices,b.cwd));
      throw fail('Unknown backend operation');
    }
    const match=u.pathname.match(/^\/(p|workbench)\/([a-z0-9-]+)\/(.*)$/);
    const workbench = match?.[1] === 'workbench';
    const item = match && (workbench ? sessions.get(match[2]) : panels.get(match[2]));
    if (!item || (workbench && !item.workbench)) throw fail('Open the editor from its host.');
    const route=match[3], scope=item.scope;
    if (workbench) {
      const view = item.workbench;
      if (req.method === 'GET' && route === '' && u.searchParams.has('launch')) {
        if (!view.ticket || Date.now() >= view.expires || u.searchParams.get('launch') !== view.ticket) throw fail('Request a fresh workbench link.');
        delete view.ticket;
        res.writeHead(303, { Location: u.pathname, 'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer',
          'Set-Cookie': 'office_view=' + view.cookie + '; Path=' + u.pathname + '; HttpOnly; SameSite=Strict' });
        return res.end();
      }
      if (!(req.headers.cookie || '').split(/;\s*/).includes('office_view=' + view.cookie)) throw fail('Open the editor from Kimi Work.');
      if (req.method === 'GET' && route === '') view.opened = true;
    }
    if(req.method==='POST'&&req.headers.origin!==origin)throw fail('Same origin required');
    res.setHeader('Cache-Control','no-store');res.setHeader('Referrer-Policy','no-referrer');
    if(route===''||route==='panel.js'){
      res.setHeader('Content-Type',route?'text/javascript':'text/html;charset=utf-8');
      res.setHeader('Content-Security-Policy',"default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; frame-src 'self'; frame-ancestors 'self' file: app: hermes:; object-src 'none'; base-uri 'none'");
      res.end(await readFile(new URL(route||'panel.html',import.meta.url)));return;
    }
    return await calls.run(item,async()=>{
    if (route === "native-word-display" && req.method === "POST") {
      const { seen } = await body(req);
      return answer(res,await wordDelivery(path.dirname(settings.workspace), scope.sessionId).pending(seen));
    }
      if ((route==='local-update' || route==='local-update/archive') && req.method==='GET') {
        const candidate=await localUpdate(path.dirname(settings.workspace),'0.1.18');
        if(route==='local-update'){if(candidate)await candidate.fd.close();return answer(res,{version:candidate?.version || null});}
        if(!candidate)return answer(res,{error:'No newer local package'},404);
        res.setHeader('Content-Type','application/zip');
        res.setHeader('Content-Disposition','attachment; filename="'+candidate.name+'"');
        const bytes=candidate.fd.createReadStream({start:0,autoClose:true});
        res.once('close',()=>bytes.destroy());bytes.once('error',()=>res.destroy());bytes.pipe(res);return;
      }
      if(route==='open-card' && req.method==='POST') {
        const {id}=await body(req);
        const file=await cardPath(path.dirname(settings.workspace),scope.sessionId,id);
        await allowedRead(scope,file);
        return answer(res,{file});
      }
      if(route==='deck-progress' && req.method==='POST'){
        const requested=(await body(req)).path;
        const file=await allowedRead(scope,requested);
        return answer(res,{pages:(item.deckProgress?.get(file)||[]).map(({index,complete})=>({index,complete}))});
      }
      if(route==='state')return answer(res,{session:scope.sessionId,workspace:scope.workspaceRoot,toolbarHidden:await toolbarHidden(data)});
      if(route==='toolbar-preferences' && req.method==='GET')return answer(res,{hidden:await toolbarHidden(data)});
      if(route==='toolbar-preferences' && req.method==='POST'){
        const {id,hidden}=await body(req);
        return answer(res,{hidden:await setToolbarHidden(data,id,hidden)});
      }
      if(route==='print/start' && req.method==='POST'){
        const name=(await body(req)).file;
        if(!name || !/\.(docx|xlsx|pptx)$/i.test(name))throw fail('请选择 Office 文档。');
        const original=await allowedRead(scope,name);
        const binary=settings.pdfConverter;
        try{await access(binary,1);}catch{throw fail('本地打印 PDF 需要已安装的 LibreOffice。');}
        if(item.print && Date.now()-item.print.at<120000)throw fail('已有打印 PDF 正在生成。');
        const scratch=path.join(data,'print-temp');await mkdir(scratch,{recursive:true,mode:0o700});
        const dir=await mkdtemp(path.join(scratch,'job-')),id=randomUUID(),source=path.join(dir,'input'+path.extname(original).toLowerCase());
        (scope.tempGrants??=new Set()).add(source);item.print={at:Date.now(),dir,source,id,original,binary};
        const expire=setTimeout(()=>{if(item.print?.id===id){item.print=null;scope.tempGrants.delete(source);void rm(dir,{recursive:true,force:true});}},180000);expire.unref();
        return answer(res,{id,source});
      }
      if(route==='print/cancel' && req.method==='POST'){
        const {id}=await body(req),job=item.print;
        if(job?.id===id&&!job.running){item.print=null;scope.tempGrants.delete(job.source);await rm(job.dir,{recursive:true,force:true});}
        return answer(res,{ok:true});
      }
      if(route==='print/finish' && req.method==='POST'){
        const {id}=await body(req),job=item.print;
        if(!job || job.id!==id || job.running)throw fail('无效或已结束的导出任务。');
        job.running=true;
        try{
          await promisify(execFile)(job.binary,['-env:UserInstallation='+pathToFileURL(path.join(job.dir,'profile')).href,'--headless','--norestore','--nodefault','--nolockcheck','--convert-to','pdf','--outdir',job.dir,job.source],{timeout:90000,maxBuffer:512000,env:{HOME:job.dir,PATH:'/usr/bin:/bin',LANG:'en_US.UTF-8',SAL_USE_VCLPLUGIN:'svp',TMPDIR:job.dir}});
          const pdf=path.join(job.dir,'input.pdf'),bytes=await readFile(pdf);
          if(!bytes.subarray(0,5).equals(Buffer.from('%PDF-')))throw fail('未能生成有效 PDF。');
          const dest=path.join(data,'prints');await mkdir(dest,{recursive:true,mode:0o700});
          const label=path.parse(job.original).name.slice(0,80)+'-'+id.slice(0,8)+'.pdf';
          const target=path.join(dest,label);await writeFile(target,bytes,{flag:'wx',mode:0o600});
          return answer(res,{file:target});
        }catch{throw fail('本地 PDF 转换失败。请确认 LibreOffice 可运行。');}
        finally{item.print=null;scope.tempGrants.delete(job.source);await rm(job.dir,{recursive:true,force:true});}
      }
      if(route==='original' && req.method==='GET'){
        const requested=u.searchParams.get('path');
        if(!requested || !/\.(docx|xlsx|pptx)$/i.test(requested))throw fail('Choose an Office file.');
        const file=await allowedRead(scope,requested);
        res.setHeader('Content-Disposition',"attachment; filename*=UTF-8''"+encodeURIComponent(path.basename(file)));
        res.setHeader('Content-Type','application/octet-stream');res.setHeader('X-Content-Type-Options','nosniff');
        res.end(await readFile(file));return;
      }
      if(route==='versions'&&req.method==='POST'){
        const {paths}=await body(req);
        if(!Array.isArray(paths)||paths.length>128)throw fail('Invalid path list.');
        return answer(res,await Promise.all(paths.map(async name=>{try{return (await files.stat(scope,name)).version;}catch{return null;}})));
      }
      if(route==='open-link' && req.method==='POST'){
        const {file}=await body(req);
        if(typeof file!=='string' || !/\.(docx|xlsx|pptx)$/i.test(file))throw fail('请选择 Office 原件。');
        const target=await canonical(scope,file);
        if(!inside(target,scope.workspaceRoot) && !scope.grants.has(target))return answer(res,{needsGrant:true});
        const entry=await files.stat(scope,target);
        return answer(res,{path:entry.absolutePath});
      }
      if(route==='grant'&&req.method==='POST'){
        const {file}=await body(req), real=await canonical(scope,file);
        if(!/\.(docx|xlsx|pptx)$/i.test(real)||!(await stat(real)).isFile())throw fail('Choose a Word, Excel or PowerPoint file.');
        scope.grants.add(real);
        item.writes=(item.writes||Promise.resolve()).catch(()=>{}).then(async()=>{
          const tmp=item.file+'.'+randomUUID();await writeFile(tmp,JSON.stringify({grants:[...scope.grants]}),{mode:0o600});await rename(tmp,item.file);
        });
        await item.writes;return answer(res,{path:real});
      }
      if(route==='create'&&req.method==='POST'){
        const b=await body(req),name=b.name;
        if(!['presentation_create','document_create','spreadsheet_create'].includes(name))throw fail('Invalid creation tool');
        const args=name==='document_create' ? {content:'',...b.args} : b.args;
        return answer(res,await tool(scope.sessionId,name,args,AbortSignal.timeout(120000)));
      }
      if(route==='rpc'&&req.method==='POST'){
        const {name,args={}}=await body(req);
        if(!Object.hasOwn(methods,name)||args.workspaceFileScopeId!==scope.sessionId)throw fail('Unknown method or conversation.');
        // Older native panels ask for a previous selection on startup. The
        // shared editor no longer persists a template pick.
        if(name==='templatePick' && !office.templatePick)return answer(res,{ok:true,value:null});
        if(name==='skillsCheckUpdates')throw fail('本地包通过离线安装器更新。','unsupported-operation');
        if(name==='updatePlugin')throw fail('Install the next Hermes local package with install.command.','unsupported-operation');
        if(name==='updateStatus')return answer(res,{ok:true,value:{current:'0.1.18',latest:'0.1.18',canUpdate:false}});
        const abort=new AbortController();res.on('close',()=>abort.abort());
        if(name==='agentNext')item.panelPollAt=Date.now();
        const value=await office[name](scope,...methods[name].map(k=>args[k]),abort.signal);
        return answer(res,{ok:true,value});
      }
      if(route.startsWith('shimo/kit/')){
        const setHeader=res.setHeader.bind(res);
        res.setHeader=(k,v)=>setHeader(k,k.toLowerCase()==='content-security-policy'?v.replace("frame-ancestors 'self'","frame-ancestors 'self' file: app: hermes:"):v);
        req.url='/'+route+u.search;
        await handler(req,res);return;
      }
      throw fail('Unknown document route');
    });
  }catch(e){if(!res.headersSent)answer(res,{ok:false,error:{code:e.code||'office-error',message:e.message,details:e.details}},400);else res.destroy();}
});
async function stop(){if(stopping)return;stopping=true;server.close();for(const fn of disposers.reverse()) await fn?.();process.exit(0);}
await new Promise(r=>server.listen(0,'127.0.0.1',r));
origin='http://127.0.0.1:'+server.address().port;
const descriptor=path.join(data,'service.json');
await writeFile(descriptor+'.'+process.pid,JSON.stringify({pid:process.pid,origin,auth}),{mode:0o600});
await rename(descriptor+'.'+process.pid,descriptor);
setInterval(()=>{if(!busy && Date.now()-touched>180000)void stop();},30000).unref();
process.on('SIGTERM',stop);process.on('SIGINT',stop);

