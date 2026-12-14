import {verifyGeneratedSheet} from './workbook-cache.mjs';
import {runPython} from './python.mjs';
import {columnLetters} from '../vendor/packages/core/src/index.mjs';
import {workbookFontPoints} from './workbook-font.mjs';
import {createBlankOfficeFile,revealOriginal,copyFeedbackEmail} from './native-file-actions.mjs';
import { randomUUID as makeRuntimeId } from 'node:crypto';
const runtimeInstance = makeRuntimeId();
import { attachFloatingPictureBridge as installFloatingMedia } from './sheet-floating-media.mjs';
import { rememberView, previousView, yieldActiveView, canRetirePanel } from './views.mjs';
import fs from 'node:fs';
import path from 'node:path';
import {readCardPreview} from './card-preview.mjs';
import {titleIcons} from './suite-icons.mjs';
import {availableUpdate} from './plugin-update.mjs';
import {createServer} from 'node:http';
import {createHash,createHmac,randomUUID} from 'node:crypto';
import {data,workspace,port,origin,version,runtime,secret,confined,formats,templates,project,jsonFile,engineVersion,native} from './common.mjs';
import {KitDocuments,KitProcess,createKitHttpHandler} from '../vendor/packages/kit-host/src/index.mjs';
import {summarizeDeck,summarizeDocument,summarizeWorkbook,validateXlsxOps,validateSelectionRequest,selectionMessage,checkRewriteText,checkRewriteValues} from '../vendor/packages/core/src/index.mjs';
import {SelectionStore} from '../vendor/packages/dsh-adapter/src/host/selection.mjs';
import {ReviewStore} from '../vendor/packages/dsh-adapter/src/host/review-store.mjs';
import {tools,filePanelTools} from './tools.mjs';
import {handleMcp} from './mcp-api.mjs';
import {access,selectExact,allowOriginal,chooseCopy} from './grants.mjs';
const creation=native?await import('../bin/creation.mjs'):null;
const key=secret(), vendor=path.join(project,'vendor'), resources=path.join(vendor,'resources');
fs.mkdirSync(workspace,{recursive:true,mode:0o700});
const scope={sessionId:'workbuddy',workspaceRoot:fs.realpathSync(workspace)};
const kit=new KitProcess({binary:path.join(runtime.kit,process.platform === 'win32' ? 'offline-kit-runtime.exe' : 'offline-kit-runtime'),work:path.join(data,'kit-work')});
const docs=new KitDocuments({kit,exportRoot:path.join(data,'exports'),
 authorize:async(peer,scope,signal,r)=>{confined(r.path,{create:r.action==='save'&&!fs.existsSync(path.resolve(workspace,r.path))})},
 stat:async(scope,p)=>{const absolutePath=confined(p),s=fs.statSync(absolutePath);return {absolutePath,version:[s.ino,s.size,s.mtimeMs].join(':')}},
 writeAccess:async(scope,p)=>{try{const real=confined(p,{create:!fs.existsSync(p)});return real.startsWith(scope.workspaceRoot+path.sep)||access(real)?.write?'allowed':'denied'}catch{return 'denied'}}});

const queues=new Map();
function serial(id,fn){
 const after=(queues.get(id)??Promise.resolve()).then(fn);const tail=after.catch(()=>{});queues.set(id,tail);
 tail.finally(()=>{if(queues.get(id)===tail)queues.delete(id)});return after;
}
function atomic(file,body){const tmp=file+'.'+randomUUID();fs.writeFileSync(tmp,body,{mode:0o600});fs.renameSync(tmp,file)}
const reviews=new ReviewStore(path.join(data,'reviews'),{withFileLock:serial,writeFileAtomic:atomic});
const selection=new SelectionStore(),selectionOwner=new Map();
const handles=new Map(),mounts=new Map(),commands=new Map();
const ledger=path.join(data,'documents.json');
const saved=fs.existsSync(ledger)?JSON.parse(fs.readFileSync(ledger,'utf8')):{};
// The human-readable request number is unique across files and survives restarts.
let lastSelectionNumber=Object.values(saved).reduce((n,d)=>Math.max(n,d.lastSelectionNumber??0),0);
const notesFile=path.join(data,'release-seen.json');
const newNotes=()=>{try{return JSON.parse(fs.readFileSync(notesFile))!==version}catch{return true}};
const saveLedger=()=>atomic(ledger,JSON.stringify(saved));
const extOf=p=>path.extname(p).slice(1).toLowerCase();
function viewKey(file,mode){return createHmac('sha256',key).update(mode+'\0'+file).digest('hex')}
function handle(file,mode='edit'){
 const id=viewKey(file,mode);
 if(!saved[id]){saved[id]={file,mode};saveLedger()}
 if(!handles.has(id))handles.set(id,{id,...saved[id]});
 return handles.get(id);
}
function uiStateFile(id){return path.join(data,'ui-'+id+'.json')}
function editPermission(d){return native || d.generation ? 'always' : saved[d.id].permission || 'ask'}
function readUiState(d){
 const file=uiStateFile(d.id);
 let state;
 try{state=JSON.parse(fs.readFileSync(file,'utf8'))}catch(e){if(e.code==='ENOENT')return null;throw e}
 // Pre-upgrade previews were never written. Keep a recovery copy, without replaying old edits on open.
 if(native && state.candidates?.length){
   const recovery=file+'.before-direct-edits';
   if(!fs.existsSync(recovery))fs.copyFileSync(file,recovery,fs.constants.COPYFILE_EXCL);
   state.candidates=[];
 }
 return state;
}
function lookup(id){const s=Object.hasOwn(saved,id)&&saved[id];if(!s)throw Error('编辑会话失效。请重新打开文件。');return handle(s.file,s.mode)}
async function materialize(d) {
 const spec=saved[d.id].pendingCreate;
 if(!spec)return;
 confined(d.file,{create:true,ext:formats[spec.suite]});
 // Each creator uses COPYFILE_EXCL, including on retries after an interrupted mount.
 let generation={suite:spec.suite,outputArea:spec.args.outputArea};
 if(spec.suite==='presentation') generation=creation.createDeck(d.file,spec.args);
 else if(spec.suite==='document') await creation.createWord(d.file,spec.args);
 else creation.createSheet(d.file,spec.args);
 d.generation=generation;
 d.stage='第 1 步 · 创建原件';
 delete saved[d.id].pendingCreate;
 saveLedger();
}

function stage(m,label){
 if(!m.d.generation)return;
 m.d.stage=label;
 emit(m,'stage',{label});
}

const workspaceTabs=new Map();
function exposed(d){
 const url=origin+'/edit/'+d.id;
 const view={path:path.relative(fs.realpathSync(workspace),d.file),name:path.basename(d.file),editorUrl:url,launch:url};
 // Read-only and editable grants open the same file tab. Only the hash is public.
 if(native)view.panelStableId=createHash('sha256').update(origin+'/edit/'+viewKey(d.file,'edit')).digest('hex').slice(0,32);
 return view;
}
function fileCard(file,requestedPath,mode='edit'){
 const cardPath=path.isAbsolute(requestedPath)?file:path.relative(fs.realpathSync(workspace),file);
 const reader=handle(file,'view');
 return {fileName:path.basename(file),cardPath,cardMode:mode,cardDocument:handle(file,mode).id,size:fs.statSync(file).size,downloadUrl:origin+'/edit/'+reader.id+'/original',delivered:true,next:'这份文件已交付。交付其余成品后结束本轮，说明已经随卡片展示。'};
}
function connectedMount(d){
 const m=mounts.get(d?.mount);
 return m?.ready && m.stream && !m.stream.destroyed && !m.stream.writableEnded ? m : undefined;
}
function dom(d){const m=connectedMount(d);if(!m)throw Error('请先打开此文件的 OfficeSDK 卡片并等待编辑器就绪。');return m}
function emit(m,type,value){if(m?.stream&&!m.stream.destroyed)m.stream.write('data: '+JSON.stringify({type,...value})+'\n\n')}
function editor(m,op,args={},timeout=90000){
 if(!m.stream||m.stream.destroyed)throw Error('编辑器连接中断，请回到卡片后重试。');
 const id=randomUUID();return new Promise((resolve,reject)=>{
   const timer=setTimeout(()=>{commands.delete(id);reject(Object.assign(Error('编辑器未响应；请检查草稿后重试。'),{code:'EDITOR_TIMEOUT'}))},timeout);
   commands.set(id,{mount:m.view.id,finish(ok,v){clearTimeout(timer);commands.delete(id);ok?resolve(v):reject(Error(String(v)))}});
   emit(m,'command',{id,op,args});
 });
}
async function close(m){if(!m)return; m.ready=false; m.stream?.end();
 for(const c of commands.values())if(c.mount===m.view.id)c.finish(false,'编辑器已切换。');
 await docs.whenIdle(m.view.id);await docs.close(m.view.id,m.peer,{autosave:false});mounts.delete(m.view.id);
 if(m.d.mount===m.view.id)m.d.mount=null;
}
async function mount(d,{requestHandoff = false, mode='edit',take=false}){
 if(!d.file.startsWith(scope.workspaceRoot+path.sep)&&!access(d.file))return {grantRequired:true,path:d.file};
 await materialize(d);
 const old=mounts.get(d.mount);
 if(old?.stream && old.ready && !take){
   const claim=native && process.platform==='win32' && requestHandoff;
   const stream=old.stream;
   let detached=false;
   if(!docs.views.get(old.view.id)?.stale){
     try{await editor(old,'flush',{},claim?8000:90000)}
     catch(error){
       if(!claim || error.code!=='EDITOR_TIMEOUT')throw error;
       await docs.whenIdle(old.view.id);
       if((old.stream && old.stream!==stream) || !canRetirePanel(old,docs.views.get(old.view.id),Date.now()))
         throw Error('原编辑器尚未完成交接，请先检查并保存原页签，再重新打开。');
       // Only the abandoned view is released. Never overwrite the original or discard a Kit draft.
       detached=true;
       if(!stream.destroyed && !stream.writableEnded)stream.write('event: officesdk-yield\\ndata: {}\\n\\n');
     }
   }
   const savedReplay=native && !d.generation && !d.proposal && !currentState(old).unsaved;
   if(!requestHandoff && !savedReplay)throw Error('此文件已在另一张卡片中打开。可点击「接回编辑」切换到这里。');
   if(native && requestHandoff && currentState(old).unsaved)await save(old,undefined,false,true);
   if(!detached)await yieldActiveView(old.stream);
 }else if(old?.ready && old.stream && !docs.views.get(old.view.id)?.stale){
   await editor(old,'flush');
 }
 if(old && native && mode==='view' && old.view.mode==='edit' && (currentState(old).unsaved || d.generation || d.proposal))
   throw Error('请先完成写入、处理待审修改并保存，再切换阅读模式。');
 if(old)await close(old);
 const peer={id:randomUUID(),principal:'owner'},actualMode=d.mode==='view'?'view':mode;
 const view=await docs.open(scope,d.file,peer,{mode:actualMode});
if(!native) installFloatingMedia(docs);
 const m={d,view,peer,ready:false,stream:null};d.mount=view.id;mounts.set(view.id,m);
 return {id:view.id,generating:Boolean(d.generation),stage:d.stage,lastSaveKind:d.lastSaveKind,version,baseline:version,engine:engineVersion,newNotes:newNotes(),name:path.basename(d.file),external:!d.file.startsWith(scope.workspaceRoot+path.sep),canWrite:currentState(m).writer && (d.file.startsWith(scope.workspaceRoot+path.sep)||access(d.file)?.write===true),mode:view.mode,unsaved:view.unsaved,diskChanged:view.diskChanged,permission:editPermission(d),
  mayEdit:d.mode==='edit',entry:'/s/'+d.id+'/'+view.id+'/shimo/kit/static/page/index.html?view='+view.id+'&revision=1&lang=zh&parentOrigin='+encodeURIComponent(origin)};
}
async function serveCardPreview(req,res,d){
 const pending=saved[d.id]?.pendingCreate;
 if(pending && !fs.existsSync(d.file))return json(res,{stage:'正在创建文件',total:pending.args.slideCount,completed:0});
 // Recheck the original on every read, even when a thumbnail is cached.
 const file=confined(d.file);
 const stat=fs.statSync(file,{bigint:true});
 const g=d.generation;
 const m=mounts.get(d.mount);
 const live=Boolean(g?.previewRevision && m?.ready && m.stream);
 const visible=g?.done && g.slideOrder ? [0,1,2].filter(i=>g.done.includes(g.slideOrder[i])) : (g?.done && !g.done.length ? [] : null);
 const revision=[stat.dev,stat.ino,stat.size,stat.mtimeNs,g?d.mount:'saved',g?.previewRevision||0,visible?.join(',')].join('-');
 const etag='"'+revision+'"';
 res.setHeader('ETag',etag);
 if(req.headers['if-none-match']===etag){res.writeHead(304,{'Cache-Control':'no-store'});return res.end()}
 const snapshot=()=>live?serial(file,async()=>{
   if(m!==mounts.get(d.mount)||g!==d.generation||!m.stream)return {file};
   await editor(m,'flush');
   const copy=await docs.export(m.view.id,m.peer,{target:'download'});
   return {file:copy.file,temporary:true};
 }):Promise.resolve({file});
 const result=await readCardPreview(d.id+':'+revision,snapshot,visible);
 return json(res,{...result,stage:g?d.stage:undefined,...(g?.done?{completed:g.done.length,total:g.slideCount}:{})});
}
function currentState(m){return docs.view(m.view.id,m.peer)}
async function save(m,target,finish=false,automatic=false){
 if(m.d.proposal)throw Error('请先处理待审修改。');
 // Release the creation overlay and include any final editor changes in the original.
 const finished=Boolean(finish && !target && m.d.generation);
 if(finished)await editor(m,'documentUi',{endGeneration:true});
 await editor(m,'flush');
 if(target){const file=confined(target,{create:true,ext:extOf(m.d.file)});const r=await docs.export(m.view.id,m.peer,{target:{path:file}});return {savedAs:r.file}}
 if(finished && native && m.d.generation.suite==='spreadsheet'){
   await verifyGeneratedSheet({
     letters:columnLetters,
     inspect:()=>editor(m,'inspect',{immediate:true}),
     flush:()=>editor(m,'flush'),
     recalculate:()=>editor(m,'flush',{retryFormulaCache:true}),
     snapshot:()=>docs.export(m.view.id,m.peer,{target:'download'}),
     missing:async(file,checks)=>{
       const {stdout}=await runPython([path.join(project,'bin/card-preview.py'),file,'--missing-cache',JSON.stringify(checks)],
         {timeout:5000,maxBuffer:16384});
       return JSON.parse(stdout);
     }
   });
 }
 await docs.checkDisk(m.view.id,m.peer);const r=await docs.save(m.view.id,m.peer);if(finished)stage(m,'写入完成 · 已保存');
 m.d.lastSaveKind=automatic?'auto':'manual';emit(m,'saved',{automatic,finished,generationEnded:finished,points:finished?await workbookFontPoints(m.d.file):undefined});if(finished)m.d.generation=null;return r;
}
// Formula display values may recalculate while a review is on screen. Kit counts actual accepted edits.
function editStamp(m){const v=currentState(m);return [v.id,v.version,v.accepted].join(':')}
function assets(ops){
 if(!Array.isArray(ops)||!ops.length||ops.length>1000)throw Error('需要有效的 operations 数组。');
 let total=0;return ops.map(op=>{
   if(op.op!=='addImage')return op;
   const file=confined(op.path),size=fs.statSync(file).size;total+=size;if(size>10*1048576||total>50*1048576)throw Error('图片超出大小限制。');
   const bytes=fs.readFileSync(file),type=bytes.subarray(0,8).toString('hex')==='89504e470d0a1a0a'?'image/png':bytes[0]===255&&bytes[1]===216?'image/jpeg':null;
   if(!type)throw Error('需要 PNG 或 JPEG。');return {...op,imageBase64:bytes.toString('base64'),imageType:type};
 })
}
async function apply(m,p){
 await docs.checkDisk(m.view.id,m.peer);
 const g=m.d.generation;
 if(g?.done) p.payload.slideProgress={done:g.done,partial:g.partial};
 if(native && g)stage(m,'第 3 步 · 正在写入');
 if(native && !g && extOf(m.d.file)==='docx')p.payload.trackChanges=true;
 const result=await editor(m,p.op,p.payload);
 if(g && result.applied>0)g.previewRevision=(g.previewRevision||0)+1;
 if(g?.done && result.applied>0){
   if(!g.slideOrder||p.payload.ops?.some(op=>['moveSlide','addSlide','deleteSlide','duplicateSlide'].includes(op.op))){
     // Refresh page order even if the caller started writing without an initial read.
     try{g.slideOrder=(await editor(m,'inspect')).slides.map(slide=>slide.id)}catch{g.slideOrder=[]}
   }
   const touched=result.slideIds??[];
   const finished=new Set(p.payload.completedSlideIds??touched);
   g.done=[...new Set([...g.done,...touched.filter(id=>finished.has(id))])];
   g.partial=[...new Set([...g.partial,...touched])].filter(id=>!g.done.includes(id));
   result.progress={completed:g.done.length,total:g.slideCount};
   emit(m,'progress',result.progress);
 }
 return {...result,editId:p.payload.editId,unsaved:true};
}
async function tool(name,a){
 if(name==='_shutdown'){
   if([...mounts.values()].some(m=>(m.stream&&!m.stream.destroyed&&!m.stream.writableEnded)||currentState(m).unsaved))throw Error('请先关闭 OfficeSDK 编辑页面再卸载。');
   setTimeout(()=>stop(),50);return {stopping:true}
 }
 if(native && name==='office_workspace_tabs'){
   if(typeof a.session!=='string'||!a.session.length||a.session.length>180||!['open','close','list','target'].includes(a.action))throw Error('工作区页签参数无效。');
   const sessionKey=viewKey(a.session,'panel-route');
   if(a.action==='target'){
     const doc=lookup(a.document);
     const panelTool=saved[doc.id].panelRoutes?.[sessionKey];
     if(filePanelTools.has(panelTool))return {target:{name:panelTool,arguments:{path:doc.file,resumeDocument:doc.id}}};
     return {target:{name:'office_editor_view',arguments:{document:doc.id}}};
   }
   const tabs=workspaceTabs.get(a.session) ?? new Set();
   let activate=false;
   if(a.action==='open'){
     const doc=lookup(a.document);
     tabs.add(doc.id);
     // Claim this once for the initiating panel, never for chat history or a resumed tab.
     if(doc.activateNewSheet && (doc.generation || saved[doc.id].pendingCreate)){
       activate=true;delete doc.activateNewSheet;
     }
     if(filePanelTools.has(a.panelTool)){
       const routes=saved[doc.id].panelRoutes??={};
       if(routes[sessionKey]!==a.panelTool){routes[sessionKey]=a.panelTool;saveLedger()}
     }
   }
   if(a.action==='close'){
     const d=lookup(a.document);
     if(!tabs.has(d.id))throw Error('此页签已关闭。');
     const m=connectedMount(d);
     if(m)await editor(m,'flush');
     if((m && currentState(m).unsaved)||d.generation)throw Error('请先完成编辑并保存，再关闭这个页签。');
     tabs.delete(d.id);
   }
   if(tabs.size)workspaceTabs.set(a.session,tabs);else workspaceTabs.delete(a.session);
   return {...(activate && {activate:true}),tabs:[...tabs].map(id=>{
     const doc=lookup(id), live=mounts.get(doc.mount);
     return {id,name:path.basename(doc.file),dirty:Boolean(live&&currentState(live).unsaved)};
   })};
 }
 if(native && name==='office_claim_launch'){
   // Replaying a delivery card from an older chat must not open a panel on its own.
   return {open:false};
 }
 if(native && name==='office_card_reveal')return revealOriginal(lookup(a.document).file);
 if(native && name==='office_editor_view'){
   if(typeof a.document!=='string'||!/^[0-9a-f]{64}$/.test(a.document))throw Error('文件卡无效。');
   return {...exposed(lookup(a.document)),focus:a.focus===true};
 }
 if(native && filePanelTools.has(name) && Object.hasOwn(a,'resumeDocument')){
   if(typeof a.resumeDocument!=='string'||!/^[0-9a-f]{64}$/.test(a.resumeDocument))throw Error('文件卡无效。');
   const d=lookup(a.resumeDocument);
   if(typeof a.path!=='string'||path.resolve(workspace,a.path)!==d.file)throw Error('文件页签与原件不匹配。');
   if(name!=='office_open' && formats[name.split('_')[0]]!==extOf(d.file))throw Error('文件类型与页签不匹配。');
   return {...exposed(d),focus:a.focus===true};
 }
 if(name==='office_status')return {version,baseline:version,engine:engineVersion,workspace:native?'~/Documents/OfficeSDK WorkBuddy':workspace,skills:jsonFile('vendor/capabilities.json').skills};
 if(name==='presentation_suggest_styles') return {styles:creation?.choices??[jsonFile('vendor/skills/shimo-pptx/styles/default/style.json').meta]};
 if(name==='presentation_plan' && native) return creation.plan(a);
 if(native && name==='office_selection' && (a.reference || typeof a.instruction==='string')){
   let record;
   if(a.reference){
     const match=/^officesdk-selection:\/\/document\/([a-f0-9]{64})\/(sel-[a-f0-9]{8})$/.exec(a.reference);
     if(!match)throw Error('选区引用无效。');
     record=selection.get(match[1],match[2]);
   }else{
     const matches=[];
     for(const d of handles.values()){
       if(![path.basename(d.file),d.file,path.relative(workspace,d.file)].includes(a.path))continue;
       for(const s of selection.sweep(d.id).values())if(s.request.instruction===a.instruction)matches.push(s);
     }
     if(matches.length!==1)throw Error('无法唯一定位这次提交，请使用消息所附选区引用。');
     record=matches[0];
   }
   if(record.state!=='pending')throw Error('这次选区已处理或取消。');
   return {id:record.id,name:record.name,...record.request};
 }
 if(native && name==='office_selection' && a.number!==undefined){
   if(!Number.isSafeInteger(a.number)||a.number<1)throw Error('请使用消息中的局部修改序号。');
   for(const d of handles.values()){
     if(a.path!==path.basename(d.file) && a.path!==d.file && a.path!==path.relative(workspace,d.file))continue;
     for(const s of selection.sweep(d.id).values()){
       if(s.number!==a.number)continue;
       if(s.state!=='pending')throw Error('这次局部修改已处理或取消。');
       return {id:s.id,...s.request};
     }
   }
   throw Error('这次局部修改已过期，请回到原文重新选择。');
 }
 if(name==='selection_rewrite'){
   const d=selectionOwner.get(a.selection);if(!d)throw Error('此选区已过期。');
   return serial(d.file,async()=>{const m=dom(d);
    if(!currentState(m).writer)throw Error('当前文档为只读。');
    const record=selection.get(d.id,a.selection);
    const {kind,anchor}=record.request;
    if(kind==='xlsx'?a.text!==undefined:a.values!==undefined)throw Error('替换内容与选区类型不符。');
    const replacement=kind==='xlsx'?{values:checkRewriteValues(a.values,anchor)}:{text:checkRewriteText(a.text)};
    if(native)await docs.checkDisk(m.view.id,m.peer);
    const s=selection.take(d.id,a.selection);
    try{const result=await editor(m,'rewrite',{...s.request,id:s.id,...replacement});selection.set(d.id,s.id,'used');return result}
    catch(e){selection.set(d.id,s.id,'stale');throw e}});
 }
 const [suite,op]=name.split('_'),create=op==='create',ext=formats[suite];
 if(name==='office_open'&&typeof a.path==='string'&&path.isAbsolute(a.path)){
   const requested=path.resolve(a.path);if(!requested.startsWith(scope.workspaceRoot+path.sep)&&!access(requested)){
     if(!templates[extOf(requested)])throw Error('仅接受 Office 文件。');
     return {...exposed(handle(requested,a.mode==='view'?'view':'edit')),permission:'awaitingUserFileSelection'};
   }
 }
 const mayBePending=native && (op==='read'||op==='edit') && typeof a.path==='string' && !fs.existsSync(path.resolve(workspace,a.path));
 const file=confined(a.path,{create:create||mayBePending,ext});if(!templates[extOf(file)])throw Error('仅接受 DOCX、XLSX、PPTX。');
 let confirmed;
 if(native && create && suite==='presentation'){
   confirmed=creation.confirmedPlan(file,a);
 }
 // A previous task can leave a ready mount after its event stream disconnects.
 // Read from a connected editor, including a read-only card for the same file.
 const mode=a.mode==='view'?'view':'edit';
 const id=viewKey(file,mode);
 const canRead=op==='read'||name==='office_selection';
 const readerId=canRead && viewKey(file,'view');
 const liveMount=()=>connectedMount(handles.get(id))||(canRead && connectedMount(handles.get(readerId)));
 if(native && (op==='read'||op==='edit') && (handles.has(id)||handles.has(readerId)) && !liveMount()){
   // Windows may still be starting the native editor when the model sends its first write.
   const deadline=Date.now()+(process.platform==='win32'?45000:24000);
   while(!liveMount() && Date.now()<deadline) await new Promise(resolve=>setTimeout(resolve,125));
 }
 return serial(file,async()=>{
  const d=handle(file,mode);
  if(name==='office_open')return exposed(d);
  if(name==='office_file_card' && native){
    const paths=a.replyPaths??[a.path];
    if(!Array.isArray(paths)||!paths.length)throw Error('请传入本轮交付的全部文件。');
    const outputs=new Set(paths.map(p=>confined(p)));
    if(!outputs.has(file)||(a.replyFileCount!==undefined&&outputs.size!==a.replyFileCount))
      throw Error('replyPaths 应包含本轮所有成品，与 replyFileCount 数量一致。');
    for(const output of outputs){
      if(!templates[extOf(output)])throw Error('仅支持交付 DOCX、XLSX、PPTX。');
      const writerId=viewKey(output,'edit'), writer=handles.get(writerId), active=writer && connectedMount(writer);
      if(writer?.generation || writer?.proposal || saved[writerId]?.pendingCreate || (active && currentState(active).unsaved))
        throw Error('请先完成编辑并保存本轮所有原件，再交付文件卡。');
    }
    return fileCard(file,a.path,d.mode);
  }
  if(create){
    if(native){
      if(fs.existsSync(file)){
        if(d.generation && d.generation.suite===suite) return {...exposed(d),created:true};
        throw Error('文件已存在。请选择新文件名，或用 office_open 打开原件。');
      }
      const args=confirmed??a;
      const template=ext==='docx'?creation.selectWordTemplate(file,args):undefined;
      if(ext==='xlsx' && args.template && args.template!=='blank') throw Error('未知工作簿模板。');
      const spec={suite,args};
      const previous=saved[d.id].pendingCreate;
      if(previous && JSON.stringify(previous)!==JSON.stringify(spec)) throw Error('该文件已有待打开的创建请求。请选择新文件名。');
      if(suite==='spreadsheet' && !previous)d.activateNewSheet=true;
      saved[d.id].pendingCreate=spec;
      saveLedger();
      return {...exposed(d),status:'opening',...(template && {template}),...confirmed};
    }
    if(a.template && a.template!==({docx:'gongwen',xlsx:'blank'})[ext] || a.style&&a.style!=='default')throw Error('未知模板或样式。');
    if(ext==='pptx'&&(!Number.isInteger(a.slideCount)||a.slideCount<1||a.slideCount>100))throw Error('页数应为 1 到 100。');
    fs.copyFileSync(path.join(vendor,templates[ext]),file,fs.constants.COPYFILE_EXCL);
    d.generation={suite,slideCount:a.slideCount,slideLayouts:a.slideLayouts,outputArea:a.outputArea};return {...exposed(d),created:true};
  }
  const m=liveMount() || dom(d);
  if(name==='office_selection')return {path:a.path,selection:await editor(m,'readSelection'),request:d.lastSelection??null};
  if(name==='office_save_as')return save(m,a.target);
  if(op==='read'){
    const raw=await editor(m,'inspect',a.editTarget?{editTarget:a.editTarget}:(native && ext==='xlsx' && d.generation?{immediate:true}:{})),field={docx:'document',xlsx:'workbook',pptx:'deck'}[ext];
    const summary=({docx:summarizeDocument,xlsx:summarizeWorkbook,pptx:summarizeDeck})[ext](raw);
    if(ext==='pptx' && d.generation)d.generation.slideOrder=summary.slides.map(slide=>slide.id);
    if(a.editTarget&&ext==='docx'){const i=a.editTarget.paragraph;summary.paragraphs=summary.paragraphs.filter(p=>p.index===i);summary.readToken=a.editTarget.readToken}
    return {path:a.path,format:ext,unsaved:currentState(m).unsaved,[field]:summary};
  }
  if(!currentState(m).writer)throw Error('当前文档为只读。');
  if(op==='save'){
    const result=await save(m,undefined,true);
    if(!native)return result;
    return {saved:result.saved,version:result.version,fileName:path.basename(file),next:'整项任务完成并保存所有原件后，逐份调用 office_file_card。'};
  }
  if(op==='undo')return editor(m,'undo',{editId:a.editId});
  if(op!=='edit')throw Error('未知工具。');
  if(d.proposal)throw Error('此文档仍有一项待审修改。');
  const editId=randomUUID(),ops=assets(a.operations);
  const p={op:'apply',summary:String(a.summary||'局部修改'),payload:{ops,editId,readToken:a.readToken,completedSlideIds:a.completedSlideIds}};
  if(editPermission(d)!=='always'){
    await editor(m,'flush');
    if(ext==='xlsx'){
      const book=await editor(m,'inspect'),plan=validateXlsxOps(ops,book);
      p.payload.ops=ops.map((op,i)=>op.sheet===undefined&&plan.steps[i]?.sheet?{...op,sheet:plan.steps[i].sheet}:op);
    }
    p.before=editStamp(m);d.proposal=p;emit(m,'proposal',{summary:p.summary,ops:ops.map(o=>o.op)});
    return {pendingReview:true,editId,summary:p.summary};
  }
  return apply(m,p);
 });
}
async function interact(d,m,action,a){
 if(action==='state' && typeof a.clientDirty==='boolean')m.clientDirty=a.clientDirty;
 if(action==='clientDirty'){m.clientDirty=true;m.lastContact=Date.now();return {}}
 m.lastContact=Date.now();
 if(action==='reply'){
   const c=commands.get(a.id);if(c?.mount===m.view.id)c.finish(a.ok===true,a.ok?a.result:a.message);return {};
 }
 if(action==='ready'){if(d.proposal)emit(m,'proposal',{summary:d.proposal.summary,ops:d.proposal.payload.ops.map(o=>o.op)});
   if(d.generation&&!d.generation.prepared){const g=d.generation;
     if(g.suite==='presentation' && g.fixed)await editor(m,'documentUi',{beginCreation:{outputArea:'page'}});
     else if(g.suite==='presentation')await editor(m,'apply',{prepareSlideCount:g.slideCount,slideLayouts:g.slideLayouts});
     else await editor(m,'documentUi',{beginCreation:{outputArea:g.outputArea??(g.suite==='document'?'page':'sheet')}});
     g.prepared=true;
   }
   m.ready=true;
   if(native && d.generation && (!d.stage || d.stage.startsWith('第 1 步')))stage(m,'第 2 步 · 准备写入');
   return {state:readUiState(d),permission:editPermission(d),progress:d.generation?.done?{completed:d.generation.done.length,total:d.generation.slideCount}:null};}
 if(action==='state'){const v=currentState(m);let conflict=v.diskChanged;try{await docs.checkDisk(v.id,m.peer)}catch(e){if(e.code!=='source-changed')throw e;conflict=true}
   return {dirty:v.unsaved,conflict,mode:v.writer?'edit':'view',generating:Boolean(d.generation)}}
 if(action==='draftState'){if(currentState(m).writer && a.value && typeof a.value==='object')atomic(uiStateFile(d.id),JSON.stringify(a.value));return {}}
 if(action==='selection'){
   let r=a.request;
   if(r.kind==='region-batch'&&r.references?.length===1)r={...r.references[0],instruction:r.instruction};
   if(!currentState(m).writer)throw Error('当前文档为只读。');
   const request=validateSelectionRequest(r);
   if(request.kind!==extOf(d.file))throw Error('选区类型与当前文件不符。');
   if(!native && request.kind==='pptx')throw Error('此基线不提供 PPT 选区改写。');
   const s=selection.create(d.id,{path:d.file,realPath:d.file,name:path.basename(d.file),request});selectionOwner.set(s.id,d);
   d.lastSelection={id:s.id,kind:request.kind,anchor:request.anchor,message:selectionMessage(s)};
   if(!native)return d.lastSelection;
   s.number=++lastSelectionNumber;
   saved[d.id].lastSelectionNumber=s.number;saveLedger();
   return {id:s.id,message:'正在编辑 '+s.name+'\n'+request.instruction,
     content:[{type:'text',text:'正在编辑 '},
       {type:'resource_link',uri:'officesdk-selection://document/'+d.id+'/'+s.id,name:s.name,mimeType:'application/json'},
       {type:'text',text:'\n'+request.instruction}]};
 }
 if(action==='ackNotes'){atomic(notesFile,JSON.stringify(version));return {}}
 if(action==='selectionState'){selection.report(d.id,a.id,a.state);return {}}
 return serial(d.file,async()=>{
   if(action==='close'){await editor(m,'flush');await close(m);return {}}
   if(action==='new'){
     const result=await createBlankOfficeFile(a.format,{folder:scope.workspaceRoot,templateDir:path.join(vendor,'templates'),
       wordTemplate:path.join(vendor,'skills/shimo-docx/templates/blank.docx')});
     const next=handle(result.path,'edit');
     return {...result,document:next.id};
   }
   if(action==='reveal')return revealOriginal(d.file);
   if(action==='copyFeedbackEmail')return copyFeedbackEmail();
   if(action==='save')return save(m,undefined,false,a.automatic===true);
   if(action==='allowWrite'){if(d.mode!=='edit'||!currentState(m).writer)throw Error('只读。');return allowOriginal(d.file)}
   if(action==='chooseCopy'){const target=await chooseCopy(path.basename(d.file,path.extname(d.file))+'-副本'+path.extname(d.file));return save(m,target)}
   if(action==='saveAs')return save(m,path.resolve(path.dirname(d.file),a.target));
   if(action==='download'){await editor(m,'flush');return docs.exportDownload(m.view.id,m.peer)}
   if(action==='permission'){if(!currentState(m).writer)throw Error('只读。');if(native)return {permission:'always'};saved[d.id].permission=a.value==='always'?'always':'ask';d.generation=null;saveLedger();return {}}
   if(action==='review'){const p=d.proposal;if(!p)throw Error('没有待审修改。');if(a.accept!==true){d.proposal=null;return {declined:true}}
     await editor(m,'flush');if(editStamp(m)!==p.before){d.proposal=null;throw Error('提交后内容已变化，请重新读取并生成修改。')}
     const result=await apply(m,p);d.proposal=null;return result;
   }
   
    if(action==='disk'){await docs.resolveDiskChange(m.view.id,m.peer,{useDisk:true});return {}}
   throw Error('未知编辑器操作。');
 });
}
const body=async req=>{const chunks=[];let len=0;for await(const b of req){len+=b.length;if(len>12*1048576)throw Error('请求过大。');chunks.push(b)}return JSON.parse(Buffer.concat(chunks).toString()||'{}')};
const json=(res,v,status=200)=>{res.writeHead(status,{'content-type':'application/json;charset=utf-8','cache-control':'no-store'});res.end(JSON.stringify(v))};
const replyDirectory=path.join(data,'card-replies');
function replyFileCount(group,document,register=false){
 if(typeof group!=='string'||!/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(group))return 0;
 const file=path.join(replyDirectory,group+'.json');
 const ids=fs.existsSync(file)?JSON.parse(fs.readFileSync(file,'utf8')):[];
 if(register&&!ids.includes(document)){
   fs.mkdirSync(replyDirectory,{mode:0o700,recursive:true});
   ids.push(document);atomic(file,JSON.stringify(ids));
 }
 return ids.includes(document)?ids.length:0;
}
async function dispatch(name,args){
 if(name!=='_shutdown'&&!tools.some(t=>t.name===name))throw Error('未知工具。');
 const result=await tool(name,args||{});
 
 if(native && tools.find(t=>t.name===name)?._meta?.workbuddy?.ui?.launchSurface==='inline'){
   const id=result.launch?new URL(result.launch).pathname.split('/').pop():result.cardDocument;
   const count=replyFileCount(args?.replyId,id,true);
   result.cardGroup=count?args.replyId:undefined;
   result.cardCount=Math.max(count,Number.isSafeInteger(args?.replyFileCount)?args.replyFileCount:new Set(args?.replyPaths??[args.path]).size);
 }
 return result;
}
const httpCredential=createHmac('sha256',key).update('workbuddy-mcp-http-v1').digest('hex');
async function serveMcp(req,res){
 if(req.headers.origin || req.headers.authorization!=='Bearer '+httpCredential)return json(res,{error:'Forbidden'},403);
 if(req.method!=='POST'){res.writeHead(405,{Allow:'POST'});res.end();return}
 if(!req.headers['content-type']?.startsWith('application/json'))return json(res,{error:'Expected application/json'},415);
 const m=await body(req);
 if(m?.jsonrpc!=='2.0'||typeof m.method!=='string')return json(res,{jsonrpc:'2.0',id:null,error:{code:-32600,message:'Invalid request'}},400);
 if(m.id===undefined){res.writeHead(202);res.end();return}
 try{return json(res,{jsonrpc:'2.0',id:m.id,result:await handleMcp(m,dispatch)})}
 catch(e){return json(res,{jsonrpc:'2.0',id:m.id,error:{code:e.code??-32602,message:e.message}})}
}
function html(res,file,initialStage='',format,documentId){
 res.writeHead(200,{'content-type':'text/html;charset=utf-8','cache-control':'no-store','referrer-policy':'no-referrer','x-content-type-options':'nosniff'});
 let page=fs.readFileSync(path.join(project,'web',file),'utf8');
 if(file==='panel.html'){
   const toolbar=fs.readFileSync(path.join(project,'web',native?'native-toolbar.html':'legacy-toolbar.html'),'utf8');
   page=page.replace('<!--toolbar-->',()=>toolbar.replace('<!--suite-icon-->',titleIcons[format]||''));
   if(native)page=page.replace('/* import-change-rail */',()=>`import {createChangeRail} from "/edit/${documentId}/change-rail.js";`);
 }
 res.end(page.replace('<!--initial-stage-->',initialStage));
}
const server=createServer(async(req,res)=>{
 res.setHeader('X-WorkBuddy-Instance',runtimeInstance);
 try{
   if(req.headers.host!=='127.0.0.1:'+port)return json(res,{error:'Host rejected'},403);
   const u=new URL(req.url,origin),[,route,id,view,command]=u.pathname.split('/');
   if(native && u.pathname==='/mcp')return await serveMcp(req,res);
   if(route==='rpc'){
    if(req.method!=='POST'||req.headers.authorization!=='Bearer '+key||req.headers.origin)return json(res,{error:'Forbidden'},403);
    const {tool:name,args}=await body(req);return json(res,await dispatch(name,args));
   }
   if(!['edit','api','s'].includes(route)||!Object.hasOwn(saved,id))return json(res,{error:'Not found'},404);
   const d=lookup(id);
   if(native && route==='edit' && req.method==='GET'){
     if(view==='change-rail.js'){
       res.writeHead(200,{'content-type':'text/javascript; charset=utf-8','cache-control':'no-store','x-content-type-options':'nosniff'});
       return res.end(fs.readFileSync(path.join(project,'web/change-rail.js')));
     }
     if(view==='card-count')return json(res,{count:replyFileCount(u.searchParams.get('reply'),id)});
     if(view==='card')return html(res,'card-preview.html');
     if(view==='card-data')return serveCardPreview(req,res,d).catch(()=>json(res,{unavailable:true}));
   }
   if(route==='edit'&&!view&&req.method==='GET')return html(res,'panel.html',saved[d.id].pendingCreate?'第 1 步 · 创建原件':'',extOf(d.file),d.id);
   if(req.method!=='GET'&&req.method!=='HEAD'&&req.headers.origin!==origin){
     const proof=req.headers['x-officesdk-view']===id;
     const local=req.headers['sec-fetch-site']==='same-origin';
     if(req.headers.origin || (!proof&&!local))return json(res,{error:'Origin rejected'},403);
     req.headers.origin=origin;
   }
   if(route==='api'&&view==='grant'&&req.method==='POST')return json(res,await selectExact(d.file));
   if(native && route==='edit' && view==='update' && req.method==='GET'){
     const update=await availableUpdate(process.env.OFFICESDK_WORKBUDDY_RELEASES,version);
     if(!command || command!==update?.version){
       await update?.file.close();
       return json(res,command?{error:'该版本已不可下载。'}:{version:update?.version||null},command?404:200);
     }
     res.writeHead(200,{'content-type':'application/zip','content-disposition':'attachment; filename="'+update.name+'"','cache-control':'no-store'});
     const stream=update.file.createReadStream({start:0});res.on('close',()=>stream.destroy());stream.on('error',()=>res.destroy()).pipe(res);return;
   }
   if(route==='edit'&&view==='original'&&req.method==='GET'){const p=confined(d.file);res.writeHead(200,{'content-type':'application/octet-stream','content-disposition':"attachment; filename*=UTF-8''"+encodeURIComponent(path.basename(p)),'referrer-policy':'no-referrer'});fs.createReadStream(p).on('error',()=>res.destroy()).pipe(res);return}
   if(route==='api'&&view==='mount'&&req.method==='POST'){const args=await body(req);return json(res,await serial(d.file,()=>mount(d,args)))}
   const m=mounts.get(view);if(!m||m.d!==d)return json(res,{error:'编辑器已关闭，请重新连接。'},409);
   if(route==='s'){
    req.url=req.url.slice(('/s/'+id+'/'+view).length);
    if(req.url.startsWith('/shimo/kit/v/')&&!req.url.startsWith('/shimo/kit/v/'+view+'/'))return json(res,{error:'Wrong view'},403);
    // A nested WorkBuddy card has additional ancestor origins. Only this document-capability route serves its frame.
    const set=res.setHeader.bind(res);res.setHeader=(k,v)=>set(k,k==='Content-Security-Policy'?v.replace("; frame-ancestors 'self'",''):v);
    const h=createKitHttpHandler({documents:docs,admit:()=>({peer:m.peer}),allowedOrigin:o=>o===origin,reviews,
     staticRoots:{page:path.join(resources,'kit-page'),editor:path.join(resources,'editor'),resources:runtime.editor,fonts:path.join(resources,'host-fonts')},
     meta:v=>({v:1,id:v.id,suite:v.suite,mode:v.writer?'edit':'view',name:path.basename(v.path),diskChanged:v.diskChanged,user:{uid:'local:workbuddy',name:'我'}})});
    if(await h(req,res))return;
   }
   if(route==='api'&&command==='events'&&req.method==='GET'){
    res.writeHead(200,{'Content-Type':'text/event-stream','Cache-Control':'no-store'});res.write(': open\n\n');m.stream=rememberView(m,res);
    const timer=setInterval(()=>res.write(': ping\n\n'),12000);
    res.on('close',()=>{clearInterval(timer);if(m.stream===res)m.stream=previousView(m)});return;
   }
   if(route==='api'&&req.method==='POST')return json(res,await interact(d,m,command,await body(req)));
   return json(res,{error:'Not found'},404);
 }catch(e){if(!res.headersSent)json(res,{error:e.message},400);else res.end()}
});
let stopping=false;
async function stop(){
 if(stopping)return;stopping=true;server.close();
 for(const m of [...mounts.values()])await close(m).catch(()=>{});
 await docs.dispose();process.exit(0);
}
server.on('error',e=>{console.error(e.code);process.exit(1)});
server.listen(port,'127.0.0.1');process.on('SIGTERM',stop);process.on('SIGINT',stop);
