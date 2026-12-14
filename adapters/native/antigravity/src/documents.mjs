import os from 'node:os';
import {fileZoomPreference} from '../../../../packages/workspace/stored-zoom.mjs';
import {workbookFontPoints} from '../../../../packages/workspace/workbook-font.mjs';
import fs from 'node:fs/promises';
import {constants} from 'node:fs';
import path from 'node:path';
import {randomUUID,createHash} from 'node:crypto';
import {KitDocuments,KitProcess,createKitHttpHandler} from '@baseline/kit-host/src/index.mjs';
import {wordTemplate,pptTemplate} from '@baseline/dsh-adapter/src/host/template-match.mjs';
import {summarizeDocument} from '@baseline/core/src/agent/docx.mjs';
import {summarizeWorkbook} from '@baseline/core/src/agent/xlsx.mjs';
import {summarizeDeck} from '@baseline/core/src/agent/pptx.mjs';

export const extensions=['.docx','.xlsx','.pptx'];
export const styles=['default','slide-000','slide-002','slide-008'];
export function suggestStyle(intent,filename,count){
  return pptTemplate(intent,filename,styles.map(id=>({id,terms:[],count:id==='slide-000'?1:undefined})),count)||'default';
}
export const wordStyles=['blank','gongwen','meeting-minutes','weekly-report','formal-letter','project-plan','project-proposal','product-requirements'];
export const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function target(root,input,allowed=extensions){
  if(typeof input!=='string'||!input.trim()||input.includes('\0')||!allowed.includes(path.extname(input).toLowerCase()))throw Error('请选择支持的文件格式');
  const file=path.resolve(root,input), parent=await fs.realpath(path.dirname(file));
  if(parent!==root&&!parent.startsWith(root+path.sep))throw Error('此文件位于当前办公目录之外。可在 Antigravity 文件列表直接打开原件。');
  const real=path.join(parent,path.basename(file));
  const st=await fs.lstat(real).catch(e=>{if(e.code!=='ENOENT')throw e});
  if(st&&!st.isFile())throw Error('只支持普通文件');
  return real;
}
export async function mount(s,{data,plugin,origin,blob,writable=true,count,style}){
  let file;
  let creationArea;
  if(s.hostFile){
    if(typeof blob!=='string'||blob.length>13981016)throw Error('宿主文件上限为 10 MiB');
    const bytes=Buffer.from(blob,'base64');
    if(bytes.length>10*1024*1024||bytes.toString('base64')!==blob)throw Error('无效的宿主文件');
    const dir=path.join(data,'host-files',s.session);
    await fs.mkdir(dir,{recursive:true,mode:0o700});
    file=path.join(dir,s.name);
    if(s.imported){
      if(!bytes.equals(await fs.readFile(file)))throw Error('宿主原件已变化，请关闭文件页并重新打开');
    }else{await fs.writeFile(file,bytes,{mode:0o600,flag:'wx'});s.imported=true}
  }else{
    file=await target(s.workspace,s.input);
    if(s.create&&!s.created){
      const ext=path.extname(file).toLowerCase();
      let template='blank.xlsx';
      if(ext==='.docx'){
        const genre=s.wordStyle||wordTemplate(s.intent,file,wordStyles);
        template='word/'+genre+'.docx';
        s.wordMode=({'project-plan':'project','meeting-minutes':'meeting','project-proposal':'proposal','formal-letter':'letter','weekly-report':'template','product-requirements':'template'})[genre];
        creationArea=s.wordMode?undefined:'page';
      }
      if(ext==='.xlsx')creationArea='sheet';
      if(ext==='.pptx'){
        if(s.designMode!=='template')style='default';
        if(!Number.isInteger(count)||count<1||count>30||!styles.includes(style))throw Error('请先确认页数和风格');
        if(style==='slide-000'&&count!==1)throw Error('空白演示原版为一页，请调整页数或选择通用演示');
        const guide=JSON.parse(await fs.readFile(path.join(plugin,'templates',style+'.json')));
        template=guide.flexible&&guide.fixedCount===count?style+'-'+count+'.pptx':style+'.pptx';
        s.styleGuide=s.designMode!=='template'?{designMode:'content',layout:'blank'}:{style:guide.style,palette:guide.palette,fonts:guide.fonts};
      }
      await fs.copyFile(path.join(plugin,'templates',template),file,constants.COPYFILE_EXCL);s.created=true;
      s.generating=true;
      if(ext==='.pptx')s.plan={count,done:new Set()};
    }
  }
  const verify=async(_,__,___,req)=>{
    if(req.path!==file||await fs.realpath(file)!==file||!(await fs.lstat(file)).isFile())throw Error('原件路径已变化');
  };
  const {kit:kitDir,editor:editorDir}=JSON.parse(await fs.readFile(path.join(os.homedir(),'.officesdk','antigravity','settings.json'),'utf8'));
  const kit=new KitProcess({binary:path.join(kitDir,process.platform === 'win32' ? 'offline-kit-runtime.exe' : 'offline-kit-runtime'),work:path.join(data,'drafts',hash(file))});
  const docs=new KitDocuments({kit,exportRoot:path.join(data,'exports'),authorize:verify,
    stat:async()=>{const st=await fs.stat(file);return {absolutePath:file,version:[st.dev,st.ino,st.size,st.mtimeMs,st.ctimeMs].join(':')}},
    writeAccess:async()=>writable?'allowed':'denied'});
  const peer={id:randomUUID(),principal:'owner',signal:new AbortController().signal};
  try{
    const v=await docs.open({sessionId:s.session,workspaceRoot:path.dirname(file)},file,peer,{mode:writable?'edit':'view'});
    const params=new URLSearchParams({view:v.id,revision:'1',lang:'zh',parentOrigin:origin});
    const previousZoom=!s.generating && fileZoomPreference(data,s.hostFile?s.uri:file);
    if(previousZoom)params.set('previousZoom',String(previousZoom));
    if(s.generating&&s.wordMode&&!s.mounted)params.set('generation',s.wordMode);
    if(s.generating&&s.plan){
      params.set('generation','ppt-template');
      params.set('slidePlan',JSON.stringify({slideCount:s.plan.count,...(s.designMode!=='template'&&{slideLayouts:Array(s.plan.count).fill('blank')})}));
      params.set('slideProgress',JSON.stringify({done:[...s.plan.done]}));
    }
    const handler=createKitHttpHandler({documents:docs,admit:()=>({peer}),allowedOrigin:o=>o===origin,prefix:s.prefix,
      staticRoots:Object.fromEntries(Object.entries({page:'kit-page',editor:'editor',resources:'suite',fonts:'host-fonts'}).map(([k,dir])=>[k,k==='resources'?editorDir:path.join(plugin,'resources',dir)])),
      meta:view=>({v:1,id:view.id,name:s.name,suite:view.suite,mode:view.writer?'edit':'view',diskChanged:view.diskChanged,user:{uid:'local:antigravity',name:'我'}})});
    Object.assign(s,{file,kit,docs,peer,id:v.id,handler,suite:v.suite,writable,mounted:true});
    return {previousZoom,...(s.plan&&{slideCount:s.plan.count}),version:JSON.parse(await fs.readFile(path.join(plugin,'plugin.json'),'utf8')).version,id:v.id,entry:s.prefix+'/kit/static/page/index.html?'+params,suite:v.suite,writable,dirty:v.unsaved,creationArea};
  }catch(e){await kit.stop();throw e}
}
export async function release(s){
  for(const job of s.jobs.values())job.finish(false,'编辑器已断开，请重新打开');
  s.stream?.end();
  if(s.docs){await s.docs.whenIdle(s.id);await s.docs.close(s.id,s.peer,{autosave:false});await s.kit.stop();}
}
export async function perform(s,action,args,command){
  if(action==='read'){
    await command('flush');
    const result=await command('inspect',args.target?{editTarget:args.target}:{});
    const summarize={document:summarizeDocument,sheet:summarizeWorkbook,presentation:summarizeDeck}[s.suite];
    return {...summarize(result),name:s.name,...(result.readToken?{readToken:result.readToken}:{}),...(s.plan&&s.styleGuide&&{style:s.styleGuide})};
  }
  if(!s.writable)throw Error('此文件由宿主以只读方式打开');
  await s.docs.checkDisk(s.id,s.peer);
  if(action==='save'){
    const finished=Boolean(s.generating&&args.finishGeneration);
    if(finished)await command('documentUi',{endGeneration:true});
    await command('saveFlush');await s.docs.save(s.id,s.peer);
    if(s.hostFile){
      const stat=await fs.stat(s.file);
      if(stat.size>10*1024*1024)throw Error('超过宿主写回上限 10 MiB，原件未被修改');
      await command('hostWrite');
    }
    if(finished){s.generating=false;s.plan=undefined;}
    s.stream?.write('data: '+JSON.stringify({op:'saved',automatic:args.automatic===true,finished,points:finished?await workbookFontPoints(s.file):undefined})+'\n\n');
    return {saved:true,name:s.name,...(!s.hostFile&&{path:s.file})};
  }
  if(s.suite==='document'){
    if(args.ops.some(op=>op.op==='setCell'||op.op==='insertTable'))
      throw Error('Word 不支持逐格写入。纪要表格用一次 finishTable 并提供全部 rows，简短纪要用 setText 和 insertParagraph。');
    if(args.ops.some(op=>op.font?.color!==undefined))
      throw Error('Word 不支持 font.color。请省略该字段并沿用当前段落样式。');
  }
  if(args.ops.some(o=>o.op==='finishTable')){
    const {rows}=args.ops[0];
    const kinds={project:['stage','deliverable','owner','deadline'],meeting:['decision','owner','deadline'],proposal:['description','quantity','unitPrice','amount']};
    const fields=kinds[s.wordMode];
    if(args.ops.length!==1||!s.generating||!fields||!Array.isArray(rows)||rows.length<1||rows.length>12||
      rows.some(row=>!row||typeof row!=='object'||Array.isArray(row)||Object.keys(row).some(k=>!fields.includes(k))||fields.some(k=>typeof row[k]!=='string'||row[k].length>2000)))throw Error('表格行与当前生成文档不匹配');
    await command('documentUi',{freezeTableStage:true});
    try{
      await command('documentUi',{fillProjectTable:rows,tableKind:s.wordMode});
      await command('flush');
      return {applied:1,rows:rows.length};
    }finally{await command('documentUi',{endTableStage:true})}
  }
  const ops=[];
  for(const op of args.ops){
    if(op.op==='addImage'){
      const img=await target(s.workspace,op.imagePath,['.png','.jpg','.jpeg']);
      const handle=await fs.open(img,constants.O_RDONLY|constants.O_NOFOLLOW);
      try{
        if((await handle.stat()).size>10*1024*1024)throw Error('图片大于 10 MiB');
        const bytes=await handle.readFile();
        const png=bytes.subarray(0,8).equals(Buffer.from('89504e470d0a1a0a','hex'));
        if(!png&&!bytes.subarray(0,3).equals(Buffer.from('ffd8ff','hex')))throw Error('需要 PNG 或 JPEG');
        ops.push({...op,imageType:png?'image/png':'image/jpeg',imageBase64:bytes.toString('base64')});
      }finally{await handle.close()}
    }else ops.push(op);
  }
  const pages=[...new Set(ops.map(o=>o.slideId))];
  const generating=s.plan&&s.plan.done.size<s.plan.count;
  if(generating&&(pages.length!==1||!pages[0]))throw Error('请按已确认的页数逐页生成，每次传入同一页的 slideId');
  const result=await command('apply',{ops,readToken:args.readToken,editId:randomUUID(),...(generating&&{completedSlideIds:pages})});
  if(generating&&result.applied>0&&result.slideIds?.includes(pages[0]))s.plan.done.add(pages[0]);
  return {...result,...(s.plan&&{progress:s.plan.done.size,total:s.plan.count})};
}
