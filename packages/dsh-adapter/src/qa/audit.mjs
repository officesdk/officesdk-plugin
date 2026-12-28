import {inspectGenerated} from './delivery.mjs';
import {runInspection,validatePreview} from './runner.mjs';
import {createHash} from 'node:crypto';
import {readFile, writeFile, mkdtemp, rm, realpath, lstat} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {basename, extname, join, relative, resolve, sep} from 'node:path';
import {fileURLToPath} from 'node:url';
const maxSize = 64 * 1024 * 1024;
const hash = data => createHash('sha256').update(data).digest('hex');

const guard = (ok, reason) => { if (!ok) throw Error(reason); };
const choice = '确认另存副本';
const label = f => {
  const {location:p, evidence:e} = f;
  switch (f.repair) {
    case 'row-minimum': return '表 ' + p.table + ' 第 ' + p.row + ' 行从固定 ' + e.heightPt + ' 磅改为最小行高';
    case 'normal-style': return '补充缺少的 Normal 默认样式，保留原有格式、公式和数值';
    case 'numeric-cache': return p.sheet + '!' + p.cell + ' 缓存 ' + (e.cached || '空') + ' → ' + e.computed + '，保留公式';
    case 'grow-textbox': return '第 '+p.slide+' 页对象 '+p.objectId+' 从 '+e.heightPt+' 磅增高至 '+e.newHeightPt+' 磅，保留字号、文字和宽度';
    case 'fit-default-padding': return '第 '+p.slide+' 页对象 '+p.objectId+' 调小默认内边距，保留原文、字号和外框位置，复核文字可见范围';
    case 'move-inside': return '第 ' + p.slide + ' 页的对象 ' + p.objectId + ' 平移回画布，大小和文字不变';
    default: throw Error('该问题需要手工处理。');
  }
};

function checkView(service, target) {
  for (const v of service.kitDocs?.views?.values() ?? []) {
    if (v.closed || v.realPath?.normalize('NFC') !== target.normalize('NFC')) continue;
    guard(!v.unsaved && !v.writing && !v.aiActive && !v.unknown && !v.diskChanged,
      '编辑器有未保存或未同步的修改。请先核对并保存，再重新检测。');
  }
}

async function sourceOf(service, session, path, signal) {
  signal?.throwIfAborted();
  const scope = await service.scopeOf(session.id);
  const root = resolve(scope.workspaceRoot);
  guard(!/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/u.test(path) && /\.(docx|xlsx|pptx)$/i.test(path),
    '请选择工作区内的 DOCX、XLSX 或 PPTX 文件。');
  const target = resolve(root,path);
  guard(target.startsWith(root + sep) && !path.split(sep).includes('..'), '仅支持当前工作区。');
  const file = relative(root,target);
  const state = await service.suite.source.stat(scope,file,signal);
  guard(Number.isSafeInteger(state.bytes) && state.bytes>=0 && state.bytes<=maxSize,'无法确认文件大小或超过 64 MiB。');
  guard(state.absolutePath?.normalize('NFC')===target.normalize('NFC'),'宿主解析的文件路径不一致。');
  guard((await realpath(target)).normalize('NFC') === target.normalize('NFC') && (await lstat(target)).isFile(),
    '请使用实际文件，不能使用符号链接。');
  checkView(service,target);
  // The DSH whole-file API enforces the host's own file cap. A ranged read has a separate 2 MiB limit.
  const {data,version,absolutePath} = await service.suite.source.readBytes(scope,file,{},signal);
  guard(data.length===state.bytes && version===state.version && absolutePath===state.absolutePath,
    '读取期间文件发生变化或读取不完整，请重新检查。');
  return {scope, file, target, data, version, sha256:hash(data)};
}

const auditScript=fileURLToPath(new URL(import.meta.url.endsWith('/src/qa/audit.mjs')
  ? '../../../office-qa/scripts/office_qa.py' : 'scripts/office_qa.py',import.meta.url));

export async function inspect(source, render, repair, signal, script=auditScript, {editor,standalone}={}) {
  const folder = await mkdtemp(join(tmpdir(),'dsh-office-qa-'));
  try {
    const ext=extname(source.file).toLowerCase();
    guard(['.docx','.xlsx','.pptx'].includes(ext),'文件格式不支持。');
    const src=join(folder,'source'+ext),dest=join(folder,'verified'+ext);
    await writeFile(src,source.data,{flag:'wx',mode:0o600});
    const args=[script,src];
    if (render || repair) {
      guard(editor || standalone, '此会话无法打开只读版面预览。');
      args.push('--render');
      if(editor)args.push('--editor-render');
    }
    if (repair) args.push('--apply','--expect-sha256',source.sha256,'--output',dest,...repair.ids.flatMap(id=>['--fix',id]));
    const preview=editor && (async ({nativePreview,format,expected},index,stop)=>{
      guard(format===ext.slice(1) && (!index || repair),'预览类型无效。');
      const file=index ? join(folder,'candidate'+ext) : src;
      await validatePreview(file);
      guard((index || nativePreview===source.sha256) && hash(await readFile(file))===nativePreview,'预览文件版本已变化。');
      const result=await editor({source,file,format,expected,sha256:nativePreview,signal:stop});
      guard(hash(await readFile(file))===nativePreview,'预览期间文件已变化。');
      return result;
    });
    const report=await runInspection({folder,args,signal,preview,standalone});
    guard(report.status!=='refused',report.reason);
    if (repair) {
      report.before.file=basename(source.file);
      report.after.file=basename(repair.path);
    } else report.file=basename(source.file);
    guard((repair?report.before:report).sha256===source.sha256,'原件版本与检测结果不匹配。');
    if (!repair) return {report};
    guard(report.status==='copy_verified' && report.before.render.status==='rendered' &&
      report.after.render.status==='rendered','修复版未通过渲染和复检。');
    const data=await readFile(dest);
    guard(hash(data)===report.after.sha256,'候选文件与报告不一致。');
    return {report,data};
  } finally { await rm(folder,{recursive:true,force:true}); }
}

async function vacant(service, src, dest) {
  guard(await service.writer.accessFor(src.scope, dest)==='allowed','当前会话无权另存到该目录。');
  const stat=await lstat(dest).catch(e=>{if(e.code!=='ENOENT')throw e;});
  guard(!stat,'修复版已存在，已停止以保护旧文件。');
  checkView(service,dest);
}

export function createQA(ctx, run) {
  const checked=new Map(), pending=new Set(), verified=new Map();
  const service=ctx.shimoPreview;
  run ??= (source,render,repair,signal)=>inspect(source,render,repair,signal,auditScript,
    {editor:service.qaPreview?.render});
  const key=(session,s)=>JSON.stringify([session.id,s.target]);
  function remember(session,src) {
    if (verified.size>=64) verified.delete(verified.keys().next().value);
    verified.set(key(session,src),src.sha256);
  }
  function sessionOf(exec) {
    const session=exec.agent?.session;
    guard(session?.id && session.header?.origin!=='side' && !session.id.startsWith('im-') &&
      !ctx.get?.('im')?.sessions?.of?.(session.id)?.owner, '请在本地 DSH 主对话使用 Office QA。');
    return session;
  }
  async function current(session,src,signal) {
    const live=await sourceOf(service,session,src.file,signal);
    guard(live.target===src.target && live.sha256===src.sha256,'原件或工作区已变化，请重新检测。');
    return live;
  }
  return {
    // Not a registered tool. Only a verified OfficeSDK creation or a committed
    // workspace target can reach this path, never an arbitrary model-supplied mode.
    async generated(path,exec,{render=true,canCopy=false,authorization,valid,required=true,expectedHash,finish}={}) {
      const session=sessionOf(exec), signal=exec.signal;
      const src=await sourceOf(service,session,path,signal);
      const k=key(session,src);
      guard(!pending.has(k),'该文件已有正在执行的质检。');
      let identity=await lstat(src.target), baseline=src, committed=false;
      const inPlace=typeof finish==='function';
      const view=service.kitViewFor?.(session.id,src.file);
      const seq=view?.nextSeq;
      // Do not let a background check adopt a new user revision or another writer.
      function sameView(){
        const active=service.kitViewFor?.(session.id,src.file);
        guard(active===view && (!view || (view.writer && !view.closed && !view.stale &&
          !view.workspaceReservation && !view.tableLock && view.version===src.version &&
          view.nextSeq===seq && !view.unsaved && !view.writing && !view.aiActive &&
          !view.record?.dirty && !view.diskChanged)), '编辑器内容已变化，保留当前修改。');
      }
      guard(identity.nlink===1,'不支持链接文件。');
      if(expectedHash)guard(src.sha256===expectedHash,'生成版本已变化。');
      const refresh=async()=>{
        signal?.throwIfAborted();
        guard(committed || !valid || await valid(),'本次新稿已停止或文档已变化。');
        const live=await current(session,baseline,signal);
        guard(live.version===baseline.version,'磁盘版本已变化。');
        const s=await lstat(src.target);
        guard(s.nlink===1 && s.dev===identity.dev && s.ino===identity.ino,'原稿文件已变化。');
        return live;
      };
      const target=output=>resolve(src.scope.workspaceRoot,output);
      checked.delete(k);
      verified.delete(k);
      pending.add(k);
      try{
        await refresh();
        return await inspectGenerated({
          src,signal,render,run,required,inPlace,current:refresh,remember:x=>remember(session,x),
          async authorize(fixes,output){
            if(inPlace){
              sameView();
              guard(await finish() && await service.writer.accessFor(src.scope,src.target)==='allowed',
                '新稿已停止或没有写入权限。');
              return 'generation';
            }
            if(!canCopy)return false;
            await vacant(service,src,target(output));
            const grant=await authorization?.(src.file,output,fixes.map(label));
            // Keep the original consent channel in the receipt. Unknown values never grant access.
            return grant==='user_directive'?grant:grant===true;
          },
          async publish(output,data){
            const fresh=await refresh();
            if(inPlace){
              guard(output===src.file && fresh.version && await finish(),'生成版本已变化。');
              sameView();
              const probe=view && await service.agents.request(session.id,{
                kind:'generation-check',path:src.file,viewId:view.id,version:src.version
              },signal);
              const written=await service.writer.replace(src.scope,src.file,data,{
                expectedVersion:src.version,
                async beforeWrite(path){
                  guard(path===src.target && await finish(),'生成版本已变化。');
                  await refresh();
                  sameView();
                }
              },signal);
              // The atomic write retires the generation inode. From this point verify
              // only the committed bytes, never restore an older file over later edits.
              guard(written?.version && written.absolutePath===src.target,'无法核对保存版本。');
              committed=true;
              baseline={...src,sha256:hash(data),version:written.version};
              identity=await lstat(src.target);
              await refresh();
              if(view){
                const tab=await service.agents.request(session.id,{
                  kind:'generation-refresh',path:src.file,viewId:view.id,
                  version:written.version,editRevision:probe.editRevision
                },signal);
                guard(tab?.version===written.version,'编辑器尚未显示最终文件。');
              }
              return written;
            }
            await vacant(service,fresh,target(output));
            signal?.throwIfAborted();
            await service.writer.create(fresh.scope,target(output),data,signal);
          },
          readBack:file=>sourceOf(service,session,file,signal)
        });
      } finally { pending.delete(k); }
    },
    async check({path,render=false},exec) {
      const session=sessionOf(exec);
      const src=await sourceOf(service,session,path,exec.signal);
      const k=key(session,src);
      checked.delete(k);
      verified.delete(k);
      const {report}=await run(src,render,null,exec.signal);
      await current(session,src,exec.signal);
      if (report.render.status==='rendered') remember(session,src);
      if (report.summary.repairable && !report.summary.truncated && report.render.status==='rendered') {
        if (checked.size>=64) checked.delete(checked.keys().next().value);
        checked.set(k,{sha256:src.sha256,fixes:report.findings.filter(f=>f.repair),time:Date.now()});
      }
      return {...report,path:src.file};
    },
    async open({path},exec) {
      const session=sessionOf(exec);
      const src=await sourceOf(service,session,path,exec.signal);
      guard(verified.get(key(session,src))===src.sha256,'请先在本会话渲染检测当前版本，再打开。');
      // Match OfficeSDK's native read. A QA hash is never an editor readToken.
      const result=await service.aiRead(session.id,src.file,exec.signal,{callId:exec.callId});
      guard(result?.unsaved===false && result.path===src.file,'打开结果与已保存的副本不一致。');
      await current(session,src,exec.signal);
      return result;
    },
    async repair({path,ids},exec) {
      const session=sessionOf(exec);
      const src=await sourceOf(service,session,path,exec.signal);
      const k=key(session,src), last=checked.get(k);
      guard(last && Date.now()-last.time < 3600000 && last.sha256===src.sha256,
        '请先在本会话对受信任的原件进行渲染检测，再确认修复。');
      guard(Array.isArray(ids) && ids.length>0 && ids.length<=10 && new Set(ids).size===ids.length,
        '请传入本次检测中需修复的不同 id，最多 10 项。');
      const fixes=ids.map(id=>/^R[1-9][0-9]*$/.test(id)?last.fixes[Number(id.slice(1))-1]:last.fixes.find(f=>f.id===id));
      guard(fixes.every(Boolean) && new Set(fixes).size===fixes.length,'请按本次检测返回的修复编号选择。');
      ids=fixes.map(f=>f.id);
      const ext=extname(src.file);
      const output=src.file.slice(0,-ext.length)+'-修复版'+ext;
      const dest=resolve(src.scope.workspaceRoot,output);
      const questions=ctx.get?.('userQuestions');
      guard(questions && !pending.has(k),'当前无法取得授权或已有待确认的修复。');
      pending.add(k);
      try {
        await vacant(service,src,dest);
        const changes=fixes.map(label);
        const result=await questions.ask({agent:exec.agent,signal:exec.signal,questions:[{
          id:'repair',header:'授权修复',question:'保留「'+src.file+'」原件，将以下修改另存为「'+basename(output)+'」？\n'+
            changes.map((s,i)=>'R'+(last.fixes.indexOf(fixes[i])+1)+' · '+s).join('\n'),
          options:[{label:choice,description:'仅应用列出的修改，重新渲染和复检。'},
            {label:'不修改',description:'只保留检测结果。'}]
        }]});
        exec.signal?.throwIfAborted();
        const a=result?.answers?.find(x=>x.id==='repair');
        if (a?.custom || a?.selected?.length!==1 || a.selected[0]!==choice) return {status:'cancelled',path:src.file};
        guard(checked.get(k)===last,'报告已更新，请重新确认。');
        checked.delete(k);
        const original=await current(session,src,exec.signal);
        const {report,data}=await run(original,true,{path:output,ids},exec.signal);
        const fresh=await current(session,src,exec.signal);
        await vacant(service,fresh,dest);
        await service.writer.create(fresh.scope,dest,data,exec.signal);
        const actual=await sourceOf(service,session,output,exec.signal);
        guard(actual.target===dest && actual.sha256===report.after.sha256,
          '已生成副本，但读回校验失败，请勿使用。');
        const {report:disk}=await run(actual,true,null,exec.signal);
        guard(disk.render.status==='rendered' && disk.sha256===report.after.sha256 &&
          JSON.stringify(disk.findings)===JSON.stringify(report.after.findings),
          '副本已另存，落盘复检不一致，请核对副本。');
        await current(session,actual,exec.signal);
        await current(session,src,exec.signal);
        remember(session,actual);
        return {status:'copy_verified',output,changes,fixed:report.fixed,changedParts:report.changedParts,
          before:{sha256:src.sha256,summary:report.before.summary,render:report.before.render},
          after:disk,readback:true,recheckedOnDisk:true};
      } finally {pending.delete(k);}
    }
  };
}
