import {createHash,randomUUID} from 'node:crypto';
import {join,relative,isAbsolute,sep} from 'node:path';
import {constants} from 'node:fs';
import {link,lstat,mkdir,open,readFile,realpath,unlink} from 'node:fs/promises';
import {SuiteError} from '../../../core/src/index.mjs';

// Kit keeps an index after close. Reuse bounded private names instead of adding an
// entry for each random subprocess directory. Exclusive creation also protects a
// concurrent desktop window and any snapshot left behind after an abnormal exit.
async function privateSnapshot(root,file,format,sha256) {
  if(!['docx','xlsx','pptx'].includes(format))throw Error('预览格式不支持。');
  const dir=join(await realpath(root),'qa-render');
  await mkdir(dir,{mode:0o700}).catch(e=>{if(e.code!=='EEXIST')throw e;});
  const info=await lstat(dir);
  if(!info.isDirectory() || await realpath(dir)!==dir || (process.platform!=='win32' && (info.mode&0o077)))
    throw Error('只读预览目录不可用。');
  const data=await readFile(file);
  if(createHash('sha256').update(data).digest('hex')!==sha256)throw Error('预览版本不一致。');
  for(let i=0;i<8;i++){
    // Kit keys a record by inode and birth time. Retain an empty slot between
    // inspections; the typed name exists only during this read-only lease.
    const path=join(dir,'snapshot-'+i+'.'+format);
    const slot=join(dir,format+'-'+i+'.slot');
    const fd=await open(slot,constants.O_RDWR|constants.O_CREAT|(constants.O_NOFOLLOW||0),0o600);
    let id,leased=false;
    const dispose=async()=>{
      try {
        if(leased) {
          await fd.truncate(0);
          const left=await lstat(path).catch(e=>{if(e.code!=='ENOENT')throw e;});
          if(left?.isFile() && left.dev===id.dev && left.ino===id.ino)await unlink(path);
        }
      } finally {await fd.close();}
    };
    try{
      id=await fd.stat();
      if(!id.isFile() || id.size || id.nlink!==1 || (process.platform!=='win32' && (id.mode&0o077))){
        await fd.close();continue;
      }
      try {await link(slot,path);}catch(error){if(error.code==='EEXIST'){await fd.close();continue;}throw error;}
      leased=true;
      const linked=await lstat(path);
      if(!linked.isFile() || linked.ino!==id.ino || linked.dev!==id.dev || linked.nlink!==2)
        throw Error('预览位置已变化。');
      await fd.writeFile(data);
      return {path,dispose};
    }catch(e){await dispose();throw e;}
  }
  throw Error('编辑器正在检查其他文件，请稍后再试。');
}

// The existing authenticated session transport can redeem each capability exactly once.
// The disk path, original bytes and editor handle stay out of all tool and model arguments.
export function createQAPreview(service) {
  const pending=new Map();
  const refuse=()=>{ throw new SuiteError('forbidden','此文件的只读预览已失效。'); };
  async function render({source,file,format,expected,sha256,signal}){
    if(!service.kitDocs)throw Error('当前宿主没有可用的 OfficeSDK 编辑器。');
    if(expected!==null && (!Number.isSafeInteger(expected) || expected<1 || expected>200))
      throw Error('页数超过检查范围或当前文档为空。');
    const {scope,target}=source;
    const name=relative(scope.workspaceRoot,target);
    if(!name || isAbsolute(name) || name==='..' || name.startsWith('..'+sep))refuse();
    const token=randomUUID();
    const stop=AbortSignal.any([signal,AbortSignal.timeout(60_000)].filter(Boolean));
    const copy=await privateSnapshot(service.dataRoot,file,format,sha256);
    const record={scope,name,stop,checkedPreview:{absolutePath:copy.path,version:sha256,expected}};
    pending.set(token,record);
    try{
      const result=await service.agents.request(scope.sessionId,{kind:'qa-preview',token,format,expected},stop);
      stop.throwIfAborted();
      if(!record.view || result?.id!==record.view.id || !Array.isArray(result.pages) ||
        result.pages.length<1 || result.pages.length>200 || (expected!==null && expected!==result.pages.length))refuse();
      return {sha256,pages:result.pages};
    }finally{
      pending.delete(token);
      // Cancellation may arrive while Kit is opening. Seal the lease before the temporary file disappears.
      await record.opening?.catch(()=>{});
      try{
        if(record.view)await service.kitDocs.close(record.view.id,record.peer,{autosave:false});
      } finally {await copy.dispose();}
    }
  }
  async function open(scope,token,peer,revision,signal){
    const record=pending.get(token);
    if(!record || record.opening || peer.principal!=='owner' || peer.remote?.principal?.kind!=='owner' ||
      scope.sessionId!==record.scope.sessionId || scope.workspaceRoot!==record.scope.workspaceRoot)refuse();
    const stop=AbortSignal.any([record.stop,signal,peer.signal].filter(Boolean));
    stop.throwIfAborted();
    record.peer=peer;
    record.opening=service.kitDocs.open(scope,record.name,peer,{
      mode:'view',signal:stop,checkedPreview:record.checkedPreview
    }).then(view=>record.view=view);
    const view=await record.opening;
    if(!pending.has(token) || stop.aborted || view.unsaved || view.diskChanged || view.mode!=='view')refuse();
    const lease=service.kitHandle(view,revision,'denied');
    lease.capabilities.export=false;
    return lease;
  }
  return {render,open};
}
