import {spawn} from 'node:child_process';
import {constants} from 'node:fs';
import {access, lstat} from 'node:fs/promises';
import {homedir} from 'node:os';
import {basename,dirname,isAbsolute,join,resolve} from 'node:path';
import {createInterface} from 'node:readline';

// Only DSH-owned interpreter locations. Never search PATH, the workspace or a file's directory.
export function runtimePaths({platform=process.platform,home=process.env.DSH_HOME||join(homedir(),'.dsh'),
  resources=process.resourcesPath,exe=process.execPath,cli=process.argv[1]}={}) {
  const candidates=[];
  if (resources && isAbsolute(resources)) candidates.push(join(resources,'runtime','primary-runtime'));
  if (exe && isAbsolute(exe)) {
    const dir=dirname(exe);
    const runtime=resolve(dir,platform==='win32'?'../..':'../../..');
    if (['primary-runtime','dsh-primary-runtime'].includes(basename(runtime))) candidates.push(runtime);
  }
  // Desktop CLI can start with a system node even when its own runtime is installed.
  if(cli && isAbsolute(cli)){
    for(let dir=dirname(cli);dir!==dirname(dir);dir=dirname(dir)){
      if(basename(dir)==='cli' && basename(dirname(dir))==='runtime' &&
        basename(dirname(dirname(dir))).toLowerCase()==='resources'){
        candidates.push(join(dirname(dir),'primary-runtime'));
        break;
      }
    }
  }
  if(home && isAbsolute(home)) candidates.push(join(home,'dsh-runtimes','dsh-primary-runtime'));
  return [...new Set(candidates.map(dir=>join(dir,'dependencies','python',platform==='win32'?'python.exe':'bin/python3')))];
}

async function interpreter() {
  for(const file of runtimePaths()){
    try { await access(file,constants.X_OK);return file; } catch {}
  }
  throw Error('未找到 DeepSeek Harness 随附的 Python 运行环境，请检查宿主安装后重新检查。');
}

// JSONL has at most two preview requests (source, candidate) and one final report.
// The plugin supplies the paths. Neither a model nor any document text can select a file.
export async function runInspection({folder,args,signal,preview,standalone}) {
  const python=standalone?.python ?? await interpreter();
  const limit=AbortSignal.timeout(150_000);
  const stop=signal?AbortSignal.any([signal,limit]):limit;
  stop.throwIfAborted();
  const env={HOME:folder,LANG:'en_US.UTF-8',TMPDIR:folder,TMP:folder,TEMP:folder,
    ...(process.platform==='win32' && {SystemRoot:process.env.SystemRoot,USERPROFILE:folder}),
    ...(standalone && {PATH:standalone.path})};
  const child=spawn(python,['-IB','-X','utf8',...args],{cwd:folder,env,windowsHide:true,signal:stop});
  const done=new Promise(resolve=>{
    child.once('error',error=>resolve({error}));
    child.once('close',code=>resolve({code}));
  });
  // Never copy child stderr or file contents into the conversation.
  child.stderr.resume();
  child.stdin.on('error',()=>{});
  const lines=createInterface({input:child.stdout,crlfDelay:Infinity});
  let bytes=0,requests=0,report;
  child.stdout.on('data',chunk=>{
    bytes+=chunk.length;
    if(bytes>4*1024*1024)child.kill();
  });
  try {
    for await (const line of lines){
      stop.throwIfAborted();
      if (bytes>4*1024*1024 || report) throw Error('检查输出过大或不完整。');
      let record;
      try { record=JSON.parse(line); } catch {throw Error('检查结果格式不完整。');}
      if(record?.nativePreview){
        if(!preview || requests>=2)throw Error('预览请求已失效。');
        const reply=await preview(record,requests++,stop);
        stop.throwIfAborted();
        const data=JSON.stringify(reply)+'\n';
        if(Buffer.byteLength(data)>2*1024*1024) throw Error('版面内容过多，需要人工复核。');
        child.stdin.write(data);
      } else report=record;
    }
    const {code}=await done;
    stop.throwIfAborted();
    if(![0,2].includes(code) || report?.schema!=='officesdk.office-qa/1' || (code===2 && report.status!=='refused'))
      throw Error('宿主未完成文档检查，请检查 DeepSeek Harness 运行环境。');
    return report;
  } finally {
    lines.close();
    if(child.exitCode===null && child.signalCode===null)child.kill();
    await done;
  }
}

export async function validatePreview(file) {
  const st=await lstat(file);
  if(!st.isFile() || st.nlink!==1 || st.size<=0 || st.size>64*1024*1024)throw Error('临时预览文件无效。');
}
