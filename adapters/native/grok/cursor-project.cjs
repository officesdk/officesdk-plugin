// Local transport between the two Cursor window types for an explicitly installed project.
const fs=require('node:fs/promises');
const http=require('node:http');
const os=require('node:os');
const path=require('node:path');
const {createHash}=require('node:crypto');
const {execFile}=require('node:child_process');
const {setTimeout:delay}=require('node:timers/promises');
const actions=new Set(['office_open','office_read','office_edit','office_save','office_deliver','office_selection','office_delivery_open','office_delivery_preview','office_delivery_reveal']);
async function address(root) {
  root=await fs.realpath(root);
  const dir=path.join('/tmp','officesdk-cursor-'+process.getuid());
  await fs.mkdir(dir,{recursive:true,mode:0o700});
  const stat=await fs.lstat(dir);
  if(!stat.isDirectory()||stat.uid!==process.getuid()||(stat.mode&0o077))throw Error('Invalid OfficeSDK runtime directory');
  return path.join(dir,createHash('sha256').update(root).digest('hex').slice(0,32)+'.sock');
}
async function receive(stream,limit){
  const parts=[];let bytes=0;
  for await(const part of stream){bytes+=part.length;if(bytes>limit)throw Error('OfficeSDK message is too large');parts.push(part)}
  return JSON.parse(Buffer.concat(parts).toString());
}
async function serveProject(vscode,call) {
  const folders=vscode.workspace.workspaceFolders;
  if(!vscode.workspace.isTrusted||folders?.length!==1||folders[0].uri.scheme!=='file')return;
  const root=await fs.realpath(folders[0].uri.fsPath);
  const config=await fs.readFile(path.join(root,'.cursor/mcp.json'),'utf8').then(JSON.parse).catch(()=>null);
  const optIn=config?.mcpServers?.['OfficeSDK Project']?.args;
  if(!Array.isArray(optIn)||optIn.at(-2)!=='--cursor-project'||optIn.at(-1)!==root)return;
  const socketPath=await address(root);
  const server=http.createServer(async(req,res)=>{
    try{
      if(req.method!=='POST'||req.url!=='/office'||!vscode.workspace.isTrusted)throw Error('OfficeSDK project is unavailable');
      const {name,args}=await receive(req,4*1024*1024);
      if(!actions.has(name)||!args||typeof args!=='object'||Array.isArray(args))throw Error('Invalid OfficeSDK operation');
      const result=await call(name,args);res.end(JSON.stringify({result}));
    }catch(e){res.end(JSON.stringify({error:e.message}))}
  });
  const listen=()=>new Promise((ok,fail)=>{
    function done(){server.off('error',failed);ok()}
    function failed(e){server.off('listening',done);fail(e)}
    server.once('error',failed).once('listening',done).listen(socketPath);
  });
  try{await listen()}catch(e){
    if(e.code!=='EADDRINUSE')throw e;
    // Only remove our own stale socket. Another active workspace window keeps ownership.
    const net=require('node:net');
    const live=await new Promise((resolve,reject)=>{
      const s=net.connect(socketPath);
      s.once('connect',()=>{s.end();resolve(true)}).once('error',e=>e.code==='ECONNREFUSED'?resolve(false):reject(e));
    });
    if(live)return;
    const stat=await fs.lstat(socketPath);
    if(!stat.isSocket()||stat.uid!==process.getuid())throw Error('Invalid OfficeSDK project socket');
    await fs.unlink(socketPath);await listen();
  }
  return {dispose(){server.close()}};
}
async function invoke(root,name,args) {
  if(!actions.has(name))throw Error('Unknown OfficeSDK operation');
  root=await fs.realpath(root);
  const socketPath=await address(root);
  const request=()=>new Promise((resolve,reject)=>{
    const req=http.request({socketPath,path:'/office',method:'POST'},async res=>{
      try{resolve(await receive(res,5*1024*1024))}catch(e){reject(e)}
    });
    req.setTimeout(150000,()=>req.destroy(Error('OfficeSDK editor timed out')));
    req.once('error',reject);req.end(JSON.stringify({name,args}));
  });
  for(let retry=0;;retry++)try{return await request()}catch(e){
    if(!['ENOENT','ECONNREFUSED'].includes(e.code))throw e;
    if(!retry){
      const grok=process.env.OFFICESDK_IDE_HOST==='grok';
      const app=grok?'Grok Build.app':'Cursor.app',bin=grok?'grok-build':'cursor';
      const relative=path.join(app,'Contents/Resources/app/bin',bin);
      let cli;
      for(const dir of [path.join(os.homedir(),'Applications'),'/Applications']) {
        const candidate=path.join(dir,relative);
        if(await fs.access(candidate,require('node:fs').constants.X_OK).then(()=>true,()=>false)){cli=candidate;break;}
      }
      if(!cli)throw Error('Open this trusted project in '+app.replace(/\.app$/,'')+' with OfficeSDK enabled.');
      await new Promise((ok,fail)=>execFile(cli,['--classic',root],{timeout:20000},e=>e?fail(e):ok()));
    }
    if(retry>=24)throw Error('Open this trusted project in the IDE with OfficeSDK enabled, then retry.');
    await delay(500);
  }
}
module.exports={serveProject,invoke};
