import {createHash,randomUUID} from 'node:crypto';
import {constants} from 'node:fs';
import {open,mkdir,readdir,rm,realpath,link} from 'node:fs/promises';
import {basename,dirname,extname,join} from 'node:path';
import {auditOffice} from './office-audit.mjs';
import {checkOfficePackage} from './zip.mjs';
import {fail} from './errors.mjs';

const main={'.docx':'word/document.xml','.pptx':'ppt/presentation.xml','.xlsx':'xl/workbook.xml'};
const digest=b=>createHash('sha256').update(b).digest('hex');
const valid=/^(\d{13})-([0-9a-f]{64})$/;
const cap=64*1024*1024;
export async function inspectOfficeFile(file){
  const ext=extname(file).toLowerCase();
  if(!Object.hasOwn(main,ext))fail('unsupported-format','Use a DOCX, XLSX or PPTX file.');
  return auditOffice(await bytes(file,main[ext]),ext.slice(1));
}
async function bytes(file,part){
  const fd=await open(file,constants.O_RDONLY|(constants.O_NOFOLLOW??0));
  try{
    const before=await fd.stat();
    if(!before.isFile() || !before.size || before.size>cap)fail('input-too-large','Use a saved Office file up to 64 MiB.');
    const data=Buffer.alloc(before.size);
    let n=0;
    while(n<data.length){
      const {bytesRead}=await fd.read(data,n,data.length-n,n);
      if(!bytesRead)fail('source-changed','The file changed while reading it.');
      n+=bytesRead;
    }
    const after=await fd.stat();
    if(before.size!==after.size || before.ctimeMs!==after.ctimeMs)fail('source-changed','The file changed while reading it.');
    checkOfficePackage(data,part);
    return data;
  }finally{await fd.close();}
}

// Explicit checkpoints only. The host must reauthorize the active document for
// each operation. Restoring creates a sibling; it never replaces the live file.
export class FileVersions {
  constructor(root,atomic){this.root=root;this.atomic=atomic;}
  async run({principal,workspaceRoot,file,check,action,signal}){
    const ext=extname(file),part=main[ext.toLowerCase()];
    if(!part || principal!=='owner')fail('forbidden','Only the owner may manage local file versions.');
    const dir=join(this.root,digest(JSON.stringify([principal,workspaceRoot,file])));
    const authorize=async()=>{
      signal?.throwIfAborted();
      await check();
      if(await realpath(file)!==file)fail('source-changed','Reopen the file before using version history.');
    };
    await authorize();
    const list=async()=> (await readdir(dir,{withFileTypes:true}).catch(e=>{if(e.code==='ENOENT')return [];throw e;}))
      .filter(d=>d.isFile()&&valid.test(d.name)).map(d=>d.name).sort().reverse();
    if(action==='versions')return {versions:await list()};
    if(action==='checkpoint'){
      await mkdir(dir,{recursive:true,mode:0o700});
      return this.atomic.withFileLock(join(dir,'lock'),async()=>{
        const data=await bytes(file,part),sha=digest(data);
        await authorize();
        const previous=await list();
        if(previous[0]?.endsWith(sha))return {versions:previous};
        const id=Date.now()+'-'+sha;
        await this.atomic.writeFileAtomic(join(dir,id),data,{mode:0o600});
        for(const old of previous.slice(4))await rm(join(dir,old),{force:true});
        return {versions:await list()};
      });
    }
    const key=typeof action==='string'&&action.startsWith('restore:')?action.slice(8):'';
    const match=valid.exec(key);
    if(!match||!(await list()).includes(key))fail('not-found','The selected version does not exist.');
    const data=await bytes(join(dir,key),part);
    if(digest(data)!==match[2])fail('invalid-output','This version failed its integrity check.');
    const target=join(dirname(file),basename(file,ext)+' - '+new Date(Number(match[1])).toISOString().slice(0,19).replace(/:/g,'-')+'-'+randomUUID().slice(0,8)+ext);
    await authorize();
    await check(target);
    const temp=join(dirname(file),'.officesdk-'+randomUUID()+'.tmp');
    const fd=await open(temp,'wx',0o600);
    try{
      try{await fd.writeFile(data);await fd.sync();}finally{await fd.close();}
      await authorize();await check(target);
      // link is exclusive even if another program creates target after check().
      await link(temp,target);
    }finally{await rm(temp,{force:true});}
    return {path:target};
  }
}
