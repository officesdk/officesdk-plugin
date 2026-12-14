import {open, stat} from 'node:fs/promises';
import {constants} from 'node:fs';

// Read only the ZIP directory and the headers of the two required parts. The
// editor can autosave a large file frequently. Never inflate user media here.
const main={document:'word/document.xml',sheet:'xl/workbook.xml',presentation:'ppt/presentation.xml'};
const invalid=()=>{throw new Error('Cannot confirm the saved Office package. Reopen the original before retrying.');};
async function part(file,off,count){
  if(off<0 || count<1 || count>16*1024*1024)invalid();
  const b=Buffer.alloc(count);
  let n=0;
  while(n<count){
    const {bytesRead}=await file.read(b,n,count-n,off+n);
    if(!bytesRead)invalid();
    n+=bytesRead;
  }
  return b;
}
export async function verifySaved(path,suite){
  if(!Object.hasOwn(main,suite))invalid();
  const file=await open(path,constants.O_RDONLY | (constants.O_NOFOLLOW??0));
  try {
    const before=await file.stat();
    if(!before.isFile() || before.size<22)invalid();
    const start=Math.max(0,before.size-65557);
    const tail=await part(file,start,before.size-start);
    let end=tail.length-22;
    while(end>=0 && (tail.readUInt32LE(end)!==0x06054b50 || end+22+tail.readUInt16LE(end+20)!==tail.length))end--;
    if(end<0)invalid();
    const offset=tail.readUInt32LE(end+16), length=tail.readUInt32LE(end+12);
    if(offset+length>start+end)invalid();
    const dir=await part(file,offset,length);
    const wanted=new Set(['[Content_Types].xml',main[suite]]);
    let p=0;
    for(let i=0;i<tail.readUInt16LE(end+10);i++){
      if(p+46>length || dir.readUInt32LE(p)!==0x02014b50)invalid();
      const n=dir.readUInt16LE(p+28),name=dir.toString('utf8',p+46,p+46+n);
      if(wanted.has(name)){
        const local=dir.readUInt32LE(p+42);
        const header=await part(file,local,30+n);
        if(header.readUInt32LE()!==0x04034b50 || !dir.readUInt32LE(p+24) ||
          header.readUInt16LE(26)!==n || header.toString('utf8',30)!==name ||
          local+30+n+header.readUInt16LE(28)+dir.readUInt32LE(p+20)>offset)invalid();
        wanted.delete(name);
      }
      p+=46+n+dir.readUInt16LE(p+30)+dir.readUInt16LE(p+32);
    }
    const after=await stat(path);
    if(wanted.size || p!==length || ['dev','ino','size','mtimeMs','ctimeMs'].some(k=>before[k]!==after[k]))invalid();
    return {bytes:before.size,main:main[suite]};
  }finally{await file.close();}
}
