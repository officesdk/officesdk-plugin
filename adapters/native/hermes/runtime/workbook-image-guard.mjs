import {execFile} from "node:child_process";
import {promisify} from "node:util";
import {fileURLToPath} from "node:url";
import path from "node:path";
import fs from "node:fs/promises";
import {createHash} from "node:crypto";

const execute=promisify(execFile);
const processor=fileURLToPath(new URL("./workbook-images.py",import.meta.url));
const sha=data=>createHash("sha256").update(data).digest("hex");
async function fingerprint(file){
  try{return sha(await fs.readFile(file));}catch(e){if(e.code==="ENOENT")return null;throw e;}
}
export async function checkedWorkbookExport(source,target,save) {
  if(typeof source!=="string"||path.extname(source).toLowerCase()!==".xlsx")return save(target);
  try {
    await execute(process.platform==='win32' ? (process.env.OFFICESDK_PYTHON || 'python.exe') : '/usr/bin/python3',[processor,"check",source],{timeout:15000});
    return save(target);
  } catch(e) {
    if(e.code!==2)throw Error("无法核验工作簿图片，未写入目标。");
  }
  const before=await fingerprint(target);
  const original=await fingerprint(source);
  const dir=await fs.mkdtemp(path.join(path.dirname(target),".officesdk-images-"));
  try{
    const staged=path.join(dir,path.basename(target));
    const result=await save(staged);
    if(result?.ok===false||result?.success===false||result?.error)throw Error("编辑引擎未能导出工作簿。");
    await execute(process.platform==='win32' ? (process.env.OFFICESDK_PYTHON || 'python.exe') : '/usr/bin/python3',[processor,"merge",source,staged],{timeout:60000});
    if(await fingerprint(source)!==original||await fingerprint(target)!==before)throw Error("磁盘文件已变化，保存已中止。");
    if(before)await fs.chmod(staged,(await fs.stat(target)).mode&0o777);
    if(before)await fs.rename(staged,target);else await fs.link(staged,target);
    function remap(o) {
      if(o===staged)return target;
      if(Array.isArray(o))return o.map(remap);
      if(o&&typeof o==="object")return Object.fromEntries(Object.entries(o).map(([k,v])=>[k,remap(v)]));
      return o;
    }
    return remap(result);
  } catch(e) {
    if(e.message?.includes("磁盘文件"))throw e;
    throw Error("单元格图片未能通过文件校验，保存已中止，原件保留。");
  } finally {await fs.rm(dir,{recursive:true,force:true});}
}
