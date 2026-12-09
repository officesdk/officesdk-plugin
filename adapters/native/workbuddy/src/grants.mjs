// These dialogs run only after the user clicks the corresponding control in their editor.
import fs from 'node:fs';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {randomUUID} from 'node:crypto';
import {windowsChoice} from './native-file-actions.mjs';
import {data} from './common.mjs';
const run=promisify(execFile),file=()=>path.join(data,'file-consents.json');
const read=()=>fs.existsSync(file())?JSON.parse(fs.readFileSync(file(),'utf8')):{};
export const access=p=>read()[p];
function remember(p,value){const all=read();all[p]=value;const tmp=file()+'.'+randomUUID();fs.writeFileSync(tmp,JSON.stringify(all),{mode:0o600});fs.renameSync(tmp,file())}
async function dialog(mode,script,args=[]){
 if(process.platform==='win32'){
   const result=await windowsChoice(mode,args[0]);
   if(!result || (mode==='write' && result!=='allowed'))throw Error('已取消授权。');
   return result;
 }
 const {stdout}=await run('/usr/bin/osascript',['-e','on run argv','-e',script,'-e','end run',...args],{timeout:90000});
 return stdout.trim();
}
export async function selectExact(p){
 const answer=await dialog('open','return POSIX path of (choose file with prompt ("OfficeSDK：请选择此文件以授权读取和编辑草稿：" & return & item 1 of argv))',[p]);
 if(fs.realpathSync(answer)!==p||path.resolve(answer)!==p)throw Error('请选择请求中的同一份原件。');
 const s=fs.lstatSync(p);if(!s.isFile()||s.nlink!==1)throw Error('需要普通文件。');
 remember(p,{write:false});return {};
}
export async function allowOriginal(p){
 if(!access(p))throw Error('请先选择并授权此文件。');
 await dialog('write','display dialog ("允许 OfficeSDK 将此文件的编辑保存回原件？" & return & item 1 of argv) buttons {"取消","允许写回"} default button "允许写回" cancel button "取消" with title "OfficeSDK for WorkBuddy"',[p]);
 remember(p,{write:true});return {};
}
export async function chooseCopy(name){
 const answer=await dialog('save','return POSIX path of (choose file name with prompt "OfficeSDK：选择副本的位置和文件名" default name (item 1 of argv))',[name]);
 const p=path.join(fs.realpathSync(path.dirname(answer)),path.basename(answer));
 if(fs.existsSync(p)||path.extname(p).toLowerCase()!==path.extname(name).toLowerCase())throw Error('请选择同一格式的新文件名。');
 remember(p,{write:true});return p;
}
