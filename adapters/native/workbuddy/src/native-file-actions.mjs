import {feedbackEmail} from './contact.mjs';
import osPath from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {randomUUID} from 'node:crypto';
import {readFile,realpath,writeFile,link,rm} from 'node:fs/promises';

const run=promisify(execFile);
export async function windowsChoice(mode, initial){
  if(!['open','save','write'].includes(mode))throw Error('Unknown file dialog');
  const script = [
    "$ErrorActionPreference='Stop'",
    'Add-Type -AssemblyName System.Windows.Forms',
    '[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)',
    '$value=$env:OFFICESDK_DIALOG_VALUE',
    mode==='write'
      ? 'if([Windows.Forms.MessageBox]::Show(("允许 OfficeSDK 保存回原件？" + [Environment]::NewLine + $value),"OfficeSDK","YesNo","Question","Button2") -eq "Yes"){Write-Output "allowed"}'
      : '$d=New-Object System.Windows.Forms.'+(mode==='save'?'Save':'Open')+'FileDialog; try{$d.FileName=$value; $d.RestoreDirectory=$true; if($d.ShowDialog() -eq "OK"){Write-Output $d.FileName}} finally{$d.Dispose()}'
  ].join(';');
  const {stdout}=await run('powershell.exe',['-NoProfile','-STA','-EncodedCommand',Buffer.from(script,'utf16le').toString('base64')],
    {env:{...process.env,OFFICESDK_DIALOG_VALUE:initial},windowsHide:true});
  return stdout.trim() || undefined;
}
async function nativeChoice(script,initial,mode='save'){
  if(process.platform==='win32')return windowsChoice(mode,initial);
  try{return (await run('/usr/bin/osascript',['-e',script,initial])).stdout.trim()}
  catch(e){if(/-128\)/.test(e.stderr||''))return;throw e}
}
export async function chooseCopyTarget(name){
  const proposed=osPath.basename(name,osPath.extname(name))+'-副本'+osPath.extname(name);
  const script='on run argv\nreturn POSIX path of (choose file name with prompt "OfficeSDK：另存为" default name (item 1 of argv))\nend run';
  const target=await nativeChoice(script,proposed);
  if(!target)return;
  if(osPath.extname(target).toLowerCase()!==osPath.extname(name).toLowerCase())throw Error('请保留原文件格式');
  return target;
}
export async function revealOriginal(original,{opaque=false,name=osPath.basename(original)}={}){
  let file=original;
  if(opaque){
    const script='on run argv\nreturn POSIX path of (choose file with prompt ("宿主未提供原件路径。请选中 " & item 1 of argv & " 以在访达中显示。"))\nend run';
    const picked=await nativeChoice(script,name,"open");
    if(!picked)return {cancelled:true};
    file=await realpath(picked);
    if(osPath.basename(file)!==name||!(await readFile(original)).equals(await readFile(file)))throw Error('所选文件与当前原件不一致');
  }
  if (process.platform === 'darwin') await run('/usr/bin/open', ['-R', file]);
  else if (process.platform === 'win32') await run('explorer.exe', [osPath.dirname(file)]);
  else await run('xdg-open', [osPath.dirname(file)]);
  return {revealed:true};
}
export async function copyFeedbackEmail(){
  function write(program,args=[]){
    return new Promise((resolve,reject)=>{
      const child=execFile(program,args,error=>error?reject(error):resolve());
      child.stdin.on('error',error=>{if(error.code!=='EPIPE')reject(error)});
      child.stdin.end(feedbackEmail);
    });
  }
  if(process.platform==='darwin')await write('/usr/bin/pbcopy');
  else if(process.platform==='win32')await write('clip.exe');
  else if(process.env.WAYLAND_DISPLAY)await write('wl-copy');
  else await write('xclip',['-selection','clipboard','-in']);
  return {copied:true};
}

// A user-created blank is independent of the original editor and its outstanding edits.
export async function createBlankOfficeFile(format, {templateDir, wordTemplate, folder, publish = publishNewFile}) {
  const stems = {docx:'未命名文档', xlsx:'未命名表格', pptx:'未命名演示文稿'};
  if (!Object.hasOwn(stems, format)) throw Error('不支持的文件类型');
  const bytes = await readFile(format === 'docx' ? wordTemplate : osPath.join(templateDir, 'blank.' + format));
  const name = stems[format];
  if (!folder) {
    const proposed = name + '.' + format;
    const target = await selectNewFile(proposed);
    if (!target) return {cancelled:true};
    if (osPath.extname(target).toLowerCase() !== '.' + format) throw Error('请保留 .' + format + ' 扩展名');
    try { await publish(target, bytes); }
    catch (e) { if (e.code === 'EEXIST') throw Error('文件名已存在，请选择新文件名。'); throw e; }
    return {path:target, name:osPath.basename(target)};
  }
  for (let number = 1; number <= 10000; number++) {
    const filename = (number === 1 ? name : name + ' (' + number + ')') + '.' + format;
    const target = osPath.join(folder, filename);
    try {
      await publish(target, bytes);
      return {path:target, name:filename};
    } catch (e) {
      if (!['EEXIST','exists','officesdk/exists'].includes(e.code)) throw e;
    }
  }
  throw Error('未能分配新文件名');
}
async function publishNewFile(target, bytes) {
  const temp = osPath.join(osPath.dirname(target), '.officesdk-' + randomUUID());
  await writeFile(temp, bytes, {flag:'wx', mode:0o600}).catch(async e => {
    if (e.code !== 'EEXIST') await rm(temp, {force:true});
    throw e;
  });
  try { await link(temp, target); }
  finally { await rm(temp, {force:true}); }
}
async function selectNewFile(proposed) {
  if (process.platform === 'darwin') {
    return nativeChoice('on run argv\nreturn POSIX path of (choose file name with prompt "OfficeSDK：新建文件" default name (item 1 of argv))\nend run', proposed);
  }
  if (process.platform === 'win32') return windowsChoice('save',proposed);
  try { return (await run('zenity',['--file-selection','--save','--title=OfficeSDK · 新建文件','--filename='+proposed])).stdout.trim(); }
  catch (e) { if (e.code === 1) return; throw e; }
}
