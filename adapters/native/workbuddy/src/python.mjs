import {runtime} from './common.mjs';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
const execute=promisify(execFile);
export async function runPython(args, options) {
  const commands=process.platform==='win32' ? [['py.exe','-3'],['python.exe'],['python3.exe']] : [['/usr/bin/python3'],['python3']];
  if(process.platform==='win32' && runtime.python)commands.unshift([runtime.python]);
  for(const [file,...prefix] of commands){
    try{return await execute(file,[...prefix,'-X','utf8',...args],{windowsHide:true,...options});}
    catch(error){if(error.code!=='ENOENT')throw error;}
  }
  throw Error('OfficeSDK 需要 Python 3。请安装后重试。');
}
