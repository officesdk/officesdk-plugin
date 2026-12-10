import fs from 'node:fs';
import {access} from './grants.mjs';
import os from 'node:os';
import path from 'node:path';
import {randomBytes} from 'node:crypto';
export const project=path.resolve(import.meta.dirname,'..');
const manifest=JSON.parse(fs.readFileSync(path.join(project,'package.json')));
export const native=manifest.host==='workbuddy';
export const runtime=JSON.parse(fs.readFileSync(path.join(os.homedir(),'.officesdk','workbuddy','settings.json'),'utf8'));
export const data=process.env.OFFICESDK_WORKBUDDY_DATA || path.join(os.homedir(),'.officesdk','workbuddy','state');
export const workspace=process.env.OFFICESDK_WORKBUDDY_WORKSPACE || (native ? path.join(os.homedir(),'Documents','OfficeSDK WorkBuddy') : path.join(path.dirname(data),'documents'));
export const port=Number(process.env.OFFICESDK_WORKBUDDY_PORT || runtime.port);
export const origin='http://127.0.0.1:'+port;
export const version=manifest.version;
export const jsonFile=name=>JSON.parse(fs.readFileSync(path.join(project,name),'utf8'));
export const engineVersion=jsonFile('vendor/kit-manifest.json').officeKit.version;
export function secret(){
  fs.mkdirSync(data,{recursive:true,mode:0o700});
  const file=path.join(data,'connector.key');
  if(!fs.existsSync(file)){
    const tmp=file+'.'+randomBytes(8).toString('hex');
    fs.writeFileSync(tmp,randomBytes(32).toString('hex'),{mode:0o600});
    try{fs.linkSync(tmp,file)}catch(e){if(e.code!=='EEXIST')throw e}finally{fs.unlinkSync(tmp)}
  }
  return fs.readFileSync(file,'utf8');
}
export const formats={document:'docx',spreadsheet:'xlsx',presentation:'pptx'};
export const templates={docx:'skills/shimo-docx/templates/gongwen.docx',xlsx:'templates/blank.xlsx',pptx:'skills/shimo-pptx/styles/default/template.pptx'};
export function confined(input,{create=false,ext}={}){
  if(typeof input!=='string' || !input.trim() || input.includes('\0'))throw Error('需要工作目录内的文件路径。');
  const root=fs.realpathSync(workspace), target=path.resolve(root,input);
  const actual=create?path.join(fs.realpathSync(path.dirname(target)),path.basename(target)):fs.realpathSync(target);
  if(!actual.startsWith(root+path.sep)&&!(actual===target&&access(actual)))throw Error('文件在授权工作目录之外：'+root);
  if(ext && path.extname(actual).slice(1).toLowerCase()!==ext)throw Error('文件扩展名与工具不匹配。');
  if(!create && (!fs.statSync(actual).isFile() || fs.statSync(actual).nlink!==1))throw Error('需要工作目录内的普通文件。');
  return actual;
}
