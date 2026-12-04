import fs from 'node:fs/promises';
import path from 'node:path';
import {createReadStream} from 'node:fs';
import {createHash,randomUUID} from 'node:crypto';

const defaults={save:true,copy:false,print:false,focus:true,mode:false,update:true,slideshow:true};
export function toolbar(dataDir,updates,currentVersion) {
  const file=path.join(dataDir,'toolbar.json');
  async function choices(){
    try{
      const data=JSON.parse(await fs.readFile(file,'utf8'));
      return Object.fromEntries(Object.entries(defaults).map(([key,value])=>[key,typeof data[key]==='boolean'?data[key]:value]));
    }catch(e){if(e.code!=='ENOENT')throw e;return {...defaults}}
  }
  async function setChoice(id,enabled){
    if(!Object.hasOwn(defaults,id)||typeof enabled!=='boolean')throw Error('无效的工具栏设置');
    const state={...await choices(),[id]:enabled},tmp=file+'.'+randomUUID();await fs.writeFile(tmp,JSON.stringify(state),{mode:0o600});await fs.rename(tmp,file);return state;
  }
  // Offline releases are offered explicitly by placing the complete installer in this folder.
  // Do not infer a MiniMax release from the DSH version or automatically run an installer.
  let verified;
  async function latest(){
    let release;
    try{release=JSON.parse(await fs.readFile(path.join(updates,'release.json'),'utf8'))}catch{return null}
    const stable=/^(?:0|[1-9]\d{0,5})\.(?:0|[1-9]\d{0,5})\.(?:0|[1-9]\d{0,5})$/;
    if(!stable.test(release?.version)||!/^[a-f0-9]{64}$/.test(release.sha256))return null;
    const left=release.version.split('.').map(Number),right=currentVersion.split('.').map(Number);
    if((left[0]-right[0]||left[1]-right[1]||left[2]-right[2])<=0)return null;
    const name='OfficeSDK-MiniMax-'+release.version+'-macOS-arm64.zip';
    if(release.file!==name)return null;
    const file=path.join(updates,name);
    try{
      const st=await fs.lstat(file);
      if(!st.isFile()||!st.size)return null;
      const stamp=[st.dev,st.ino,st.size,st.ctimeMs,release.sha256].join(':');
      if(verified!==stamp){
        const hash=createHash('sha256');for await(const chunk of createReadStream(file))hash.update(chunk);
        if(hash.digest('hex')!==release.sha256)return null;
        verified=stamp;
      }
      return {version:release.version,file};
    }catch{return null}
  }
  return {choices,setChoice,latest};
}
