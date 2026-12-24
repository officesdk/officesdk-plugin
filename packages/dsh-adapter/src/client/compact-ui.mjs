import {officeIcon} from '../../../core/src/browser/office-brand.mjs';

// Use the shared paths without recoloring artwork in other desktop integrations.
export const graphiteIcon='data:image/svg+xml;base64,'+btoa(atob(officeIcon.split(',')[1]).replace('fill="#000"','fill="#41464B"'));

const zh={
  authorize:'允许修改原文件？',readOnly:'会话只读',pending:'修改尚未保存',failed:'保存失败',unwritten:'原文件未写入',
  overwrite:'覆盖其他程序的修改？',disk:'要保留哪个版本？',diskWarning:'磁盘上的文件已更新。使用磁盘版本会放弃当前未保存的修改。',
  diverged:'文件已在其他位置修改',mine:'你的版本',reloadWarning:'重新加载会放弃当前修改，建议先下载副本。',
  engineFail:'文档引擎下载失败',retryDownload:'重新下载',engineDone:'文档引擎已就绪',downloading:'已发起下载',
  timeout:'打开超时',fileMissing:'文件不可用',openFail:'打开失败',floating:'文档已在浮窗中打开',dock:'放回侧栏',show:'显示浮窗',
  changes:'本次改动内容',always:'自动应用常规修改',close:'关闭',remove:'移除这份草稿',
  name:'文件名',location:'保存位置',exists:'同名文件已存在',replaceWarning:'替换后，原有文件的内容将被覆盖。',both:'同时存在',
  back:'返回保存',laterRestart:'稍后重启',restart:'立即重启完成更新',
  manualRestart:'请保存文件，退出并重新打开 DSH，完成更新。'
};
const en={
  authorize:'Allow edits to the original?',readOnly:'Read-only session',pending:'Unsaved changes',failed:'Save failed',unwritten:'Original file unchanged',
  overwrite:'Overwrite external edits?',disk:'Which version do you want to keep?',diskWarning:'The file on disk changed. Using it will discard your unsaved edits.',
  diverged:'File changed elsewhere',mine:'Your version',reloadWarning:'Reloading discards your edits. Download a copy first.',
  engineFail:'Engine download failed',retryDownload:'Download again',engineDone:'Document engine ready',downloading:'Download started',
  timeout:'Opening timed out',fileMissing:'File unavailable',openFail:'Could not open file',floating:'Document open in another window',dock:'Dock document',show:'Show window',
  changes:'Proposed changes',always:'Auto-apply routine edits',close:'Close',remove:'Remove this draft',
  name:'File name',location:'Save to',exists:'File already exists',replaceWarning:'Replacing this file will overwrite its contents.',both:'Keep both',
  back:'Back to document',laterRestart:'Restart later',restart:'Restart to finish update',
  manualRestart:'Save your documents, then quit and reopen DSH to finish updating.'
};
export const compactLabels=t=>t?.('lang')==='en'?en:zh;

// Let the existing host write guard decide whether each name is available.
// Never pass overwrite for a numbered copy, even when two tabs save concurrently.
export async function saveNumberedCopy(stem,ext,write){
  for(let i=2;i<=1000;i++){
    try{return await write(stem+' ('+i+')'+ext,false);}
    catch(error){if(error?.code!=='officesdk/exists'||i===1000)throw error;}
  }
}
