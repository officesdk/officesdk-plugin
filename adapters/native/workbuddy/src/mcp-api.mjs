import fs from 'node:fs';
import path from 'node:path';
import {origin,project,version,native,data} from './common.mjs';
import {tools,uiUri,mimeType,cardUri,legacyCardUris,legacyEditorUris,filePanelTools} from './tools.mjs';
import {cardFileIcons} from './card-file-icons.mjs';
import {titleIcons} from './suite-icons.mjs';
function log(event){fs.appendFileSync(path.join(data,'transport.log'),new Date().toISOString()+' '+event+'\n',{mode:0o600})}
const ui={csp:{frameDomains:[origin],resourceDomains:[origin],connectDomains:[origin]},prefersBorder:true};
const resource={uri:uiUri,name:'OfficeSDK 编辑器',mimeType,_meta:{ui}};
const fileResource={...resource,uri:cardUri,name:'OfficeSDK 文件卡'};
const resources=native?[resource,fileResource]:[resource];
const officeTypes={docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
async function readSavedFile(uri){
  const url=new URL(uri), match=/^\/([0-9a-f]{64})\/([^/]+)$/.exec(url.pathname);
  if(url.hostname!=='saved'||!match||url.search||url.hash)throw Error('未知文件资源。');
  const response=await fetch(origin+'/edit/'+match[1]+'/original');
  if(!response.ok)throw Error('原件已移动或不可读取。');
  const name=decodeURIComponent((response.headers.get('content-disposition')||'').split("filename*=UTF-8''")[1]||'');
  const mimeType=officeTypes[path.extname(name).slice(1).toLowerCase()];
  if(!mimeType||name!==decodeURIComponent(match[2])){await response.body.cancel();throw Error('文件资源不匹配。')}
  const maxBytes=100*1024*1024, chunks=[];let size=0;
  for await(const chunk of response.body){size+=chunk.length;if(size>maxBytes)throw Error('超过宿主附件大小限制，请在右侧编辑器下载。');chunks.push(chunk)}
  return {contents:[{uri,mimeType,blob:Buffer.concat(chunks).toString('base64')}]};
}
export async function handleMcp(m,rpc){
  const p=m.params||{};
  switch(m.method){
    case 'initialize':log('initialize '+String(p.clientInfo?.name??'').slice(0,70));return {protocolVersion:['2025-11-25','2025-06-18','2025-03-26','2024-11-05'].includes(p.protocolVersion)?p.protocolVersion:'2025-11-25',capabilities:{tools:{},resources:{},extensions:{'io.modelcontextprotocol/ui':{mimeTypes:[mimeType]}}},serverInfo:{name:'officesdk-workbuddy',version},instructions:native?'办公文件默认使用本服务。打开已有原件使用 office_open。意图明确即用对应 create 打开右侧工作区，聊天交付卡仅由 office_file_card 返回。PPT 先 presentation_plan，接着调用宿主 AskUserQuestion 原样展示计划中的问题。默认只确认页数，用户明确要求选用或比较模板时才询问风格。用户提交后再 presentation_create。生成过程中逐段、逐块或逐页写入真实编辑器，完成后保存。所有工作完成并分别保存后，最后逐份调用 office_file_card，第一张卡用 summary 携带写给用户的交付正文，所有卡共用 replyId 和实际文件数 replyFileCount。最后一张卡成功后直接结束本轮，后面不追加正文。有失败则告知用户。只打开查看时也在最后交付。所有路径相对 office_status 返回的工作目录。在对应编辑器上用 document_、spreadsheet_ 或 presentation_ 工具读写。':'在对应编辑器上使用 document_、spreadsheet_ 或 presentation_ 工具读写，完成后保存原件。'};
    case 'ping':return {};
    case 'tools/list':log('tools/list');return {tools};
    case 'resources/list':return {resources};
    case 'resources/templates/list':return {resourceTemplates:[]};
    case 'resources/read':{
      if(native && typeof p.uri==='string' && p.uri.startsWith('officesdk-selection://')){
        const selected=await rpc('office_selection',{reference:p.uri});
        return {contents:[{uri:p.uri,mimeType:'application/json',text:JSON.stringify(selected)}]};
      }
      if(native && typeof p.uri==='string' && p.uri.startsWith('officesdk-file://saved/'))return readSavedFile(p.uri);
      const currentUri=native && legacyCardUris.includes(p.uri)?cardUri:native && legacyEditorUris.includes(p.uri)?uiUri:p.uri;
      const entry=resources.find(value=>value.uri===currentUri);if(!entry)throw Error('Unknown resource');
      log('resources/read');const file=entry.uri===uiUri?'widget.html':'saved-file.html';
      const html=fs.readFileSync(path.join(project,'web',file),'utf8')
        .replace('/* workbuddy-file-tab */',()=>fs.readFileSync(path.join(project,'web/file-tab.js'),'utf8'));
      const text=entry.uri===cardUri?html.replace('<!--suite-icons-->',JSON.stringify(cardFileIcons)).replace('<!--office-preview-origin-->',origin):html.replace('<!--title-icons-->',JSON.stringify(titleIcons)).replace('<!--display-mode-control-->',native?'':'<button id="expand">全屏</button>');
      return {contents:[{...entry,uri:p.uri,text}]};
    }
    case 'tools/call':{
      const def=tools.find(t=>t.name===p.name);if(!def)throw Error('Unknown tool');
      try{
        const v=await rpc(def.name,p.arguments||{});log('ok '+def.name);
        if(def.name==='office_workspace_tabs')return {content:[],_meta:v};
        const {launch,panelStableId,downloadUrl,cardPath,cardMode,cardDocument,autoLaunch,cardGroup,cardCount,...result}=v;
        if(!native)return {content:[{type:'text',text:JSON.stringify(result)}],structuredContent:result,...(def._meta&&{_meta:{...def._meta,...(launch&&{launch})}})};
        delete result.editorUrl;
        if(launch)result.fileName=result.name;
        const document=launch?new URL(launch).pathname.split('/')[2]:cardDocument;
        const responseMeta={...def._meta};
        if(def._meta?.ui?.resourceUri===uiUri && launch){
          responseMeta.launch=launch;
          if(filePanelTools.has(def.name))responseMeta.panelTool=def.name;
          if(def.name!=='office_editor_view' && !result.permission) result.next='工作区已请求打开。完成本轮全部工作并保存后调用 office_file_card 交付。';
          // WorkBuddy also reads fileId/fileUrl as an Ardot replay target.
          // Use the same neutral identity for the live panel and the stored artifact.
          result.stableId=panelStableId;
          responseMeta['workbuddy.ai/artifact']={stableId:panelStableId,title:result.fileName};
        }else if(def._meta?.ui?.resourceUri===cardUri && document){
          const reader=downloadUrl?new URL(downloadUrl).pathname.split('/')[2]:document;
          const summary=typeof p.arguments?.summary==='string'?p.arguments.summary.trim().slice(0,2000):'';
          Object.assign(responseMeta,{document,autoLaunch,cardGroup,cardCount,...(summary&&{summary}),fileUri:'officesdk-file://saved/'+reader+'/'+encodeURIComponent(result.fileName)});
        }else if(downloadUrl){
          result.next='已写回原件。整项任务完成且所有成品都已保存后，逐份调用 office_file_card 交付。';
        }
        return {content:[{type:'text',text:JSON.stringify(result)}],structuredContent:result,...(def._meta&&{_meta:responseMeta})};
      }catch(e){log('failed '+def.name);return {isError:true,content:[{type:'text',text:e.message}]}}
    }
    default:throw Object.assign(Error('Method not found'),{code:-32601});
  }
}
