import {jsonFile,native} from './common.mjs';
export const legacyEditorUri='ui://officesdk/workbuddy-editor-v1';
export const legacyEditorUris=[legacyEditorUri,'ui://officesdk/workbuddy-editor-v2','ui://officesdk/workbuddy-editor-v3','ui://officesdk/workbuddy-editor-v4','ui://officesdk/workbuddy-editor-v5','ui://officesdk/workbuddy-editor-v6','ui://officesdk/workbuddy-editor-v7','ui://officesdk/workbuddy-editor-v8','ui://officesdk/workbuddy-editor-v9','ui://officesdk/workbuddy-editor-v10','ui://officesdk/workbuddy-editor-v11','ui://officesdk/workbuddy-editor-v12','ui://officesdk/workbuddy-editor-v13'];
export const uiUri=native?'ui://officesdk/workbuddy-editor-v14':legacyEditorUri;
export const mimeType='text/html;profile=mcp-app';
const meta={ui:{resourceUri:uiUri},'ui/resourceUri':uiUri};
export const legacyCardUris=['ui://officesdk/saved-file-v1','ui://officesdk/preview-card-v2','ui://officesdk/preview-card-v3','ui://officesdk/preview-card-v4','ui://officesdk/preview-card-v5','ui://officesdk/preview-card-v6','ui://officesdk/preview-card-v7','ui://officesdk/preview-card-v8','ui://officesdk/preview-card-v9','ui://officesdk/preview-card-v10','ui://officesdk/preview-card-v11','ui://officesdk/preview-card-v12','ui://officesdk/preview-card-v13'];
export const cardUri='ui://officesdk/preview-card-v14';
const fileMeta={ui:{resourceUri:cardUri},'ui/resourceUri':cardUri,workbuddy:{ui:{launchSurface:'inline'}}};
const panelMeta={...meta,workbuddy:{ui:{launchSurface:'panel'}}};
const str={type:'string'};
export const filePanelTools=new Set(['office_open','document_create','spreadsheet_create','presentation_create']);
function schema(item){
  const result={...item};
  if(typeof result.required==='boolean')delete result.required;
  if(result.properties){
    const fields=Object.entries(result.properties);
    result.required=fields.filter(([,v])=>v.required===true).map(([k])=>k);
    result.properties=Object.fromEntries(fields.map(([k,v])=>[k,schema(v)]));
  }
  if(result.type==='json')delete result.type;
  if(result.items)result.items=schema(result.items);
  return result;
}
const describe={
  create:'按随包模板新建同格式原件，返回 OfficeSDK 编辑器。请等待页面就绪后读写。',
  read:'从当前可视编辑器读取文件，包括未保存的手改。Word 同时返回用于修改的 readToken。',
  edit:'在已打开的同一文件中执行局部编辑，保留操作范围之外的内容。',
  save:'先交付当前编辑器输入，再保存回同一原件。',
  undo:'按 editId 撤销一批 PPT 修改。',
  styles:'显示发布包随附的 PPT 风格和模板。',rewrite:'用编辑器传入的一次性选区 ID 精确改写。'
};
function tool(name,description,fields,required,hasUI=false){
  return {name,description,inputSchema:{type:'object',properties:fields,required,additionalProperties:false},...(hasUI?{_meta:native?fileMeta:meta}:{})};
}
const supported = new Set(['presentation_create','presentation_suggest_styles','presentation_read','presentation_edit','presentation_undo','presentation_save','document_create','document_read','document_edit','document_save','spreadsheet_create','spreadsheet_read','spreadsheet_edit','spreadsheet_save','selection_rewrite']);
export const tools=jsonFile('vendor/tools.json').filter(t=>supported.has(t.name)).map(({name,parameters})=>{
  const op=name.split('_').at(-1),s=schema({type:'object',properties:parameters});
  if(native && s.properties.path) s.properties.path.description='OfficeSDK 工作目录中的相对文件名（含扩展名）；用户指定原件完整路径时使用该路径。';
  const details=native && ({spreadsheet_edit:'在编辑器内更新原表。入库和领用用 JSON 数字，编码保留文本。台账预留行先用 COUNTA 判断本行是否有输入，空行显示空白，不重复显示上行余额。',selection_rewrite:'用户从工作区选区提交后直接调用。selection 使用 office_selection 返回的一次性 id，Word 或 PPT 传替换文本 text，Excel 传与选区同尺寸的二维 values。编辑器直接替换并记录修改详情，applied 为 true 表示已写入。',spreadsheet_create:'日常预算、排班、台账等表格成品默认用此工具创建 XLSX，使用 spreadsheet_read、spreadsheet_edit 和 spreadsheet_save 编辑保存。',document_create:'日常通知、报告、纪要等文稿成品默认用此工具创建 DOCX。intent 保留用户要求和行数，普通文稿用 A4 blank。用户只要两行纪要或每项一行且未要求表格或模板时，document_create 必须传 template=blank，intent 保留原话和行数，省略 meetingDecisionCount。每项决定只写一段，不添加标题和空栏。按段 document_edit，完成后 document_save。',document_edit:'实时局部修改。addImage 需要本机 PNG/JPEG 路径及 paragraph 与 readToken，或 paragraphRef。',presentation_create:'仅在用户提交 WorkBuddy 原生 AskUserQuestion 的方案后调用。传入 planId、userConfirmed、所选 slideCount，仅模板模式另传 style，打开右侧并创建原件。',presentation_edit:'在当前演示中逐页写入，completedSlideIds 为本批已写完的页面 ID，返回完成页数。',presentation_suggest_styles:'列出可用于页数和风格确认的随包样式。'}[name]);
  const description=native && op==='save'?'保存当前原件。整项任务完成、所有成品都已保存后，再逐份调用 office_file_card 交付。':details||describe[op];
  const result=tool(name,description,s.properties,s.required,op==='create'||(!native && op==='styles'));
  if(native && op==='create')result._meta=panelMeta;
  if(native && name==='selection_rewrite')result.inputSchema.properties.selection.description='office_selection 返回的选区 id。';
  if(native && name==='presentation_create'){
    Object.assign(result.inputSchema.properties,{planId:str,userConfirmed:{type:'boolean',enum:[true]}});
    result.inputSchema.required=[...new Set([...result.inputSchema.required.filter(k=>k!=='style'),'planId','userConfirmed','slideCount'])];
  }
  return result;
});
const openTool=tool('office_open','在聊天中打开、查看或修改现有 DOCX、XLSX、PPTX 的默认入口，打开同一原件的右侧 OfficeSDK 编辑器。相对路径基于 OfficeSDK 工作目录。查看或编辑期间只打开工作区。任务完成后调用 office_file_card 交付。',{path:{...str,description:'如果用户只给文件名，直接传此文件名；已经提供原件完整路径时传完整路径。'},mode:{type:'string',enum:['edit','view']}},['path'],true);
if(native)openTool._meta=panelMeta;
tools.unshift(openTool);
tools.push(tool('office_save_as','当前草稿另存为新文件，同格式。',{path:str,target:str},['path','target']),
  tool('office_selection',native?'收到「正在编辑 文件名」时，用文件名及 reference（消息所附选区 URI）读取提交时的原文和一次性 id，再调用 selection_rewrite。仅见文件名和提示词时传入 instruction 原文。旧消息的局部修改序号可用 number 查询。':'读取指定编辑器的当前选区。',{path:str,...(native?{reference:{type:'string',description:'消息携带的 officesdk-selection:// 选区引用'},instruction:{type:'string',description:'用户在文件引用下发送的完整提示词'},number:{type:'integer',minimum:1,description:'局部修改后的十进制序号。'}}:{})},['path']),
  tool('office_status','显示插件、引擎、Skills 版本及授权的工作目录。',{},[]));
if(native)tools.push({...tool('office_file_card','本轮的最终交付操作。完成全部任务并保存所有成品后，对每份原件调用一次。同一回复共用一个 replyId 并传入成品总数 replyFileCount。只查看已有原件时也在最后交付。',{path:str,mode:{type:'string',enum:['edit','view']}},['path']),_meta:fileMeta});
if(native){
  for(const t of tools.filter(t=>t._meta?.ui?.resourceUri===cardUri)){
    Object.assign(t.inputSchema.properties,{
      summary:{type:'string',maxLength:2000,description:'显示在文件卡上方的最终交付说明，使用纯文本。多文件只在第一张卡填写，成功后结束回复。'},
      replyId:{type:'string',description:'本次请求共用的 UUID。'},
      replyPaths:{type:'array',items:str,minItems:1,description:'同一回复交付多份文件时，列出全部原件路径。'},
      replyFileCount:{type:'integer',minimum:1,description:'该回复中交付的不同文件总数。'}
    });
  }
  const appOnly={visibility:['app']};
  for(const panel of tools.filter(t=>filePanelTools.has(t.name))){
    const input=panel.inputSchema;
    input.properties.resumeDocument={type:'string',pattern:'^[0-9a-f]{64}$',description:'仅由文件卡回到已有原件时传入。'};
    input.properties.focus={type:'boolean'};
    if(input.required.length>1){
      input.anyOf=[{required:[...input.required]},{required:['resumeDocument']}];
      input.required=['path'];
    }
  }
  tools.push({...tool('office_workspace_tabs','当前 WorkBuddy 聊天的文件页签。',{session:str,document:str,panelTool:{type:'string',enum:[...filePanelTools]},action:{type:'string',enum:['open','close','list','target']}},['session','action']),_meta:{ui:appOnly}});
  tools.push({...tool('office_claim_launch','检查是否应在当前会话首次自动打开编辑器。',{ticket:str},['ticket']),_meta:{ui:appOnly}});
  tools.push({...tool('office_card_reveal','定位当前文件卡的原件。',{document:str},['document']),_meta:{ui:appOnly}});
  tools.push({...tool('office_editor_view','在右侧打开文件卡指定的 OfficeSDK 编辑器。',{document:str,focus:{type:'boolean'}},['document']),_meta:{...panelMeta,ui:{...panelMeta.ui,...appOnly}}});
}
if(native) tools.push(tool('presentation_plan','新建汇报演示、幻灯片、培训课件的默认入口，默认按内容自由排版。只有用户明确指定或比较模板时才传 designMode=template。用 AskUserQuestion 原样提问并确认页数，等待用户提交才建稿。',{path:str,slideCount:{type:'integer',minimum:1,maximum:400},designMode:{type:'string',enum:['content','template']},style:str,reason:str},['path','slideCount']));
export {meta};
