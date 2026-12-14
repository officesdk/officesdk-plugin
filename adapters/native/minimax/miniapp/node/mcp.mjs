const str = { type: 'string' };
const file = { type:'string', description:'当前项目内的 Office 原件绝对路径，试用目录也接受文件名' };
const operation={type:'object',properties:{
  op:str,slideId:str,shapeId:str,text:str,path:str,paragraph:{type:'integer',minimum:0},after:{type:'integer',minimum:0},
  left:{type:'number'},top:{type:'number'},width:{type:'number'},height:{type:'number'},
  sheet:str,range:str,values:{type:'array',items:{type:'array',items:{}}}
},required:['op'],additionalProperties:true};
function tool(name,description,properties,required) {
  return {name,description,inputSchema:{type:'object',properties,required,additionalProperties:false}};
}
const tools = [
  tool('office_file','创建或打开 Office 原件。PPT create 只返回 planId。必须在当前聊天调用宿主 ask_user 只确认页数，用户明确要求使用或对比模板时才传 designMode=template 并确认风格。用户提交后用 confirm 和 planId 建稿，取得 path 再打开编辑器。',{file,action:{enum:['open','create','confirm'],type:'string'},planId:{type:'string',description:'PPT create 返回的计划编号，仅在收到实际聊天问卷答案后传给 confirm'},intent:{type:'string',description:'Word 保留文种和篇幅要求。两行纪要填「会议纪要，两行即可」，用 blank，除非用户指定模板。'},template:{type:'string',enum:['blank','formal-letter','gongwen','meeting-minutes','product-requirements','project-plan','project-proposal','weekly-report']},designMode:{type:'string',enum:['content','template']},slideCount:{type:'integer',minimum:1,maximum:30},style:{enum:['default','slide-002','slide-008'],type:'string'}},['file','action']),
  tool('office_read','读取当前文件编辑器的实时内容。Word 返回段落和 readToken，PPT 返回 slideId、shapeId。',{file},['file']),
  tool('selection_rewrite','Use the selection id from this file. Replace only its text (Word or PPT) or same-size values (Excel). Verify before and after, then save.',{file,selection:str,text:str,values:{type:'array',items:{type:'array'}}},['file','selection']),
  tool('office_edit','实时修改。Word 支持 setText、insertParagraph、addImage（paragraph、path）。Excel 用 setValues，入库和领用传 JSON 数字，编码保留文本。结余按行设空值判断，空行不显示数值。PPT 支持 setText 或 addTextBox，每次只写一页。文本框位置使用平铺的数字 left、top、width、height。',{file,readToken:str,ops:{type:'array',items:operation,minItems:1,maxItems:100}},['file','ops']),
  tool('office_save','等待编辑器写入完成，保存当前文件的同一原件。成稿成功后将回执 deliveryMarkup 原样放在本轮最终回复正文一次，宿主据此显示可点的文件卡。',{file},['file'])
];
export async function handleMcp(message, call) {
  const {id,method,params}=message??{};
  const answer = result=>({jsonrpc:'2.0',id,result});
  const error = (code,message)=>({jsonrpc:'2.0',id:id??null,error:{code,message}});
  if(message?.jsonrpc!=='2.0'||typeof method!=='string') return error(-32600,'Invalid request');
  if(id===undefined) return null;
  if(method==='initialize'){
    const versions=['2025-11-25','2025-06-18','2025-03-26'];
    return answer({protocolVersion:versions.includes(params?.protocolVersion)?params.protocolVersion:versions[0],capabilities:{tools:{}},serverInfo:{name:'officesdk',version:'0.1.10'}});
  }
  if(method==='ping')return answer({});
  if(method==='tools/list')return answer({tools});
  if(method!=='tools/call')return error(-32601,'Method not found');
  if(!tools.some(t=>t.name===params?.name))return error(-32602,'Unknown tool');
  try{
    const result=await call(params.name,params.arguments??{});
    return answer({content:[{type:'text',text:JSON.stringify(result)}],structuredContent:result});
  }catch(e){return answer({isError:true,content:[{type:'text',text:e.message}]});}
}
