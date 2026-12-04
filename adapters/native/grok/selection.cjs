const fs = require('node:fs/promises');
const path = require('node:path');
const {randomUUID} = require('node:crypto');

function selectionTool() {
  return {name:'office_selection',description:'Read or revise a selection attached to the chat. Use the selectionId from the attachment. For Excel formatting use action=format and format only. Preserve values and formulas. Ask in chat if the desired format is unclear.',
    inputSchema:{type:'object',additionalProperties:false,required:['selectionId','action'],properties:{
      selectionId:{type:'string'}, action:{enum:['read','rewrite','format']}, text:{type:'string'},
      values:{type:'array',items:{type:'array'}},format:{type:'object'}
    }}};
}

function selectedRegions(vscode, ctx) {
  const regions=new Map();
  async function remove(id) {
    const region=regions.get(id);
    if(region){regions.delete(id);await fs.rm(region.note,{force:true}).catch(()=>{});}
  }
  return {
    async draft(doc, event) {
      const ref=event.references?.[0], instruction=event.instruction?.trim();
      if(!ref?.anchor || event.references.length!==1 || !instruction)return {ok:false,reason:'no-target'};
      const commands=await vscode.commands.getCommands(true);
      const attach=commands.includes('composer.addfilestocomposer');
      if(!attach && !commands.includes('workbench.action.chat.open'))return {ok:false,reason:'no-composer'};
      if(commands.includes('composer.getOrderedSelectedComposerIds')){
        const chats=await vscode.commands.executeCommand('composer.getOrderedSelectedComposerIds');
        if(Array.isArray(chats) && !chats.length && commands.includes('composer.focusComposer'))await vscode.commands.executeCommand('composer.focusComposer');
      }
      const id=randomUUID(), name=path.basename(doc.file);
      const dir=path.join((ctx.storageUri || ctx.globalStorageUri).fsPath,'office-selections');
      await fs.mkdir(dir,{recursive:true,mode:0o700});
      const note=path.join(dir,'OfficeSDK-'+name+'-'+id.slice(0,8)+'.md');
      const heading=/^zh(?:[-_]|$)/i.test(vscode.env?.language||'en')?'正在编辑 ':'Editing ';
      const content=heading+name+'\n'+instruction+'\n\nOfficeSDK selectionId: '+id+'\nUse office_selection to read this selection and apply the requested change.\n';
      await fs.writeFile(note,content,{flag:'wx',mode:0o600});
      regions.set(id,{doc,ref,note});
      try {
        if(attach)await vscode.commands.executeCommand('composer.addfilestocomposer',vscode.Uri.file(note),{useExactResource:true});
        else await vscode.commands.executeCommand('workbench.action.chat.open',{query:content,isPartialQuery:true});
        return {ok:true,drafted:true};
      } catch(error){await remove(id);throw error;}
    },
    async call(args) {
      const region=regions.get(args.selectionId);
      if(!region)throw Error('This selection has expired. Select the content again.');
      const {doc,ref}=region;
      const anchor=ref.anchor;
      if(args.action==='read')return {file:path.basename(doc.file),kind:ref.kind,anchor,original:ref.original,cells:ref.cells};
      if(region.busy)throw Error('This selection is already being edited.');
      region.busy=true;
      try {
        await doc.check();
        let result;
        if(args.action==='format' && ref.kind==='xlsx' && args.format && typeof args.format==='object' && !Array.isArray(args.format)){
          const allowed=['bold','italic','underline','color','background','fontSize','align','wrap','numberFormat'];
          if(!Object.keys(args.format).length || Object.keys(args.format).some(key=>!allowed.includes(key)))throw Error('Unsupported selection format.');
          result=await doc.command('rewrite',{...ref,id:args.selectionId,format:args.format});
        }else if(args.action==='rewrite' && (ref.kind==='xlsx'?Array.isArray(args.values):typeof args.text==='string')){
          result=await doc.command('rewrite',{...ref,id:args.selectionId,...(ref.kind==='xlsx'?{values:args.values}:{text:args.text})});
        }else throw Error('Choose a supported change for this selection.');
        await remove(args.selectionId);
        return result;
      }finally{region.busy=false;}
    },
    close(doc){for(const [id,r] of regions)if(r.doc===doc)void remove(id);}
  };
}
module.exports={selectionTool,selectedRegions};
