import {outcomeLine} from './workspace-recovery.mjs';
import {locate} from './workspace-batch.mjs';
import {digest} from './workspace-links.mjs';

// A narrow recipe for an unambiguous column total and an optional verbatim note.
// Resolve all opaque refs locally. The model never supplies data, IDs or computed figures.
function requireOne(items,code) {
  if (items.length!==1) throw Error(code);
  return items[0];
}

export function sumInputs(book,items) {
  if (book.clipped || book.sheets.length!==1 || !items.length || items.length>2000 ||
      items.some(r=>r.pending || r.error || r.formula || r.truncated ||
        /^(?:grand\s*total|sub[- ]?total|total|合计|总计|小计)[:：]?$/iu.test(r.text?.trim())))
    throw Error('EXPLICIT_NUMERIC_RANGE_REQUIRED');
  const numbers=items.filter(r=>Number.isFinite(r.number));
  const col=cell=>cell.location.address.match(/^[A-Z]+/)[0];
  const columns=new Set(numbers.map(col));
  if (columns.size!==1) throw Error('SINGLE_NUMERIC_COLUMN_REQUIRED');
  const column=items.filter(r=>columns.has(col(r)));
  const header=column[0];
  const top=Number(header.location.address.match(/\d+$/)[0]);
  if (column.some((r,i)=>r.location.address!==col(header)+(top+i)) ||
      numbers.length!==column.length-1 || header.number!==undefined || !header.text?.trim() ||
      column.slice(1).some(r=>!Number.isFinite(r.number) || /[%％]/.test(r.text)))
    throw Error('EXPLICIT_NUMERIC_RANGE_REQUIRED');
  return numbers;
}

function validate(args) {
  const {workbook,notes,presentation,newDocument,oldTotalText,oldNoteText,unit='',slide=1}=args;
  const path=(name,ext)=>typeof name==='string' && !name.includes('\0') && name.toLowerCase().endsWith(ext);
  if (!path(workbook,'.xlsx') || (notes!=null && !path(notes,'.docx')) ||
      (presentation!=null && !path(presentation,'.pptx')) || (newDocument!=null && !path(newDocument,'.docx')) ||
      !(presentation || newDocument) || !Number.isSafeInteger(slide) || slide<1 ||
      typeof unit!=='string' || !/^[\p{L}\p{Sc} ]{0,20}$/u.test(unit)) throw Error('EXPLICIT_SYNC_INPUTS_REQUIRED');
  if (/[{}]/.test((oldTotalText??'')+(oldNoteText??''))) throw Error('USE_ORIGINAL_SLIDE_TEXT');
  if (presentation && (!oldTotalText?.trim() || (notes && !oldNoteText?.trim()) ||
      (notes && oldTotalText===oldNoteText))) throw Error('EXACT_PLACEHOLDERS_REQUIRED');
}

export function syncInputs(args) {
  validate(args);
  if (args.folder) {
    if (typeof args.folder!=='string' || /[\0\\]/.test(args.folder) || args.folder.split('/').includes('..'))
      throw Error('EXPLICIT_FOLDER_REQUIRED');
    const folder=args.folder.replace(/\/+$/,'');
    args={...args};
    for (const key of ['workbook','notes','presentation','newDocument']) if (args[key]) {
      if (!args[key].includes('/')) args[key]=folder+'/'+args[key];
      else if (args[key].slice(0,args[key].lastIndexOf('/'))!==folder) throw Error('FOLDER_MISMATCH '+key);
    }
  }
  return args;
}

export async function syncWorkspace(args,run,create,{link,remember}={}) {
  const {workbook,notes,presentation,newDocument,oldTotalText,oldNoteText,unit='',slide=1}=link??syncInputs(args);
  const files=[{path:workbook,role:'source'}];
  if (notes) files.push({path:notes,role:'source'});
  if (presentation) files.push({path:presentation,role:'target'});
  if (link && newDocument) files.push({path:newDocument,role:'target'});
  const selected=await run({action:'select',files});
  const {workspaceId}=selected;
  const call=(action,params={})=>run({action,workspaceId,...params});
  async function records(file) {
    if (file.records>2000) throw Error('EXPLICIT_RANGE_REQUIRED '+file.name);
    const rows=[];
    for (let offset=0;offset<file.records;offset+=50)
      rows.push(...(await call('search',{fileId:file.fileId,limit:50,offset})).hits);
    return rows;
  }
  let created;
  try {
    const [book]=selected.files;
    if(link) {
      const outputs=selected.files.filter(f=>f.role==='target');
      if(outputs.length!==link.outputs.length || outputs.some((f,i)=>!f.diskHash||f.diskHash!==link.outputs[i]))
        throw Error('SYNC_TARGET_CHANGED 目标文件已被修改，未覆盖。请先核对目标。');
    }
    const rows=await records(book);
    const cells=sumInputs(book,rows);
    const first=cells[0].location.address;
    const header=rows.find(r=>r.location.address.replace(/\d+$/,'')===first.replace(/\d+$/,''));
    const layout=digest(JSON.stringify([book.sheets[0].name,first,header.text]));
    if(link && link.layout!==layout)throw Error('SYNC_SOURCE_CHANGED 工作表、表头或列位置已变化，请重新指定数据。');
    const facts=[{key:'total',method:'sum',refs:cells.map(r=>r.ref)}];
    const evidence=[{path:workbook,location:cells[0].label+':'+cells.at(-1).location.address,method:'SUM'}];
    if (notes) {
      const note=requireOne((await records(selected.files[1])).filter(r=>r.text?.trim()),'SINGLE_NOTE_REQUIRED');
      if (note.table || note.truncated) throw Error('EXPLICIT_PARAGRAPH_REQUIRED');
      facts.push({key:'note',method:'value',refs:[note.ref]});
      evidence.push({path:notes,location:note.label});
    }
    const total='{{total}}'+(unit.trim()?' '+unit.trim():'');
    const targets=[];
    let positions;
    if (presentation) {
      const ppt=selected.files[notes?2:1], shapes=await records(ppt);
      const shape=(text,i)=>requireOne(shapes.filter(r=>r.location.page===slide && r.location.shapeId &&
        !r.truncated && typeof r.text==='string' && (link?digest(r.text)===link.bindings[i]:r.text===text)),
        link?'SYNC_POSITION_CHANGED 请核对原来的文本框。':'UNIQUE_PLACEHOLDER_REQUIRED '+text).ref;
      const edits=[{at:shape(oldTotalText,0),text:total}];
      if (notes) edits.push({at:shape(oldNoteText,1),text:'{{note}}'});
      positions=edits.map(e=>locate({...ppt,rows:shapes},shapes.find(r=>r.ref===e.at)));
      targets.push({fileId:ppt.fileId,edits});
    }
    // Prove the data is valid before creating even a blank file.
    if(link && newDocument){
      const doc=selected.files.at(-1), paragraphs=await records(doc);
      const edits=(notes?[total,'{{note}}']:[total]).map((text,i)=>{
        const dest=requireOne(paragraphs.filter(r=>r.location.paragraph===i && !r.table &&
          !r.truncated && digest(r.text)===link.bindings[i]),'SYNC_POSITION_CHANGED 请核对原来的段落。');
        return {at:dest.ref,text};
      });
      targets.push({fileId:doc.fileId,edits});
    }else if (newDocument) {
      await call('calculate',{facts});
      const doc=await create(workspaceId,newDocument);
      created=newDocument;
      const blank=requireOne(await records(doc),'EXPECTED_BLANK_DOCUMENT');
      if (blank.text || doc.unsaved) throw Error('NEW_DOCUMENT_CHANGED');
      const edits=[{at:blank.ref,text:total}];
      if (notes) edits.push({at:'append',text:'{{note}}'});
      targets.push({fileId:doc.fileId,edits});
    }
    const plan=await call('plan',{facts,targets});
    if(remember || link){
      const bindings=plan.targets[0].edits.map(e=>digest(e.text));
      if(link && bindings.every((h,i)=>h===link.bindings[i]))
        return {status:'unchanged',summary:'来源与目标内容一致，无需写入。',files:[presentation,newDocument].filter(Boolean)};
      remember?.({workbook,notes,presentation,newDocument,unit,slide,layout,bindings,positions});
    }
    const report=await call('apply',{planId:plan.planId,confirmed:true});
    const sources=evidence.map((e,i)=>({...e,role:'source',readOnly:true,value:plan.facts[i].value,
      ...(!i && unit && {unit:unit.trim()}),unsaved:selected.files[i].unsaved}));
    const destinations=[presentation,newDocument].filter(Boolean);
    const receipts=report.targets.map((r,i)=>({...r,role:'target',readOnly:false,
      ...(created && destinations[i]===created && {created:true}),
      output:r.status==='saved'?plan.targets[i].edits.map(edit=>edit.text):[]}));
    // Report the two roles separately, including locations even if the model
    // shortens a citation. Never turn an uncertain save into a success label.
    const summary=[
      ...sources.map(s=>'只读来源（未写入） '+s.path+' · '+s.location+(s.method?' · '+s.method:'')+
        (s.unsaved?' · 未保存版本':'')),
      ...receipts.map((r,i)=>r.status==='saved'?'已保存目标 '+destinations[i]:outcomeLine(r,destinations[i]))
    ].join('\n');
    return {status:report.status,summary,sources,created,targets:receipts,error:report.error};
  } catch(error) {
    if (created || error.created) return {status:'stopped',created:created??error.created,error:error.message,
      summary:'同步已停止。已新建「'+(created??error.created)+'」，请核对正文和保存状态。',unfinished:[presentation,newDocument].filter(Boolean)};
    throw error;
  } finally {
    await call('close').catch(error=>{
      // An unsuccessful attach already released its reservations.
      if (error.message!=='WORKSPACE_NOT_IN_THIS_CHAT') throw error;
    });
  }
}
