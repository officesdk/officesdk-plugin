import {validateDocxOps} from './docx.mjs';
import {validatePptxOps} from './pptx.mjs';
import {columnLetters, parseRange, rangeText, validateXlsxOps} from './xlsx.mjs';

// Only content, never selection or focus. Keep machine IDs alongside human locations.
export function inspectRecords(suite, data) {
  const records=[];
  let clipped=false;
  if (suite==='document') {
    data.paragraphs.forEach(({text,style,table},paragraph)=>{
      records.push({location:{paragraph},label:'¶'+(paragraph+1),text,style,table});
    });
  } else if (suite==='presentation') {
    data.slides.forEach(({id:slideId,shapes},i)=>{
      const page=i+1;
      records.push({location:{page,slideId},label:'Slide '+page,text:''});
      for (const shape of shapes) {
        records.push({location:{page,slideId,shapeId:shape.id},label:'Slide '+page+' / '+(shape.name||shape.id),
          text:shape.text,type:shape.type,box:[shape.left,shape.top,shape.width,shape.height]});
      }
    });
  } else if (suite==='sheet') {
    for (const {name:sheet,cells} of data.sheets) {
      if (!cells) continue;
      if (cells.used && rangeText(cells.used)!==rangeText(cells.range)) clipped=true;
      cells.rows.forEach((row,i)=>row.forEach((cell,j)=>{
        const address=columnLetters(cells.range.column+j)+(cells.range.row+i+1);
        records.push({location:{sheet,address},label:sheet+'!'+address,text:cell.text,number:cell.number,
          formula:cell.formula,pending:cell.calculationPending,error:cell.error});
      }));
    }
  } else throw Error('UNSUPPORTED_FORMAT');
  return {records,clipped};
}

// Exact base-ten addition of the SDK's numeric primitives. Never parse displayed currency,
// percentages, localized text, dates or error strings as numbers.
export function decimalSum(numbers) {
  const terms=numbers.map(n=>{
    const [mantissa,exp='0']=String(n).split('e');
    const [whole,frac='']=mantissa.split('.');
    return {digits:BigInt(whole+frac),scale:frac.length-Number(exp)};
  });
  const scale=Math.max(0,...terms.map(t=>t.scale));
  const sum=terms.reduce((a,t)=>a+t.digits*10n**BigInt(scale-t.scale),0n);
  const digits=String(sum<0n?-sum:sum).padStart(scale+1,'0');
  const fraction=scale?digits.slice(-scale).replace(/0+$/,''):'';
  return (sum<0n?'-':'')+(scale?digits.slice(0,-scale):digits)+(fraction?'.'+fraction:'');
}

export function resolveFacts(files,definitions) {
  const lookup=new Map();
  for (const file of files) if (file.role==='source') {
    for (const item of file.records) lookup.set(item.ref,{...item,fileId:file.fileId,contentHash:file.contentHash});
  }
  const facts=new Map();
  let count=0;
  for (const {key,method,refs:explicit,areaFileId} of definitions) {
    const areaFile=areaFileId && files.find(f=>f.fileId===areaFileId && f.role==='source');
    let refs=explicit;
    if (areaFileId) {
      if (explicit || !areaFile?.area || method==='value') throw Error('SELECT_ONE_NUMERIC_AREA '+key);
      const region=parseRange(areaFile.area.range);
      if (!region || areaFile.records.length!==region.rowCount*region.columnCount) throw Error('INCOMPLETE_RANGE');
      refs=areaFile.records.map(item=>item.ref);
    }
    if (!refs?.length) throw Error('MISSING_SOURCE_REFERENCE '+key);
    count+=refs.length;
    if (count>2000) throw Error('TOO_MANY_INPUTS');
    if (facts.has(key) || new Set(refs).size!==refs.length) throw Error('DUPLICATE_FACT_OR_INPUT '+key);
    const inputs=refs.map(ref=>{
      const item=lookup.get(ref);
      if (!item) throw Error('UNKNOWN_SOURCE_REFERENCE '+ref);
      if (item.pending || item.error || !item.text?.trim() || /^#(REF!|DIV\/0!|NUM!|VALUE!|N\/A|NAME\?|NULL!|SPILL!|CALC!)$/i.test(item.text)) {
        throw Error('SOURCE_NOT_READY '+item.label);
      }
      return item;
    });
    let value;
    const numeric=inputs.every(i=>Number.isFinite(i.number));
    if (method==='value') {
      value=numeric?decimalSum([inputs[0].number]):inputs[0].text;
      if (inputs.some(i=>i.text!==inputs[0].text || i.number!==inputs[0].number)) {
        const e=Error('SOURCE_CONFLICT '+key);
        e.conflicts=inputs.map(({fileId,location,text,number})=>({fileId,location,text,number}));
        throw e;
      }
    } else {
      if (!numeric) throw Error('NUMERIC_CELLS_REQUIRED '+key);
      const numbers=inputs.map(i=>i.number);
      if (method==='sum') value=decimalSum(numbers);
      else if (method==='difference' && numbers.length===2) value=decimalSum([numbers[0],-numbers[1]]);
      else if (method==='min') value=String(Math.min(...numbers));
      else if (method==='max') value=String(Math.max(...numbers));
      else throw Error('INVALID_CALCULATION '+key);
    }
    if (value.length>4000) throw Error('FACT_TOO_LONG '+key);
    const evidence=areaFile?[{fileId:areaFileId,contentHash:areaFile.contentHash,location:areaFile.area,count:inputs.length}]:inputs;
    facts.set(key,{key,method,value,numeric,inputs:evidence});
  }
  return facts;
}

function interpolate(template,facts,cite=[]) {
  const keys=new Set(cite);
  for (const key of keys) if (!facts.has(key)) throw Error('UNKNOWN_FACT '+key);
  const literal=template.replace(/\{\{([A-Za-z][\w-]*)\}\}/g,'');
  if (/[{}]|\p{Nd}/u.test(literal)) throw Error('USE_FACT_PLACEHOLDERS_FOR_NUMBERS');
  const text=template.replace(/\{\{([A-Za-z][\w-]*)\}\}/g,(_,key)=>{
    const fact=facts.get(key);
    if (!fact) throw Error('UNKNOWN_FACT '+key);
    keys.add(key);
    return fact.value;
  });
  if (!keys.size) throw Error('MISSING_CITATION');
  return {text,keys:[...keys]};
}

export function prepareEdits(file,edits,facts) {
  if (!file || file.role!=='target' || !file.writable) throw Error('TARGET_NOT_AUTHORIZED');
  const byRef=new Map(file.records.map(r=>[r.ref,r]));
  const seen=new Set(),preview=[];
  const ops=edits.map(edit=>{
    const {at,box}=edit;
    const item=byRef.get(at);
    const append=file.suite==='document' && at==='append';
    if (!item && !append) throw Error('UNKNOWN_TARGET_REFERENCE '+at);
    if (seen.has(at) && !append) throw Error('DUPLICATE_DESTINATION '+at);
    seen.add(at);
    const {text,keys}=interpolate(edit.text,facts,edit.cite);
    const loc=item?.location;
    preview.push({at,location:loc??{append:true},before:item?.text,text,keys,box});
    if (file.suite==='document') {
      if (item?.table || box) throw Error('BODY_PARAGRAPH_REQUIRED');
      return append?{op:'insertParagraph',text,at:'end'}:{op:'setText',paragraph:loc.paragraph,text};
    }
    if (file.suite==='presentation') {
      if (!loc.shapeId && box) {
        const {left,top,width,height}=box;
        return {op:'addTextBox',slideId:loc.slideId,left,top,width,height,text};
      }
      if (!loc.shapeId || typeof item.text!=='string' || box) throw Error('TEXT_SHAPE_REQUIRED');
      return {op:'setText',slideId:loc.slideId,shapeId:loc.shapeId,text};
    }
    if (item.formula || box || /^[\s]*[=]/.test(text)) throw Error('PROTECTED_FORMULA_OR_UNSAFE_CELL');
    const fact=facts.get(/^\{\{([A-Za-z][\w-]*)\}\}$/.exec(edit.text)?.[1]);
    const asNumber=Boolean(fact?.numeric);
    const value=asNumber?(fact.method==='value'?fact.inputs[0].number:Number(text)):text;
    if (asNumber && fact.method!=='value' && (!Number.isFinite(value) || (!/e/i.test(text) && decimalSum([value])!==text))) {
      throw Error('CELL_PRECISION_LOSS');
    }
    return {op:'setValues',sheet:loc.sheet,range:loc.address,values:[[value]]};
  });
  const validators={document:validateDocxOps,presentation:validatePptxOps,sheet:validateXlsxOps};
  validators[file.suite](ops,file.data);
  return {file,ops,preview};
}

// Compare every visible non-derived value, including untouched locations. The Kit revision
// guard additionally covers uninspected changes between this check and the save.
export function verifyEdits(before,after,ops) {
  const fail=()=>{throw Error('READBACK_MISMATCH '+before.fileId)};
  if (before.suite==='document') {
    const expected=before.data.paragraphs.map(p=>p.text);
    for (const op of ops) {
      if (op.op==='setText') expected[op.paragraph]=op.text;
      else expected.push(op.text);
    }
    if (JSON.stringify(expected)!==JSON.stringify(after.data.paragraphs.map(p=>p.text))) fail();
    return;
  }
  const id=r=>JSON.stringify(r.location);
  const remaining=new Map(after.records.map(r=>[id(r),r]));
  for (const record of before.records) {
    const now=remaining.get(id(record)),loc=record.location;
    if (!now) fail();
    remaining.delete(id(record));
    if (before.suite==='presentation') {
      const change=ops.find(op=>op.op==='setText' && op.slideId===loc.slideId && op.shapeId===loc.shapeId);
      if (now.text!==(change?.text??record.text)) fail();
    } else {
      const change=ops.find(op=>op.sheet===loc.sheet && op.range===loc.address);
      if (record.formula!==now.formula || now.pending || now.error) fail();
      if (change) {
        const value=change.values[0][0];
        if (typeof value==='number'?now.number!==value:now.text!==value) fail();
      } else if (!record.formula && (now.text!==record.text || now.number!==record.number)) fail();
    }
  }
  for (const op of ops.filter(op=>op.op==='addTextBox')) {
    const added=[...remaining.values()].find(r=>r.location.slideId===op.slideId && r.text===op.text);
    if (!added) fail();
    remaining.delete(id(added));
  }
  if (remaining.size) fail();
}
