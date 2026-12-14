// Read-only structural inventory of the saved package. No document text, sheet
// names, formulas or external targets leave this module. Not a layout renderer.
import {listZip,readZipEntry} from './zip.mjs';
import {fail} from './errors.mjs';
import {crc32} from 'node:zlib';

const rules={
  docx:['word/document.xml','document'],
  xlsx:['xl/workbook.xml','workbook'],
  pptx:['ppt/presentation.xml','presentation'],
};
function count(xml,element){
  return (xml.match(new RegExp('<(?:[\\w.-]+:)?'+element+'(?=[\\s/>])','g'))??[]).length;
}
export function auditOffice(data,format){
  if(!Object.hasOwn(rules,format))fail('unsupported-format','Use a DOCX, XLSX or PPTX file.');
  const archive=listZip(data),entries=new Map(archive.entries.map(e=>[e.name,e]));
  if(entries.size!==archive.entries.length)fail('invalid-format','Duplicate package parts.');
  const names=[...entries.keys()],parts=pattern=>names.filter(name=>pattern.test(name));
  let remaining=32*1024*1024;
  function xml(name){
    const entry=entries.get(name);
    if(!entry || !entry.uncompressedSize)fail('invalid-format','Missing document part.');
    const limit=Math.min(remaining,12*1024*1024);
    if(entry.uncompressedSize>limit || (entry.method===0&&entry.compressedSize!==entry.uncompressedSize))
      fail('input-too-large','The document exceeds the XML inspection budget.');
    const bytes=readZipEntry(archive,entry,limit);
    remaining-=bytes.length;
    if(bytes.length!==entry.uncompressedSize || crc32(bytes)!==archive.buffer.readUInt32LE(entry.local+14) && !(archive.buffer.readUInt16LE(entry.local+6)&8))
      fail('invalid-format','The document part is damaged.');
    return bytes.toString('utf8').replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>/g,'');
  }
  const [main,root]=rules[format],content=xml(main);
  if(!count(xml('[Content_Types].xml'),'Types') || !count(content,root))fail('invalid-format','Unexpected document structure.');
  const result={format};
  if(format==='docx'){
    const comments=entries.has('word/comments.xml')?xml('word/comments.xml'):'';
    return {...result,sections:count(content,'sectPr'),tables:count(content,'tbl'),
      headers:parts(/^word\/header\d+\.xml$/).length,footers:parts(/^word\/footer\d+\.xml$/).length,
      comments:count(comments,'comment'),revisionMarks:count(content,'ins')+count(content,'del')+count(content,'moveFrom')+count(content,'moveTo')};
  }
  result.charts=parts(/^(xl|ppt)\/charts\/chart\d+\.xml$/).length;
  if(format==='xlsx'){
    const sheets=parts(/^xl\/worksheets\/[^/]+\.xml$/);
    Object.assign(result,{sheets:sheets.length,formulas:0,errorCells:0,conditionalFormats:0,
      pivots:parts(/^xl\/pivotTables\/pivotTable\d+\.xml$/).length});
    for(const part of sheets){
      const sheet=xml(part);
      result.formulas+=count(sheet,'f');
      result.conditionalFormats+=count(sheet,'conditionalFormatting');
      result.errorCells+=(sheet.match(/<(?:[\w.-]+:)?c\s[^>]*?\bt\s*=\s*["']e["'][^>]*>/g)??[]).length;
    }
  }else{
    const slides=parts(/^ppt\/slides\/[^/]+\.xml$/);
    Object.assign(result,{slides:slides.length,masters:parts(/^ppt\/slideMasters\/slideMaster\d+\.xml$/).length,
      layouts:parts(/^ppt\/slideLayouts\/slideLayout\d+\.xml$/).length,tables:0,pictures:0,emptySlides:0});
    for(const part of slides){
      const slide=xml(part);
      result.tables+=count(slide,'tbl');
      result.pictures+=count(slide,'pic');
      if(!count(slide,'(?:sp|pic|graphicFrame|cxnSp|contentPart)'))result.emptySlides++;
    }
  }
  return result;
}
