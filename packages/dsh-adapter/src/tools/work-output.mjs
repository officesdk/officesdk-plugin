// Only for new checkpointed drafts. Existing documents always go through their live editor.
import {readFile} from 'node:fs/promises';
import {listZip,readZipEntry,zip} from '../../../core/src/zip.mjs';
import {auditOffice} from '../../../core/src/office-audit.mjs';
import {requireValue} from '../host/work-records.mjs';

const xml=value=>String(value).replace(/[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu,'')
  .replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
const short=(value,n)=>typeof value==='string' && value.trim().length>0 && value.length<=n;

export function validateUnit(format,data){
  if(format==='xlsx'){
    const rows=data?.rows;
    requireValue(Array.isArray(rows) && rows.length>0 && rows.length<=30 && rows.every(row=>
      Array.isArray(row) && row.length>0 && row.length<=26 && row.length===rows[0].length &&
      row.every(v=>Number.isFinite(v)||typeof v==='string' && v.length<=500)),'表格批次行列不规整。');
    return {rows};
  }
  const ppt=format==='pptx';
  requireValue(short(data?.title,ppt?26:100) && Array.isArray(data.lines) && data.lines.length>0 &&
    data.lines.length<=(ppt?5:12) && data.lines.every(line=>short(line,ppt?58:800)),'标题或正文不符合篇幅要求。');
  return {title:data.title,lines:data.lines};
}

function word(sections){
  function paragraph(text,heading){
    const props=heading?'<w:keepNext/><w:spacing w:before="320" w:after="160"/><w:outlineLvl w:val="0"/>':'<w:spacing w:after="120" w:line="360"/>';
    return '<w:p><w:pPr>'+props+'</w:pPr><w:r><w:rPr>'+(heading?'<w:b/><w:color w:val="194B85"/><w:sz w:val="32"/>':'<w:sz w:val="22"/>')+
      '</w:rPr><w:t xml:space="preserve">'+xml(text)+'</w:t></w:r></w:p>';
  }
  return sections.map(s=>paragraph(s.title,true)+s.lines.map(t=>paragraph(t,false)).join('')).join('');
}

function sheet(parts,units){
  const rows=units.flatMap(s=>s.rows), columns=rows[0].length;
  const address=(col,row)=>String.fromCharCode(65+col)+(row+1);
  const body=rows.map((row,i)=>'<row r="'+(i+1)+'">'+row.map((v,j)=>'<c r="'+address(j,i)+'" '+
    (typeof v==='number'?'t="n"><v>'+v+'</v>':'t="inlineStr"><is><t xml:space="preserve">'+xml(v)+'</t></is>')+'</c>').join('')+'</row>').join('');
  const path='xl/worksheets/sheet1.xml';
  parts[path]=parts[path].toString().replace('ref="A1:A1"','ref="A1:'+address(columns-1,rows.length-1)+'"')
    .replace('<sheetData></sheetData>',()=>'<cols><col min="1" max="'+columns+'" width="24" customWidth="1"/></cols><sheetData>'+body+'</sheetData>');
}

function box(id,name,top,height,text,size,color,bold=false){
  const run='<a:rPr lang="zh-CN" sz="'+size+'" b="'+Number(bold)+'"><a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill></a:rPr>';
  return '<p:sp><p:nvSpPr><p:cNvPr id="'+id+'" name="'+name+'"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'+
    '<p:spPr><a:xfrm><a:off x="520000" y="'+top+'"/><a:ext cx="8100000" cy="'+height+'"/></a:xfrm>'+
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody>'+
    '<a:bodyPr anchor="ctr" lIns="0" rIns="0" tIns="0" bIns="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>'+
    '<a:p><a:r>'+run+'<a:t>'+xml(text)+'</a:t></a:r></a:p></p:txBody></p:sp>';
}

function presentation(parts,units){
  const template=parts['ppt/slides/slide1.xml'].toString();
  let ids='',relations='',types='';
  units.forEach(({title,lines},i)=>{
    const n=i+1, slide='slides/slide'+n+'.xml',rid='officeSlide'+n;
    const gap=Math.floor(3480000/lines.length);
    const shapes=box(2,'Page',190000,270000,n+' / '+units.length,1150,'2369CE',true)+
      box(3,'Title',520000,720000,title,title.length>20?2220:2700,'163560',true)+
      lines.map((line,j)=>box(4+j,'Text '+(j+1),1340000+j*gap,gap,line,line.length>34?1500:1820,'253952')).join('');
    parts['ppt/'+slide]=template.replace('</p:spTree>',()=>shapes+'</p:spTree>');
    parts['ppt/slides/_rels/slide'+n+'.xml.rels']=parts['ppt/slides/_rels/slide1.xml.rels'];
    ids+='<p:sldId id="'+(256+i)+'" r:id="'+rid+'"/>';
    relations+='<Relationship Id="'+rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="'+slide+'"/>';
    if(i)types+='<Override PartName="/ppt/'+slide+'" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
  });
  const rel='ppt/_rels/presentation.xml.rels';
  parts[rel]=parts[rel].toString().replace(/<Relationship [^>]*Target="slides\/slide1.xml"[^>]*\/>/,relations);
  parts['ppt/presentation.xml']=parts['ppt/presentation.xml'].toString().replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/s,'<p:sldIdLst>'+ids+'</p:sldIdLst>');
  parts['[Content_Types].xml']=parts['[Content_Types].xml'].toString().replace('</Types>',types+'</Types>');
  if(parts['docProps/app.xml'])parts['docProps/app.xml']=parts['docProps/app.xml'].toString().replace(/<Slides>\d+<\/Slides>/,'<Slides>'+units.length+'</Slides>');
}

export async function renderWork(format,units){
  const path=format==='docx'?'skills/shimo-docx/templates/blank.docx':'templates/blank.'+format;
  const archive=listZip(await readFile(new URL('../../'+path,import.meta.url)));
  const parts=Object.fromEntries(archive.entries.map(e=>[e.name,readZipEntry(archive,e,16*1024*1024)]));
  if(format==='docx')parts['word/document.xml']=parts['word/document.xml'].toString().replace('<w:p/>',()=>word(units));
  else if(format==='xlsx')sheet(parts,units);
  else presentation(parts,units);
  const data=zip(parts);
  auditOffice(data,format);
  return data;
}
