import test from 'node:test';
import assert from 'node:assert/strict';
import {zip} from '../src/zip.mjs';
import {auditOffice} from '../src/office-audit.mjs';
import {inspectOfficeFile} from '../src/file-versions.mjs';
import {fileURLToPath} from 'node:url';

const make=parts=>zip({'[Content_Types].xml':'<Types/>',...parts});
test('saved Office inventories use real packages and never return user text',async()=>{
  for(const format of ['docx','xlsx','pptx']){
    const result=await inspectOfficeFile(fileURLToPath(new URL('../../../test/fixtures/sample.'+format,import.meta.url)));
    assert.equal(result.format,format);
    for(const [k,n] of Object.entries(result))if(k!=='format')assert.ok(Number.isSafeInteger(n));
    assert.ok((result.sections??result.sheets??result.slides)>0);
  }
});
test('count exposed structural risks without following external references',()=>{
  const doc=auditOffice(make({'word/document.xml':'<w:document><!-- <w:tbl/> --><w:tbl/><w:del/><w:ins/><w:sectPr/></w:document>',
    'word/header1.xml':'x','word/comments.xml':'<w:comments><w:comment/></w:comments>'}),'docx');
  assert.deepEqual(doc,{format:'docx',sections:1,tables:1,revisionMarks:2,comments:1,headers:1,footers:0});
  const sheet=auditOffice(make({'xl/workbook.xml':'<workbook/>','xl/worksheets/sheet1.xml':'<c t="e"><f>1/0</f></c><conditionalFormatting/>',
    'xl/worksheets/sheet2.xml':'<x:c><x:f>1+1</x:f></x:c>','xl/pivotTables/pivotTable1.xml':'<a/>','xl/charts/chart1.xml':'<a/>'}),'xlsx');
  assert.deepEqual(sheet,{format:'xlsx',sheets:2,formulas:2,conditionalFormats:1,errorCells:1,pivots:1,charts:1});
  const deck=auditOffice(make({'ppt/presentation.xml':'<p:presentation/>','ppt/slides/slide1.xml':'<p:spTree/>',
    'ppt/slides/slide2.xml':'<p:graphicFrame><a:tbl/></p:graphicFrame><p:pic/>','ppt/slideMasters/slideMaster1.xml':'<p:sldMaster/>'}),'pptx');
  assert.deepEqual(deck,{format:'pptx',slides:2,emptySlides:1,masters:1,layouts:0,pictures:1,tables:1,charts:0});
});
test('audit refuses a damaged XML part, a different format and an oversized entry',()=>{
  const bad=make({'word/document.xml':'<w:document>aaa</w:document>'});
  bad[bad.indexOf('aaa')]=98;
  assert.throws(()=>auditOffice(bad,'docx'),{code:'invalid-format'});
  assert.throws(()=>auditOffice(bad,'xlsx'),{code:'invalid-format'});
  const big=make({'xl/workbook.xml':'<workbook/>'});
  big.writeUInt32LE(36*1024*1024,big.lastIndexOf(Buffer.from('504b0102','hex'))+24);
  assert.throws(()=>auditOffice(big,'xlsx'),{code:'input-too-large'});
});
