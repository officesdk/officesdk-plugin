import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { listZip, readZipEntry } from '../../core/src/zip.mjs';
import { officialDocument } from '../src/host/official-document.mjs';
import { wordTemplate } from '../src/host/template-match.mjs';

const body = { title: '关于档案整理工作的通知', markdown: '一、工作安排\n\n请于周五前完成清点。' };
const formal = { ...body, format: 'formal', org: '示例办公室文件', docNo: '示办〔2026〕7号' };
function documentXml(input) {
  const archive = listZip(officialDocument(input));
  return readZipEntry(archive, archive.entries.find(e => e.name === 'word/document.xml'), 2000000).toString('utf8');
}
test('official formatting is opt-in and respects the requested output', () => {
  const ids = ['meeting-minutes','weekly-report','formal-letter','gongwen'];
  for (const [intent, expected] of [
    ['按 GB/T 9704-2012 排版会议纪要','gongwen'], ['采用党政机关公文格式起草通知','gongwen'],
    ['按 GB/T 9704-2012 排版会议纪要，每项一行','gongwen'],
    ['把会上定的两项整理成会议纪要，两行即可','blank'],
    ['会议纪要，按模板，两行即可','meeting-minutes'],
    ['红头纸套打','gongwen'], ['生成电子红头通知','gongwen'], ['写会议纪要','meeting-minutes'],
    ['介绍公文格式怎么写','blank'], ['写一篇介绍 GB/T 9704 的教程','blank'],
    ['写份活动通知，不要红头','blank'], ['把公文整理成工作周报','weekly-report'],
    ['正式信函','formal-letter'], ['写一份工作群通知','blank'],
  ]) assert.equal(wordTemplate(intent,'',ids),expected,intent);
});
test('the paper version reserves space and the electronic version draws the supplied mark once', () => {
  const paper = documentXml(formal);
  assert.doesNotMatch(paper, /示例办公室文件|FF0000/);
  assert.match(paper, /w:before="1984"/);
  const digital = documentXml({ ...formal, letterhead:'digital', attachmentNote:'工作清单', attachments:['# 工作清单\n\n资料复核'] });
  assert.equal(digital.split(formal.org).length, 2);
  assert.match(digital,/FF0000/);
  assert.match(digital,/资料复核/);
  assert.doesNotMatch(digital,/草稿|Claude|Anthropic|mizzlelover|Shimo/iu);
});
test('an unnumbered digital draft preserves the numbered layout without printing an invented number', () => {
  for (const options of [{}, {jointOrg:['示例机关'],urgent:'加急'}]) {
    const input={...body,format:'formal',letterhead:'digital',org:'测试用机关',...options};
    const numbered=documentXml({...input,docNo:formal.docNo});
    const draft=documentXml(input);
    assert.equal(draft, numbered.replace(formal.docNo,'\u00a0'));
    const lines=draft.match(/<w:p>[\s\S]*?<\/w:p>/g);
    const rule=lines.findIndex(p=>p.includes('width:156mm;height:0.5mm'));
    assert.ok(rule>=4);
    for (const row of [rule-3,rule-2,rule+1,rule+2]) {
      assert.match(lines[row],/w:before="0" w:after="0" w:line="560" w:lineRule="exact"/);
      assert.match(lines[row],/>\u00a0<\/w:t>/);
    }
    assert.match(lines[rule-1],/w:after="227" w:line="560"/);
    assert.ok(lines[rule+3].includes(body.title));
  }
});

test('digital agency marks are directly editable and request the installed font family', () => {
  for (const [fields, lines] of [[{},0],[{urgent:'加急'},1],[{secret:'秘密'},2],
    [{copyNo:'5',secret:'秘密',urgent:'加急'},3]]) {
    const xml=documentXml({...formal,letterhead:'digital',...fields});
    const header=xml.split('<w:pict>')[0];
    assert.doesNotMatch(header,/<w:framePr|<w:tblpPr/);
    const paragraphs=header.match(/<w:p>[\s\S]*?<\/w:p>/g);
    const mark=paragraphs[lines];
    assert.ok(mark.includes(formal.org));
    assert.ok(mark.includes('w:before="'+(1984-lines*560)+'"'));
    assert.match(mark,/w:jc w:val="center"/);
    assert.match(mark,/w:eastAsia="FZXiaoBiaoSong-B05S"/);
    assert.match(mark,/w:color w:val="FF0000"/);
    const title=xml.match(/<w:p>[\s\S]*?<\/w:p>/g).find(p=>p.includes(body.title));
    assert.match(title,/w:eastAsia="FZXiaoBiaoSong-B05S"/);
    assert.equal(paragraphs[lines+3].includes(formal.docNo),true);
  }
  const joint=documentXml({...formal,letterhead:'digital',jointOrg:['第二示例机关']});
  const table=joint.match(/<w:tbl>[\s\S]*?<\/w:tbl>/)[0];
  assert.doesNotMatch(table,/<w:tblpPr|<w:framePr/);
  assert.match(table,/示例办公室[\s\S]*第二示例机关[\s\S]*>文件</);
  assert.equal((table.match(/w:eastAsia="FZXiaoBiaoSong-B05S"/g)??[]).length,3);
});

test('formal verification rejects the reserved number row even if the body cites another notice', t => {
  const dir=mkdtempSync(join(tmpdir(),'office-notice-'));
  t.after(()=>rmSync(dir,{recursive:true,force:true}));
  const file=join(dir,'notice.docx');
  const verifier=fileURLToPath(new URL('../skills/shimo-docx/references/gbt9704/verify.mjs',import.meta.url));
  const input={...body,format:'formal',letterhead:'digital',org:'测试用机关',markdown:'参照示办〔2025〕9号办理。'};
  const verify=options=>{
    writeFileSync(file,officialDocument({...input,...options}));
    return spawnSync(process.execPath,[verifier,'--input',file,'--profile','formal','--letterhead','digital'],{encoding:'utf8'});
  };
  const draft=verify({});
  assert.equal(draft.status,1,draft.stderr);
  assert.match(draft.stdout,/FAIL  Digital document number/);
  assert.match(draft.stdout,/PASS  Document number to red rule/);
  assert.match(draft.stdout,/PASS  Agency mark to document number/);
  const numbered=verify({docNo:formal.docNo});
  assert.equal(numbered.status,0,numbered.stdout+numbered.stderr);
  const joint=verify({docNo:formal.docNo,org:'示例办公室文件',jointOrg:['第二示例机关'],urgent:'加急'});
  assert.equal(joint.status,0,joint.stdout+joint.stderr);
});

test('special formats retain their identifying fields and reject invalid input', () => {
  for (const [options, expected] of [
    [{format:'letter', org:'示例机关'},'示例机关'],
    [{format:'minutes', org:'示例会议纪要', attendees:'张三'},'张三'],
    [{format:'command', org:'示例机关令', docNo:'第7号'},'第7号'],
    [{format:'horizontal-table', markdown:'|事项|责任人|\n|---|---|\n|清点|张三|'},'landscape'],
  ]) assert.ok(documentXml({...body,...options}).includes(expected),options.format);
  for (const invalid of [{date:'2026年2月29日'},{docNo:'[2026]01号'},{upward:true},
    {attachmentNote:'任务', attachments:['# 错误标题\n\n内容']},{output:'/tmp/other.docx'}]) {
    assert.throws(()=>officialDocument({...formal,...invalid}),{code:'invalid-edit'});
  }
});

test('numbered sentences can paginate independently while short headings and the closing block stay attached', () => {
  const xml = documentXml({ ...formal, markdown: [
    '二、值班安排', '（一）每日检查。', '（二）按时报备；', '三、有关要求', '（一）及时交接。',
    '（二）及时报告。'
  ].join('\n\n'), sender:'示例办公室', date:'2026年12月14日' });
  const paragraphs = xml.match(/<w:p>[\s\S]*?<\/w:p>/g);
  const row = text => paragraphs.find(p => p.includes(text));
  for (const text of ['每日检查', '按时报备', '及时交接']) {
    assert.match(row(text), /<w:pStyle w:val="Heading2"\/><w:keepNext w:val="0"\/>/);
    assert.doesNotMatch(row(text), /<w:keepNext\/>/);
  }
  for (const text of ['值班安排', '有关要求', '及时报告', '示例办公室']) {
    assert.match(row(text), /<w:keepNext\/>/);
    assert.doesNotMatch(row(text), /<w:keepNext w:val="0"/);
  }
});

test('the closing lines stay with the last paragraph instead of leaving a date on its own page', () => {
  const xml = documentXml({ ...formal, attachmentNote:'任务表', sender:'示例办公室', date:'2026年12月14日' });
  const paragraphs = xml.match(/<w:p>[\s\S]*?<\/w:p>/g);
  const start = paragraphs.findIndex(p => p.includes('请于周五'));
  const end = paragraphs.findIndex(p => p.includes('2026年12月14日'));
  assert.ok(start > 0 && end > start + 2);
  for (const p of paragraphs.slice(start,end)) assert.equal(p.match(/<w:keepNext\/>/g)?.length,1);
  assert.doesNotMatch(paragraphs[end], /<w:keepNext/);
});
