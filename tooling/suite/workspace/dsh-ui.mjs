import fs from 'node:fs';
import assert from 'node:assert/strict';
const {S,T,W,RUN}=process.env;
const {chromium}=await import(S+'/tooling/node_modules/playwright/index.mjs');
const out=W+'/'+RUN;
const url=fs.readFileSync(T+'/boot-'+RUN+'.log','utf8').match(/http:\/\/127\.0\.0\.1:\d+\/\?token=\S+/)?.[0];
if(!url)throw Error("isolated dsh did not start");
const browser=await chromium.launch({headless:true});
try {
const page=await browser.newPage({colorScheme:'dark',viewport:{width:1632,height:988},locale:'zh-CN'});
const save=(n,s)=>fs.writeFileSync(out+'/'+n,s);
const snap=async n=>{await Promise.all(page.frames().map(frame=>frame.evaluate(()=>getSelection()?.removeAllRanges()).catch(()=>{})));await page.screenshot({path:out+'/'+n+'.png'}); save(n+'.txt',await page.locator('body').ariaSnapshot())};
const btn=name=>page.getByRole('button',{name,exact:true}).first();
const delay=t=>page.waitForTimeout(t);
page.setDefaultTimeout(7000);
 await page.route('**/*',r=>{const dest=new URL(r.request().url());return ['127.0.0.1','localhost',''].includes(dest.hostname)?r.continue():r.abort()});
 await page.goto(url,{waitUntil:'domcontentloaded'});
 await delay(3000);
 if(await btn('继续').isVisible())await btn('继续').click();
 await page.getByRole('dialog',{name:'开始使用'}).getByRole('button',{name:'关闭'}).click({timeout:1100}).catch(()=>{});
 assert.ok(fs.readFileSync(T+'/storages/workspace.json','utf8').includes(T+'/home/Documents/deepseek-harness/default-workspace'));
 await snap('start');
 const composer=page.getByRole('textbox',{name:/描述你想要/});
 await composer.click();
 await page.keyboard.type('/office-workspace',{delay:30});
 await page.getByRole('option',{name:/^office-workspace /}).waitFor();
 await snap('skill');
 console.log('PASS /office-workspace discovered in DSH');
 await page.keyboard.press('Escape');await page.keyboard.press('ControlOrMeta+a');await page.keyboard.press('Backspace');
 if(await btn('打开右侧边栏').isVisible())await btn('打开右侧边栏').click();
 const files=page.getByRole('button',{name:/^工作区文件/}).first();
 if(await files.isVisible())await files.click();
 await delay(1100);
 await snap('files');

 await btn('测试计划.docx').dblclick();
 await page.getByRole('toolbar',{name:'快速访问'}).waitFor({timeout:18500});
 await delay(1650);
 await snap('editor');
 let cards=0;
  assert(fs.existsSync(T+'/probe-results')&&fs.readFileSync(T+'/probe-results','utf8').includes('started'),'test driver');
 fs.writeFileSync(T+'/probe-input',RUN);
 for(let i=0;i<440;i++){
  await delay(500);
  const data=fs.readFileSync(T+'/probe-results','utf8');
  if(/FINISHED|FAILED/.test(data))break;
  if(await btn('应用').isVisible()){
    assert(await page.getByRole('dialog').filter({hasText:'Office Workspace'}).isVisible());
    await snap('review-'+(++cards));
    await btn(data.includes('DECLINE_NEXT') && cards===7?'放弃':'应用').click({timeout:2800});
    console.log('PASS card',cards);
    await delay(350);
  }
  if(i%12===8)await snap('running');
 }
 await delay(850);await snap('end');
 assert(!/读取失败|打开失败|path must be an absolute path/.test(await page.locator('body').innerText()));
 const data=fs.readFileSync(T+'/probe-results','utf8');
 console.log(data);assert(data.includes('FINISHED'));assert.equal(cards,7);
}finally{await browser.close()}
