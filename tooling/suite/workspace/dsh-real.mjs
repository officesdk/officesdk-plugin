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
const snap=async n=>{await page.screenshot({path:out+'/'+n+'.png'}); save(n+'.txt',await page.locator('body').ariaSnapshot())};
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
 const ui=async()=>page.locator('body').ariaSnapshot();
 if(!(await ui()).includes('Qwen3 4B')){
   await page.getByRole('button',{name:/选择模型|请选择模型/}).first().click();
   await delay(600);await snap('models');
   await page.getByText("Qwen3 4B · 本机",{exact:true}).first().click();
   await delay(600);
 }
 assert((await ui()).includes('Qwen3 4B · 本机'));
 const composer=page.getByRole('textbox',{name:/描述你想要|发消息或创建任务/});
 await composer.click();
 const request=process.env.SECOND_SAMPLE==='1'
   ? '请根据华东复盘里的 Sales.xlsx 和 Minutes.docx，合计销售额，提取纪要中的下一步行动。把 Review.pptx 第一页的 Pending 和 Action 分别替换为销售总额（美元）和行动项，再在同目录新建 Recap.docx 写入同样的金额和行动项。请逐份确认并保存，两个来源保持只读，最后告诉我数据出处。'
   : '把华东复盘/Sales.xlsx 里的销售额加总，单位用美元，行动项取华东复盘/Minutes.docx 的纪要原文。请把华东复盘/Review.pptx 第 1 页的“Pending”换成合计金额，把“Action”换成行动项。同时新建华东复盘/Recap.docx，写入相同的金额和行动项。两份来源只读，逐份让我确认后保存，最后列出出处。';
 await page.keyboard.insertText(request);
 await delay(400);await snap('prompt');
 await btn('发送消息').click();
 console.log('Sent chat to Qwen3 4B',new Date().toISOString());
 let cards=0,idle=0;
 for(let i=0;i<300;i++){
   await delay(1000);
   const body=await page.locator('body').innerText(), state=await ui();
   save('latest.txt',body);save('latest-ui.txt',state);
   if(await btn('应用').isVisible()){
     const dialog=page.getByRole('dialog').filter({hasText:'Office Workspace'});
     assert(await dialog.isVisible());
     await snap('review-'+(++cards));
     const details=await dialog.innerText();
     assert(details.includes(cards===1?'Review.pptx':'Recap.docx'));
     const alt=process.env.SECOND_SAMPLE==='1';
     assert(details.includes(alt?'328.15 USD':'2000 USD'));
     assert(details.includes(alt?'Send the invoice on Friday.':'Renew the pilot in May.'));
     assert(cards<=2);
     await btn('应用').click({timeout:2800});
     console.log('Approved target',cards,new Date().toISOString());
     continue;
   }
   idle=state.includes('停止生成')?0:idle+1;
   if((body.match(/Error: cannot read/g)||[]).length>=3 || (i>225 && !cards)){
     if(await btn('停止生成').isVisible())await btn('停止生成').click();
     await delay(900);
     break;
   }
   if(i===4 || (i+1)%30===0)await snap('working');
   if(idle>=8)break;
 }
 await snap('result');
 console.log('End of chat, approvals',cards,new Date().toISOString());
} finally { await browser.close() }
