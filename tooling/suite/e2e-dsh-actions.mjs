// Headless test of the actual header and menu. DSH session, RPC, and
// sidebar are fixtures. No desktop profile, user document, or network needed.
import assert from 'node:assert/strict';
import {mkdir,readFile} from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {join} from 'node:path';
import {build} from 'esbuild';
import {chromium} from 'playwright';

function preview(React,createRoot,install,setController,MESSAGES){
  const lang=document.documentElement.lang;
  const slots=new Map();
  const events=window.events=[];
  const controller={
    async call(){throw Error('unexpected RPC');},
    lease:{id:'editor-1'},source:{sessionId:'active',path:'test.xlsx'},platform:'darwin',
    state:{ready:true,format:'xlsx',capabilities:{save:true,export:true},mode:'edit',backend:'kit',authorized:true},
    subscribe:()=>()=>{},set(){events.push('state');},
  };
  const pane={id:'side',kind:'pane',host:'dock',tabs:['current']};
  const sidebar={
    mounted:{getSnapshot:()=> 'active',subscribe:()=>()=>{}},
    mountedSurface:()=>({layout:{nodes:{side:pane}}}),
    float:id=>{events.push('float '+id);pane.host='float';},
    dock:id=>{events.push('dock '+id);pane.host='dock';},
    openResource:path=>{events.push(path);}
  };
  const ctx={
    slots:{inject:(name,run)=>run(),register:(spec,render)=>slots.set(spec.name+'/'+spec.key,render)},
    locale:{register(){},bind:()=>()=>''},documentPreviews:{register(){}},
    connection:{rpc:{call:()=>new Promise(()=>{})}},effect:run=>run()
  };
  const updates={snapshot:()=>undefined,subscribe:()=>()=>{},check(){}};
  const composers={get:()=>({actions:{}}),subscribe:()=>()=>{}};
  install(ctx,React,{registerVoice(){throw Error('Unexpected voice registration');},sidebarRight:sidebar,base:'http://localhost/',updates,composers});
  setController('current',controller);
  const Action=slots.get('sidebar.right.tab.document.action/officesdk/xlsx');
  const t=key=>key==='lang'?lang:MESSAGES[lang]?.[key]??key;
  createRoot(document.querySelector('main')).render(React.createElement(Action,{useTabInfo:()=>({tab:{id:'current'}}),t}));
}
const dir=fileURLToPath(new URL('.',import.meta.url));
const entry='import React from "react"; import {createRoot} from "react-dom/client";'+
  'import {install,setController,MESSAGES} from "../../packages/dsh-adapter/src/client/plugin.mjs";'+
  '('+preview.toString()+')(React,createRoot,install,setController,MESSAGES);';
const bundle=await build({stdin:{contents:entry,resolveDir:dir},bundle:true,write:false,platform:'browser',
  define:{'process.env.NODE_ENV':'"production"'},plugins:[{name:'test-only',setup(b){
    b.onLoad({filter:/dsh-adapter\/src\/client\/plugin\.mjs$/},async({path})=>({
      contents:await readFile(path,'utf8')+'\nexport {setController,MESSAGES};',loader:'js'}));
  }}]});
const shots=process.argv[2];
if(shots)await mkdir(shots,{recursive:true});
const browser=await chromium.launch({headless:true});
try{
  for(const lang of ['zh','en']){
    const page=await browser.newPage({viewport:{width:lang==='zh'?540:344,height:560}});
    page.setDefaultTimeout(3500);
    page.on('pageerror',e=>console.error(e.stack));
    await page.route('**/*',route=>route.abort());
    await page.setContent('<html lang="'+lang+'"><body '+(lang==='en'?'data-ds-dark-theme=""':'')+'><main></main></body></html>');
    await page.addScriptTag({content:bundle.outputFiles[0].text});
    const more=page.locator('[data-more]');
    const open=async icon=>{
      await more.click();
      const menu=page.getByRole('menu');
      await menu.waitFor();
      assert.equal(await page.locator('[data-key="conversation"],[data-file-menu-icon="conversation"],.os-talk-layer,.os-voice-setup').count(),0);
      assert.doesNotMatch(await menu.innerText(),/对话模式|Conversation mode/i);
      assert.equal(await menu.locator('[data-file-menu-icon="versions"],[data-file-menu-icon="health"]').count(),0);
      assert.equal(await menu.locator('[data-file-menu-icon="discuss"],[data-file-menu-icon="side"]').count(),0);
      assert.doesNotMatch(await menu.innerText(),/版本历史|检查 OfficeSDK|Version history|Check OfficeSDK|在文档旁对话|收起文档对话|独立文档对话|Discuss document|Hide document chat|Private document chat/i);
      if(shots) await menu.screenshot({path:join(shots,lang+'-menu-'+(await page.evaluate(()=>window.events.length))+'.png')});
      await menu.locator('[data-file-menu-icon="'+icon+'"]').locator('..').click();
    };
    await open('float');
    await page.setViewportSize({width:1024,height:page.viewportSize().height});
    await page.locator('main').evaluate(el=>{el.style.marginLeft='480px';});
    await open('float');
    const events=await page.evaluate(()=>window.events);
    assert.deepEqual(events.slice(-2),['float current','dock side']);
    assert.equal(await page.locator('.sbp-side').count(),0);
    console.log(lang,'passed',events.join(' '),'no extra chat menus in either placement');
    await page.close();
  }
}finally{await browser.close();}
