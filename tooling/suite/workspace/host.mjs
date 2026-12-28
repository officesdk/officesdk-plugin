// Drive the shipped stdio protocol and editor HTML. Only the surrounding Codex frame is simulated.
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {ListRootsRequestSchema} from '@modelcontextprotocol/sdk/types.js';
import {chromium} from 'playwright';
import path from 'node:path';
import fs from 'node:fs/promises';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {randomUUID} from 'node:crypto';

export const plugin=process.argv[3] || fileURLToPath(new URL('../../../artifacts/workspace-local/codex/',import.meta.url));
export async function withHost(dir, run) {
  const {version}=JSON.parse(await fs.readFile(path.join(plugin,'plugin.json')));
  const mcp=JSON.parse(await fs.readFile(path.join(plugin,'.mcp.json'))).mcpServers.officesdk;
  const thread=randomUUID();
  let failNextSave;
  const client=new Client({name:'local-workspace-test',version:'1'},{capabilities:{roots:{}}});
  client.setRequestHandler(ListRootsRequestSchema,async()=>({roots:[{uri:pathToFileURL(dir).href}]}));
  const transport=new StdioClientTransport({...mcp,cwd:plugin,
    env:{HOME:process.env.HOME,PATH:process.env.PATH,TMPDIR:dir}});
  const browser=await chromium.launch({headless:true});
  const call=(name,args={},owner=thread)=>client.callTool({name,arguments:args,_meta:{'codex/thread-id':owner}},undefined,{timeout:180000});
  async function tool(name,args,owner) {
    const r=await call(name,args,owner);
    if (r.isError) throw Error(r.content[0].text);
    return r.structuredContent;
  }
  const workspace=args=>tool('officesdk_workspace',args);
  try {
    await client.connect(transport);
    const uri='ui://officesdk/editor-'+version+'.html';
    const html=(await client.readResource({uri})).contents[0].text;
    async function mount(args,owner=thread) {
      const open=await call('officesdk_open',{workspace:true,...args},owner);
      if(open.isError)throw Error(open.content[0].text);
      const {viewId}=open.structuredContent;
      const page=await browser.newPage({viewport:{width:1280,height:900},locale:'zh-CN'});
      page.on('pageerror',e=>console.error('Editor error:',e.message.slice(0,300)));
      let ready,fail;
      const mounted=new Promise((resolve,reject)=>{ready=resolve;fail=reject});
      const timer=setTimeout(()=>fail(Error('Mount timeout '+args.path)),60000);
      await page.exposeFunction('officeRPC',async({method,params})=>{
        if(method==='ui/initialize')return {hostContext:{displayMode:'fullscreen',theme:'light',locale:'zh-CN'},hostCapabilities:{},protocolVersion:'2026-01-26'};
        if(method==='resources/read')return client.readResource(params);
        if(method==='tools/call'){
          if(params.name==='office_view' && ['installUpdate','updateStatus','reveal','copyFeedbackEmail'].includes(params.arguments.action))throw Error('Offline test');
          if(params.name==='office_view' && params.arguments.action==='save' && failNextSave===viewId){
            failNextSave=null;
            return {isError:true,content:[{type:'text',text:'SIMULATED_SAVE_FAILURE'}]};
          }
          const result=await call(params.name,params.arguments,owner);
          if(params.name==='office_ready'&&!result.isError)ready();
          return result;
        }
        return {};
      });
      await page.route('**/*',route=>{
        const url=route.request().url();
        if(url==='https://workspace.test/editor')return route.fulfill({contentType:'text/html',body:html});
        if(url!=='https://workspace.test/')return route.abort();
        return route.fulfill({contentType:'text/html',body:`<style>*{border:0;margin:0}iframe{width:100vw;height:100vh}</style><script>
          onmessage=async({source,data:m})=>{
            if(!m.method)return;
            const send=v=>source.postMessage({jsonrpc:'2.0',...v},location.origin);
            if(m.method==='ui/notifications/initialized')return send({method:'ui/notifications/tool-result',params:window.opened});
            if(m.id===undefined)return;
            try{send({id:m.id,result:await window.officeRPC(m)})}
            catch(e){send({id:m.id,error:{message:e.message}})}
          };
        </script><iframe src="/editor"></iframe>`});
      });
      await page.addInitScript(value=>{window.opened=value},open);
      try {
        await page.goto('https://workspace.test/');
        await mounted;
      } catch(e) {
        console.error(await page.frames()[1]?.locator('#office-notice').textContent({timeout:1000}).catch(()=>null));
        throw e;
      } finally {clearTimeout(timer)}
      console.log('Mounted',args.path);
      return {...open.structuredContent,page,detach:async()=>{
        await page.close();
        return tool('office_detach',{viewId,capability:open._meta.capability},owner);
      }};
    }
    return await run({client,mount,tool,workspace,failSave:id=>{failNextSave=id}});
  } finally {
    try{await browser.close()}finally{await client.close()}
  }
}
