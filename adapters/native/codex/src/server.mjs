import { McpServer, ResourceTemplate } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {randomUUID} from 'node:crypto';
import { fileURLToPath } from 'node:url';
import {codexRoots} from './workspace.mjs';
import { readFile } from 'node:fs/promises';
import {revealOriginal} from '../../../../packages/workspace/native-file-actions.mjs';
import {officeWorkspace} from '../../../../packages/core/src/agent/office-workspace.mjs';
import { makeEngine } from './engine.mjs';
import { resumeBlocker } from './live-tools.mjs';
import { deckStyles } from './templates.mjs';
import { summarizeDocument, docxReadToken, DOCX_OPS } from '@core/agent/docx.mjs';
import { summarizeWorkbook, XLSX_OPS } from '@core/agent/xlsx.mjs';
import { summarizeDeck, PPTX_OPS } from '@core/agent/pptx.mjs';

const plugin = path.dirname(fileURLToPath(import.meta.url));
const { version } = JSON.parse(await readFile(path.join(plugin, 'plugin.json'), 'utf8'));
const mcp = new McpServer({ name: 'officesdk', version });
const engine = await makeEngine(plugin, () => codexRoots(mcp.server));
const uri = 'ui://officesdk/editor-' + version + '.html';
const deliveryUri = 'ui://officesdk/delivery-' + version + '.html';
const deliveryMeta = { ui: { resourceUri: deliveryUri }, 'openai/ui': { preferredModelDisplayMode: 'inline' } };
const appOnly = { ui: { visibility: ['app'] } };
const viewMeta = { ui: { resourceUri: uri }, 'openai/ui': { preferredModelDisplayMode: 'fullscreen' } };
const scalar = z.string().min(1),
  id = z.string().uuid();
const result = (data) => ({
  content: [{ type: 'text', text: JSON.stringify(data) }],
  structuredContent: data,
});
const viewResult = ({ capability, ...visible }) => ({ ...result(visible), _meta: { capability } });
function tool(name, description, inputSchema, meta, fn, title) {
  mcp.registerTool(name, { title, description, inputSchema, _meta: meta }, async (args, extra) => {
    try {
      return await fn(args, extra);
    } catch (e) {
      return { isError: true, content: [{ type: 'text', text: e.message }] };
    }
  });
}
tool(
  'office_file',
  'Open a file selected by Codex',
  { file: z.object({ name: scalar, resourceUri: scalar }) },
  {
    ui: { resourceUri: uri, visibility: ['app'] },
    'openai/ui': { entrypoints: [{ type: 'file', extensions: ['.docx', '.xlsx', '.pptx'] }] },
  },
  ({ file }) => result({ file }),
  'OfficeSDK',
);
const run = promisify(execFile);
if (typeof OFFICESDK_QA !== 'undefined' && OFFICESDK_QA) {
  tool('officesdk_qa', '只读质检工作区内已保存的 DOCX、XLSX 或 PPTX。仅对可信文件启用本地渲染。',
    {path:scalar,render:z.boolean().default(false)}, {}, async ({path:input,render}, extra) => {
      const file = await engine.qaPath(input);
      const script = path.join(plugin, 'skills/office-qa/scripts/office_qa.py');
      const args = ['-IB',script,...(render ? ['--render'] : []),'--',file];
      const {stdout} = await run(process.env.OFFICESDK_QA_PYTHON || 'python3', args, {
        timeout:90000, maxBuffer:2*1024*1024, signal:extra.signal, cwd:plugin, windowsHide:true
      });
      return result(JSON.parse(stdout));
    }, 'Office QA');
}
// A delivery id is private to one tool result and follows its inline and expanded instances.
const deliveries = new Map();
const viewThreads = new Map();
const activeViews = new Map();
const threadKey = extra => extra?._meta?.['codex/thread-id'] || process.env.CODEX_THREAD_ID;
function originalIdentity(view) {
  if (!view.hostFile) return view.file;
  if (view.zoomIdentity?.startsWith('file:')) {
    try { return fileURLToPath(view.zoomIdentity); } catch { /* Opaque host resource. */ }
  }
  return view.zoomIdentity || view.id;
}
const workspace = officeWorkspace(engine,id=>viewThreads.get(id),originalIdentity);
const placement=z.object({left:z.number(),top:z.number(),width:z.number().positive(),height:z.number().positive()}).strict();
tool('officesdk_workspace',
  'Use Office Workspace for explicitly selected files in this chat. list shows open local views. select binds files by viewId and source/target role. search returns snapshot references. Use optional files[].area={sheet,range} for bounded Excel reads. calculate returns facts without writes. plan joins source facts (value checks agreement, numeric sum/min/max/difference use raw Excel cells) into {{key}} templates at target references or Word append. apply a confirmed plan once. Check status and close to release. Never bypass a conflict.',
  {
    action:z.enum(['list','select','search','calculate','plan','apply','status','close']),
    workspaceId:id.optional(),
    files:z.array(z.object({viewId:id,role:z.enum(['source','target']),
      area:z.object({sheet:scalar,range:scalar}).strict().optional()}).strict()).min(1).max(12).optional(),
    fileId:scalar.optional(),query:z.string().max(512).optional(),
    offset:z.number().int().nonnegative().optional(),limit:z.number().int().min(1).max(50).optional(),
    facts:z.array(z.object({
      key:z.string().regex(/^[A-Za-z][A-Za-z0-9_-]{0,63}$/),
      method:z.enum(['value','sum','min','max','difference']),
      refs:z.array(scalar).min(1).max(2000).optional(),areaFileId:scalar.optional()
    }).strict()).min(1).max(100).optional(),
    targets:z.array(z.object({fileId:scalar,edits:z.array(z.object({
      at:scalar,text:scalar.max(4000),box:placement.optional(),cite:z.array(scalar).min(1).max(100).optional()
    }).strict()).min(1).max(100)}).strict()).min(1).max(12).optional(),
    planId:id.optional(),confirmed:z.boolean().optional()
  },{},async(args,extra)=>{
    try { return result(await workspace(args,threadKey(extra),extra.signal)); }
    catch(e) {
      if(e.conflicts) return {...result({error:e.message,conflicts:e.conflicts}),isError:true};
      throw e;
    }
  },'Office Workspace');
function labelChoices(choices) {
  const files = [...choices.values()];
  return files.map((file, index) => {
    if (!files.some(other => other !== file && other.name === file.name)) return file;
    // Host attachment URIs may be opaque. Never expose their query or a scratch path.
    return {...file, choiceLabel: file.path || `${file.name} (#${index + 1})`};
  });
}
function trackView(view, thread) {
  if (thread) viewThreads.set(view.viewId, thread);
  return viewResult(view);
}
function delivered(key) {
  const item = deliveries.get(key);
  if (!item) throw Error('Reopen the card from the original chat.');
  return item;
}
tool('office_card_view','Select or open the original for this delivery in the OfficeSDK editor.',
  {deliveryId:id,path:scalar.optional()},appOnly,async ({deliveryId,path:requested})=>{
    const item=delivered(deliveryId);
    if(requested!==undefined) {
      if(!item.paths.includes(requested)) throw Error('File is not part of this delivery.');
      item.selected=requested;
      return result({selected:true});
    }
    const file=item.selected || (item.paths.length===1 && item.paths[0]);
    if(!file)throw Error('Select a file from the card.');
    return trackView(await engine.prepare({path:file}),item.thread);
  });
tool('office_active_tab','Publish a visible OfficeSDK tab for the current conversation.',
  {viewId:id,capability:scalar,active:z.boolean()},appOnly,async ({viewId,capability,active},extra)=>{
    if(engine.get(viewId).key!==capability)throw Error('Invalid view.');
    const thread=viewThreads.get(viewId);
    const sender=extra?._meta?.['codex/thread-id'];
    if(sender && thread && sender!==thread)throw Error('This tab belongs to another chat.');
    if(thread && active)activeViews.set(thread,viewId);
    if(thread && !active && activeViews.get(thread)===viewId)activeViews.delete(thread);
    return result({ok:true});
  });
tool('officesdk_edit_target','Before starting an implicit follow-up edit (including generating an image), resolve the selected document in this chat. Pass contextViewId only from the current widget context. For status choose, ask the user in chat with filename options before doing any work. Explicit file requests take precedence.',
  {contextViewId:id.optional()}, {},async ({contextViewId},extra)=>{
    const thread=threadKey(extra);
    const choices=new Map(), live=new Map();
    if(thread)for(const [id,owner] of viewThreads){
      if(owner!==thread)continue;
      try{
        const view=engine.get(id);
        const file={viewId:id,name:view.name,suite:view.suite,...(!view.hostFile && {path:view.file})};
        live.set(id,file);
        const key=originalIdentity(view);
        if(!choices.has(key) || file.path)choices.set(key,file);
      }catch{viewThreads.delete(id);if(activeViews.get(thread)===id)activeViews.delete(thread)}
    }
    const active=live.get(activeViews.get(thread)) || live.get(contextViewId);
    if(active)return result({status:'active',...active});
    if(choices.size===1)return result({status:'only',...[...choices.values()][0]});
    return result({status:'choose',choices:labelChoices(choices),instruction:'Ask which file to edit in this chat. Use choiceLabel for identical filenames. Ask the user to select the active document when no verified tab is available. Wait for the answer.'});
  });
tool('office_delivery_preview','读取已交付文件的首页缩略图',{path:scalar},appOnly,async ({path:requested})=>{
  const file = await engine.checked(requested);
  const {stdout} = await run(process.platform === 'darwin' ? '/usr/bin/python3' : 'python3',
    [path.join(plugin,'web/card-preview.py'),file,'[0]'],{timeout:20000,maxBuffer:2*1024*1024});
  return {content:[],_meta:{preview:JSON.parse(stdout)}};
});
// Older inline resources may still request focus after a local upgrade.
tool('office_delivery_focus','Window focus capability for archived cards',{path:scalar,enabled:z.boolean()},appOnly,
  async ()=>result({enabled:false}));
tool('office_delivery_reveal','在系统文件夹中显示交付原件',{path:scalar},appOnly,
  async a=>result(await revealOriginal(await engine.checked(a.path))));
tool('officesdk_deliver_files','交付同一条回复中的所有已保存原件。结束回复前调用一次，paths 列出该回复全部文件。',
  {paths:z.array(scalar).min(1)}, deliveryMeta,
  async ({paths},extra)=>{
    const originals=[...new Set(await Promise.all(paths.map(p=>engine.deliveryPath(p))))];
    const deliveryId=randomUUID();
    deliveries.set(deliveryId,{paths:originals,thread:threadKey(extra)});
    return {...result({deliveryFiles:originals.map(file=>({name:path.basename(file),path:file}))}),_meta:{deliveryId}};
  },'OfficeSDK');
tool(
  'officesdk_plan',
  'Confirm only the slide count before officesdk_open. Compose editable slides from content. Use designMode=template and confirm style only when the user explicitly requests a template or comparison.',
  { path: scalar, count: z.number().int().min(1).max(400), designMode: z.enum(['content','template']).optional(), style: z.enum(deckStyles).optional() },
  {},
  async (a) => {
    const file = await engine.checked(a.path, { existing: false, planOnly:true });
    if (!/\.pptx$/i.test(file)) throw Error('请使用 .pptx 文件名');
    return result(engine.plan(file, a.count, a.designMode === 'template' ? a.style ?? 'default' : undefined));
  },
);
tool(
  'officesdk_open',
  'Open a local Word, Excel or PowerPoint file in the live editor. For a new file supply a relative filename. When no project is open the editor uses its private drafts folder. Use the returned path for delivery. For ordinary office work, use OfficeSDK even when the user gives no app name, file name or extension. Draft meeting minutes or a report as Word, track incoming and outgoing stock or manage a budget in Excel, and prepare slides or a training deck in PowerPoint. Reuse the active original for revisions. Honor an explicit choice of a different format, app or chat-only answer. Answer questions about how Office works in chat. For a new document or spreadsheet set create=true and supply intent. Use a confirmed plan for new slides. Read, edit and save the returned viewId.',
  {
    path: scalar,
    create: z.boolean().default(false),
    workspace: z.boolean().optional().describe('For Office Workspace, share one local Kit in this chat. Bind source and target roles with officesdk_workspace select.'),
    intent: z.string().optional(),
    template: z.string().optional(),
    planId: id.optional(),
    confirmed: z.boolean().optional(),
    meetingDecisionCount: z.number().int().min(1).max(12).optional(),
    projectMetadata: z.record(z.string(), z.unknown()).optional(),
  },
  viewMeta,
  async (args,extra) => trackView(await engine.prepare(args,threadKey(extra)),threadKey(extra)),
  'OfficeSDK',
);
// Some background chats do not mount fullscreen results. Offer the exact
// unmounted session inline without creating a second document or Kit writer.
tool('officesdk_resume','Show the pending editor inline when an open result did not mount. Use its original viewId once, then resume reading the same file.',
  {viewId:id}, {ui:{resourceUri:uri},'openai/ui':{preferredModelDisplayMode:'inline'}},
  async ({viewId},extra)=>{
    const s=engine.get(viewId);
    const blocked=resumeBlocker(s,viewThreads.get(viewId),threadKey(extra));
    if (blocked) throw Error(blocked);
    await engine.checked(s.file);
    if (s.ready || s.resumed || engine.get(viewId)!==s) throw Error('请使用原编辑器继续。');
    s.resumed=true;
    return viewResult({viewId,name:s.name,suite:s.suite,path:s.file,writable:s.writable,hostFile:false,capability:s.key});
  },'继续编辑原件');
tool(
  'office_attach',
  'Mount bytes read from the currently opened Codex file resource',
  { name: scalar, blob: scalar, writable: z.boolean(), resourceUri:scalar.optional() },
  appOnly,
  async (a,extra) => trackView(await engine.attach(a),threadKey(extra)),
);
tool(
  'officesdk_read',
  'Read the open document including unsaved changes. Returns the Word revision token and current object identifiers.',
  { viewId: id },
  {},
  async ({ viewId }, extra) => {
    if (engine.get(viewId).workspace && viewThreads.get(viewId)!==threadKey(extra)) throw Error('VIEW_NOT_IN_THIS_CHAT');
    let value;
    try {
      value = await engine.command(viewId, 'read', {}, extra.signal);
    } catch (error) {
      if (error.code !== 'EDITOR_NOT_MOUNTED') throw error;
      const blocked=resumeBlocker(engine.get(viewId),viewThreads.get(viewId),threadKey(extra));
      if (blocked) throw Error('编辑器尚未挂载。'+blocked+' 不要自动重试、重建或交付空稿。');
      throw Error('编辑器尚未挂载。请使用原 viewId 调用一次 officesdk_resume，成功后再读取同一视图。不要新建副本或交付空稿。');
    }
    const suite = engine.get(viewId).suite;
    if (suite === 'document')
      return result({
        summary: summarizeDocument(value),
        readToken: value.readToken ?? docxReadToken(value),
      });
    return result({ summary: suite === 'sheet' ? summarizeWorkbook(value) : summarizeDeck(value) });
  },
);
tool(
  'officesdk_edit',
  'Apply targeted changes live to the given view. Word: ' +
    DOCX_OPS.join(', ') +
    '. Excel: ' +
    XLSX_OPS.join(', ') +
    '. PPT: ' +
    PPTX_OPS.join(', ') +
    '. Word example {op:"setText",paragraph:1,text:"Title"}. Excel {op:"setValues",sheet:"Sheet1",range:"A1",values:[["Budget"]]}. Use a single A1 cell or a bounded range such as B2:D5 for range arguments. An invalid operation rejects the whole batch; correct it and resubmit. For PPT use slideId and shapeId from the read. Set completedSlideIds only for pages just written.',
  {
    viewId: id,
    ops: z.array(z.record(z.string(), z.unknown())).min(1).max(100),
    readToken: z.string().optional(),
    completedSlideIds: z.array(z.string()).optional(),
  },
  {},
  async ({ viewId, ...args }, extra) => result(await engine.command(viewId, 'edit', args, extra.signal)),
);
tool(
  'officesdk_rewrite_selection',
  'Rewrite the selection submitted from the active OfficeSDK editor. Use the viewId and selection id supplied in the current context. Provide replacement text, or a grid of values for Excel.',
  {
    viewId: id,
    selection: scalar,
    text: z.string().optional(),
    values: z.array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()]))).optional(),
  },
  {},
  async ({ viewId, ...args }, extra) => result(await engine.command(viewId, 'rewrite', args, extra.signal)),
);
tool(
  'officesdk_save',
  'Finish generation, flush pending edits and save this view back to the original file. Wait for success.',
  { viewId: id },
  {},
  async ({ viewId }, extra) => result(await engine.command(viewId, 'save', {}, extra.signal)),
);
tool(
  'office_view',
  'Read or update the attached OfficeSDK view',
  {
    viewId: id,
    capability: z.string().regex(/^[0-9a-f]{64}$/),
    action: z.enum([
      'updateStatus','installUpdate','normalFont','zoom',
      'state',
      'meta',
      'content',
      'change',
      'abandon',
      'fontCatalog',
      'font',
      'media',
      'addMedia',
      'removeMedia',
      'save',
      'saved',
      'copy',
      'reveal',
      'copyFeedbackEmail',
      'new',
      'next',
      'reply',
    ]),
    data: z.record(z.string(), z.unknown()).optional(),
  },
  appOnly,
  async ({ viewId, capability, action, data }, extra) => ({
    content: [],
    _meta: { value: await engine.operation(viewId, capability, action, data ?? {}, extra.signal) },
  }),
);
const assets = new Set(JSON.parse(await readFile(path.join(plugin, 'web/assets.json'), 'utf8')));
const readAsset = async (key) => {
  if (!assets.has(key)) throw Error('未知插件资源');
  return (await readFile(path.join(plugin, 'web/assets', key))).toString('base64');
};
tool(
  'office_bundle',
  'Read an immutable chunk of the installed OfficeSDK editor',
  { digest: z.string().regex(/^[0-9a-f]{64}$/) },
  appOnly,
  async ({ digest }) => ({ content: [], _meta: { blob: await readAsset(digest) } }),
);
tool(
  'office_ready',
  'Confirm the attached editor has mounted',
  { viewId: id, capability: scalar },
  appOnly,
  async ({ viewId, capability }) => {
    if (engine.get(viewId).key !== capability) throw Error('视图授权不匹配');
    return result({ ready: true });
  },
);
mcp.registerResource(
  'bundle',
  new ResourceTemplate('officesdk-asset://bundle/{digest}', { list: undefined }),
  { mimeType: 'application/octet-stream' },
  async (uri, vars) => {
    return {
      contents: [{ uri: uri.href, mimeType: 'application/octet-stream', blob: await readAsset(vars.digest) }],
    };
  },
);
tool(
  'office_detach',
  'Release a closed Codex view',
  { viewId: id, capability: scalar },
  appOnly,
  async ({ viewId, capability }) => {
    if (engine.get(viewId).key !== capability) throw Error('视图授权不匹配');
    await engine.close(viewId);
    const thread=viewThreads.get(viewId);
    viewThreads.delete(viewId);
    if(activeViews.get(thread)===viewId)activeViews.delete(thread);
    return result({ closed: true });
  },
);
for (const [name, resource] of [
  ['editor', uri],
  ['editor-v2', 'ui://officesdk/editor-v2.html'],
  // Codex can retain the versioned file-viewer URI across plugin upgrades.
  ...(version === '1.0.7' ? [] : [['editor-1.0.7', 'ui://officesdk/editor-1.0.7.html']]),
  ['delivery', deliveryUri],
])
  mcp.registerResource(name, resource, { mimeType: 'text/html;profile=mcp-app' }, async () => ({
    contents: [
      {
        uri: resource,
        mimeType: 'text/html;profile=mcp-app',
        text: await readFile(path.join(plugin, name === 'delivery' ? 'web/delivery.html' : 'web/widget.html'), 'utf8'),
        _meta: {
          ...(name === 'delivery' && { 'openai/widgetShowCodexWidgetInline': true, 'openai/widgetHeightHint':200, 'openai/widgetMinFrameHeight':0 }),
          ui: { csp: { connectDomains: [], resourceDomains: [], frameDomains: [] } },
          'openai/ui': {
            preferredDisplayMode: name === 'delivery' ? 'inline' : 'fullscreen',
            availableDisplayModes: name === 'delivery' ? ['inline'] : ['fullscreen','inline'],
          },
        },
      },
    ],
  }));
let closing = false;
async function stop() {
  if (closing) return;
  closing = true;
  await engine.stop();
  process.exit(0);
}
process.stdin.once('end', stop);
process.once('SIGTERM', stop);
process.once('SIGINT', stop);
// The editor requests fonts and assets together. Let stdout drain before the
// next response so one slow host does not accumulate listeners and large buffers.
class EditorTransport extends StdioServerTransport {
  #written = Promise.resolve();
  send(message) {
    const sent = this.#written.then(() => super.send(message));
    this.#written = sent.catch(() => {});
    return sent;
  }
}
await mcp.connect(new EditorTransport());
