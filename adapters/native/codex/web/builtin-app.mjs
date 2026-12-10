import {renderCards} from './delivery-cards.mjs';
import {hostInteractions} from '../../../../packages/workspace/host-interactions.mjs';
import {bindPanelLanguage} from '../../../../packages/workspace/panel-language.mjs';
import { applyHostContext } from './theme.mjs';
import { startNative } from 'builtin-entry';
import { rememberMedia, resolveMedia, releaseMedia, viewBlob } from './view-media.mjs';
import { createToolbar } from './editor.js';

const notice = document.querySelector('#office-notice');
const localMessage=bindPanelLanguage(document,'#office-notice');
const pending = new Map();
let announcedCapabilities;
let serial = 0,
  hostOrigin,
  session,
  opening,
  file,
  etag,
  toolbar;
const notify = (packet) => parent.postMessage({ jsonrpc: '2.0', ...packet }, hostOrigin || '*');
function rpc(method, params) {
  const id = ++serial;
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pending.delete(id);
      reject(Error('宿主未响应 ' + method));
    }, 60000);
    pending.set(id, { resolve, reject, timer });
    notify({ id, method, params });
  });
}
function show(error) {
  notice.hidden = false;
  notice.textContent = localMessage(error.message || String(error));
}
async function tool(name, args) {
  const result = await rpc('tools/call', { name, arguments: args });
  if (result.isError) throw Error(result.content?.[0]?.text || '插件操作失败');
  return result;
}
const decode = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
async function asBase64(bytes) {
  const r = new FileReader();
  const data = new Promise((resolve, reject) => {
    r.onload = () => resolve(r.result.split(',')[1]);
    r.onerror = () => reject(r.error);
  });
  r.readAsDataURL(new Blob([bytes]));
  return data;
}
async function sha256(bytes) {
  const hash = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  return Array.from(hash, (b) => b.toString(16).padStart(2, '0')).join('');
}
// File-entry hosts can reserve resources/read for the selected file. Both declared
// routes return the same immutable chunk, verified against the manifest in this HTML.
let toolAssets = false;
async function assetBlob(key) {
  if (!toolAssets) {
    const uri = 'officesdk-asset://bundle/' + key;
    try {
      const { contents } = await rpc('resources/read', { uri });
      const item = contents.find((c) => c.uri === uri && typeof c.blob === 'string');
      if (item) return item.blob;
    } catch {}
    toolAssets = true;
  }
  return (await tool('office_bundle', { digest: key }))._meta.blob;
}
async function loadSuite(suite) {
  const asset = BUILTIN_SUITES[suite];
  if (!asset) throw Error('此格式缺少本地编辑器');
  const parts = [];
  for (let i = 0; i < asset.parts.length; i += 4) {
    const group = asset.parts.slice(i, i + 4);
    const data = await Promise.all(
      group.map(async (key) => {
        const bytes = decode(await assetBlob(key));
        if ((await sha256(bytes)) !== key) throw Error('内置资源校验失败');
        return bytes;
      }),
    );
    parts.push(...data);
  }
  const packed = new Blob(parts);
  if ((await sha256(await packed.arrayBuffer())) !== asset.sha256) throw Error('编辑器版本校验失败');
  const { styles, code } = await new Response(
    packed.stream().pipeThrough(new DecompressionStream('gzip')),
  ).json();
  for (const css of styles) {
    const tag = document.createElement('style');
    tag.textContent = css.text;
    if (css.href) tag.dataset.href = css.href;
    document.head.append(tag);
  }
  // Only the exact byte sequence named by this installed widget may run here.
  for (const js of code) {
    const tag = document.createElement('script');
    if (suite === 'presentation') tag.officeViewBlob = viewBlob;
    tag.textContent = js;
    document.head.append(tag);
    tag.remove();
  }
}
async function io(action, data = {}) {
  const result = await tool('office_view', {
    viewId: session.viewId,
    capability: session.capability,
    action,
    data,
  });
  return result._meta.value;
}
const deliveryWidget=document.documentElement.hasAttribute('data-delivery-widget');
let mode,delivery,visible=false;
function publishActive(){
  if(!session || document.hidden || !visible || document.documentElement.dataset.officeSurface!=='editor')return;
  return tool('office_active_tab',{viewId:session.viewId,capability:session.capability,active:true}).catch(()=>{});
}
function visibility(shown){
  const was=visible;visible=shown;
  if(shown){if(!was)publishActive()}
  else if(was && session)void tool('office_active_tab',{viewId:session.viewId,capability:session.capability,active:false}).catch(()=>{});
}
new IntersectionObserver(([entry])=>visibility(entry.isIntersecting && !document.hidden)).observe(document.getElementById('editor-root'));
document.addEventListener('visibilitychange',()=>visibility(!document.hidden && document.getElementById('editor-root').getBoundingClientRect().height>0));
addEventListener('focus',publishActive);
document.getElementById('editor-root').addEventListener('pointerdown',publishActive,{capture:true});
document.getElementById('office-chrome').addEventListener('focusin',publishActive);
function syncDelivery(){
  if(!deliveryWidget || !delivery || !mode || delivery.rendered)return;
  delivery.rendered=true;
  document.documentElement.dataset.officeSurface='delivery';
  renderCards({files:delivery.files,tool,reservedSpace:true,
    open:file=>rpc('openai/files/open',{path:file.path}),
    resize:height=>{if(mode==='inline' && height>0)notify({method:'ui/notifications/size-changed',params:{height}})},
    report:show});
}
function hostContext(context){
  applyHostContext(context);
  if(context?.displayMode){mode=context.displayMode;syncDelivery()}
}
async function host(action, fields = {}) {
  if (action === 'save') {
    if (!file || !session.writable) throw Error(localMessage('原件只读'));
    const res = await rpc('openai/resources/write', {
      uri: file.resourceUri,
      blob: fields.blob,
      ...(etag && { ifMatch: etag }),
    });
    if (res.outcome !== 'saved')
      throw Error(localMessage(res.outcome === 'conflict' ? '原件已有新版本，当前修改仍在编辑器中' : '宿主未能保存原件'));
    etag = res.etag;
    return { saved: file.name };
  }
  if (action === 'selection') {
    const context=await rpc('ui/update-model-context', {
      structuredContent: {
        name: session.name,
        viewId: session.viewId,
        selections: fields.references,
        tool: 'officesdk_rewrite_selection',
      },
    });
    if(context?.isError)throw Error('Could not attach the selection.');
    try {
      const sent=await rpc('ui/message', { role:'user', content:[{type:'text',text:String(fields.instruction)}] });
      if(sent?.isError)throw Error('Could not send the editing instructions.');
      return sent;
    } finally {
      await rpc('ui/update-model-context',{content:[],structuredContent:{}}).catch(()=>{});
    }
  }
  if (action === 'openFile') return hostInteractions({openFileTab:path=>rpc('openai/files/open',{path})}).openFile(fields.path);
  if (action === 'website') return rpc('ui/open-link', { url: 'https://officesdk.com/' });
  throw Error('未知宿主操作');
}
async function kitFetch(url, options = {}) {
  const { pathname, searchParams: q } = new URL(url),
    prefix = '/kit/v/' + session.viewId + '/';
  const json = (obj) => Response.json(obj ?? {});
  if (pathname === '/kit/static/resources/catalog.json') return json(BUILTIN_CATALOG);
  if (pathname === '/kit/fonts/catalog') return json(await io('fontCatalog'));
  if (pathname === '/kit/fonts/file') {
    const r = await io('font', { resourceId: q.get('resourceId') });
    return new Response(decode(r.blob), {
      headers: { 'Content-Type': r.mime || 'application/octet-stream' },
    });
  }
  if (!pathname.startsWith(prefix)) throw Error('未知文档资源');
  const route = pathname.slice(prefix.length);
  if (route === 'content') {
    const r = await io('content');
    const refs = new Set(
      r.text.match(/(?:modoc-assets?|mop-asset):\/{1,2}(?:media|image)\/[a-zA-Z0-9._-]+/g) || [],
    );
    await Promise.all(
      Array.from(refs, async (reference) => {
        try {
          const data = await io('media', { reference });
          rememberMedia(reference, decode(data.blob), data.mime);
        } catch {}
      }),
    );
    return new Response(r.text, { headers: { 'X-Next-Change-Set-Revision': String(r.revision ?? '') } });
  }
  if (route === 'meta' || route === 'abandon') return json(await io(route));
  if (route === 'change') return json(await io('change', JSON.parse(options.body)));
  if (route.startsWith('media/')) {
    const reference = decodeURIComponent(route.slice(6));
    const r = await io('media', { reference, purpose: q.get('purpose') || 'display' });
    return new Response(decode(r.blob), {
      headers: { 'Content-Type': r.mime || 'application/octet-stream' },
    });
  }
  if (route === 'media' && options.method === 'POST') {
    const r = await io('addMedia', {
      blob: await asBase64(options.body),
      extension: q.get('extension'),
      kind: q.get('kind') || undefined,
    });
    rememberMedia(r.reference, options.body, 'image/' + q.get('extension'));
    return json(r);
  }
  if (route === 'media' && options.method === 'DELETE')
    return json(await io('removeMedia', { reference: q.get('reference') }));
  throw Error('此文档操作未注册');
}
async function mount(r, focusMode = false) {
  if (session || opening) return;
  if (!r?.structuredContent) return;
  if (r.structuredContent.deliveryFiles || document.documentElement.dataset.officeSurface === 'delivery') return;
  opening = true;
  const loadingScreen = document.getElementById('office-editor-loading');
  loadingScreen.hidden = false;
  try {
    if (r.structuredContent.file) {
      file = r.structuredContent.file;
      const { contents } = await rpc('resources/read', {
        uri: file.resourceUri,
        _meta: { 'openai/resource': { representation: 'blob' } },
      });
      const item = contents.find((c) => c.uri === file.resourceUri && typeof c.blob === 'string');
      if (!item) throw Error('Codex 未返回原件');
      const rights = item._meta?.['openai/resource'] || {};
      etag = rights.etag;
      r = await tool('office_attach', {
        name: file.name,
        resourceUri:file.resourceUri,
        blob: item.blob,
        writable: rights.writable === true,
      });
    }
    if (!r._meta?.capability) throw Error('宿主尚未载入此版本的 OfficeSDK');
    session = { ...r.structuredContent, capability: r._meta.capability };
    document.title=session.name;
    const state = await io('state');
    let assets;
    const loadAssets = () => (assets ??= loadSuite(state.suite));
    toolbar = createToolbar({ state, io, host, canSendSelection:()=>!announcedCapabilities || Boolean(announcedCapabilities.message?.text && announcedCapabilities.updateModelContext), focusMode: focusMode || r._meta.focusMode === true });
    const pageUrl = new URL('https://officesdk.invalid/kit/static/page/index.html');
    pageUrl.search = new URLSearchParams({
      view: state.id,
      revision: 1,
      lang: document.documentElement.lang || navigator.language,
      ...(state.previousZoom && {previousZoom:state.previousZoom}),
      ...(state.generation.initialBlank && { generation: state.generation.initialBlank }),
    });
    await startNative({
      pageUrl: pageUrl.href,
      loadAssets,
      appChannel: toolbar.channel,
      fetch: kitFetch,
      resolveMedia,
    });
    await publishActive();
    await tool('office_ready', { viewId: session.viewId, capability: session.capability });
    notice.hidden = true;
    console.info('[OfficeSDK] 已载入内置编辑器', BUILTIN_VERSION, state.suite);
  } finally {
    loadingScreen.hidden = true;
    opening = false;
  }
}
addEventListener('message', async (e) => {
  const m = e.data;
  if (e.source !== parent || m?.jsonrpc !== '2.0' || (hostOrigin && e.origin !== hostOrigin)) return;
  if (m.method === 'ui/notifications/host-context-changed') {
    hostContext(m.params);
    return;
  }
  if (m.id != null && !m.method && pending.has(m.id)) {
    const p = pending.get(m.id);
    clearTimeout(p.timer);
    pending.delete(m.id);
    if (!hostOrigin && e.origin !== 'null') hostOrigin = e.origin;
    if (m.error) p.reject(Error(m.error.message));
    else p.resolve(m.result);
    return;
  }
  if (!deliveryWidget && m.method === 'ui/notifications/tool-input' && m.params?.arguments?.file)
    mount({ structuredContent: { file: m.params.arguments.file } }).catch(show);
  if (m.method === 'ui/notifications/tool-result') {
    if(deliveryWidget && m.params?.structuredContent?.deliveryFiles){
      if(!delivery)delivery={id:m.params._meta?.deliveryId,files:m.params.structuredContent.deliveryFiles};
      syncDelivery();
    }else if(!deliveryWidget)mount(m.params).catch(show);
  }
  if (m.method === 'ui/resource-teardown') {
    try {
      if (opening) throw Error('编辑器正在打开');
      await toolbar?.beforeClose();
      if (session) await tool('office_detach', { viewId: session.viewId, capability: session.capability });
      toolbar?.stop();
      session = null;
      releaseMedia();
      notify({ id: m.id, result: {} });
    } catch (error) {
      show(error);
      notify({ id: m.id, error: { code: -32000, message: error.message } });
    }
  }
});
rpc('ui/initialize', {
  appInfo: { name: 'OfficeSDK', version: BUILTIN_VERSION },
  protocolVersion: '2026-01-26',
  appCapabilities: { availableDisplayModes: deliveryWidget ? ['inline'] : ['fullscreen', 'inline'] },
})
  .then((result) => {
    announcedCapabilities=result.hostCapabilities;
    hostContext({...result.hostContext,displayMode:result.hostContext?.displayMode || (deliveryWidget?'inline':'fullscreen')});
    notify({ method: 'ui/notifications/initialized', params: {} });
  })
  .catch(show);
