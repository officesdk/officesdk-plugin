import {editorLoadingCss} from '../../../../packages/workspace/editor-loading.mjs';
import {enableSheetLocales, upstreamEditorSha256} from '../../../../scripts/editor-locale-build.mjs';
import path from 'node:path';
import { mkdir, readFile, writeFile, readdir, unlink } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { gzipSync } from 'node:zlib';
import { bounds } from './sheet-bounds.mjs';

const digest = (b) => createHash('sha256').update(b).digest('hex');
const mime = {
  svg: 'image/svg+xml',
  png: 'image/png',
  gif: 'image/gif',
  jpg: 'image/jpeg',
  woff: 'font/woff',
  woff2: 'font/woff2',
  ttf: 'font/ttf',
};
function replaceOnce(s, from, to) {
  if (s.split(from).length !== 2) throw Error('当前 DSH 编辑器与内置资源适配不一致: ' + from);
  return s.replace(from, () => to);
}
export async function buildBuiltin({ root, repo, out, build, version, layout, suiteRoot }) {
  const kit = suiteRoot;
  const core = path.join(repo, 'packages/core/src/browser');
  const dest = path.join(out, 'web/assets');
  await mkdir(dest, { recursive: true });
  const catalog = JSON.parse(await readFile(path.join(kit, 'catalog.json')));
  async function vetted(file) {
    const bytes = await readFile(path.join(kit, file));
    if (catalog.files[file] !== 'sha256-' + createHash('sha256').update(bytes).digest('base64'))
      throw Error('SDK 文件校验失败 ' + file);
    return bytes;
  }
  async function css(file, raw) {
    let source = raw ?? (await vetted(file)).toString();
    for (const match of new Set([...source.matchAll(/url\(([^)]+)\)/g)].map((m) => m[1]))) {
      const target = match.trim().replace(/^['"]|['"]$/g, '');
      if (/^(data:|#|%23)/i.test(target)) continue;
      const clean = target.split(/[?#]/)[0];
      const asset = path.posix.normalize(path.posix.join(path.posix.dirname(file), clean));
      if (!catalog.files[asset]) throw Error('CSS 资源未登记 ' + asset);
      const bytes = await vetted(asset);
      const data =
        'data:' +
        (mime[path.extname(asset).slice(1)] || 'application/octet-stream') +
        ';base64,' +
        bytes.toString('base64');
      source = source.replaceAll('url(' + match + ')', 'url(' + data + ')');
    }
    return source;
  }
  async function inlineImages(js, suite) {
    const matches =
      suite === 'document'
        ? /new URL\(`(assets\/[\w.-]+\.(?:png|svg|gif|woff2?))`,document\.currentScript&&document\.currentScript\.tagName\.toUpperCase\(\)===`SCRIPT`&&document\.currentScript\.src\|\|document\.baseURI\)\.href/g
        : /\b\w+\.p\+"(assets\/[\w.-]+\.(?:png|svg|gif|woff2?))"/g;
    const root = suite === 'document' ? 'writer/' : suite === 'presentation' ? 'ppt/ppt-sdk/' : 'sdk-sheet/';
    const replacements = new Map();
    for (const [expression, relative] of js.matchAll(matches)) {
      if (replacements.has(expression) || !catalog.files[root + relative]) continue;
      const b = await vetted(root + relative);
      replacements.set(
        expression,
        JSON.stringify('data:' + mime[path.extname(relative).slice(1)] + ';base64,' + b.toString('base64')),
      );
    }
    return js.replace(matches, (value) => replacements.get(value) ?? value);
  }
  const suites = {},
    chunks = new Set();
  for (const suite of ['document', 'sheet', 'presentation']) {
    const spec = catalog.suites[suite];
    const locales = ['zh-CN','en-US'];
    const lazy = Object.keys(catalog.files).filter((p) =>
      suite === 'sheet'
        ? /^sdk-sheet\/[^/]+\.chunk\.js$/.test(p)
        : suite === 'presentation' &&
          /^ppt\/ppt-sdk\/code\/[^/]+\.js$/.test(p) &&
          !p.includes("/metafile-raster-") && // A worker entry, never a window script.
          !spec.scripts.includes(p.slice(4)),
    );
    const scripts = [
      'shared/react.js', 'shared/react-dom.js', 'shared/react-aliases.js',
      'shared/s18n.js',
      ...locales.flatMap(lang=>[catalog.sharedLocales[lang].path,spec.root+(suite==='sheet'?'locales/lizard-service-excel-sdk/'+lang+'.js':spec.locales[lang])]),
      ...(spec.components?.scripts ?? []),
      ...lazy,
      ...spec.scripts.map((p) => spec.root + p),
    ];
    const styles = [
      ...(spec.theme?.styles ?? []),
      ...spec.styles.ltr.map((p) => spec.root + p),
      ...(spec.components?.styles ?? []),
    ];
    const code = [];
    for (const name of scripts) {
      let js = (await vetted(name)).toString();
      // All presentation chunks are in this package. Webpack's script-tag URL discovery has no URL in an inline App.
      if (suite === 'presentation' && js.includes('Automatic publicPath is not supported')) {
        const re = /if\(!([a-zA-Z_$][\w$]*)\)throw (?:new )?Error\("Automatic publicPath is not supported in this browser"\)/g;
        if (!re.test(js)) throw Error('未知的 PPT 公开资源目录逻辑');
        js = js.replace(re, (_, variable) => 'if(!'+variable+')'+variable+'="officesdk-asset://bundle/ppt/code/"');
      }
      if (name === 'ppt/ppt-sdk/code/282-318fc31f.js') {
        // The MCP App supplies document images directly. Capture its local reader
        // while the chunk registers, so the renderer needn't fetch a blob URL.
        const load = 'async load(e,t){let r=await fetch(e,t);';
        js = '{const widgetMedia=document.currentScript.officeViewBlob;' + replaceOnce(js, load,
          'async load(e,t){const blob=widgetMedia(typeof e==="string"?e:e?.href??"");if(blob){t?.signal?.throwIfAborted();return new Uint8Array(await blob.arrayBuffer())}let r=await fetch(e,t);') + '}';
      }
      if (name.startsWith('ppt/ppt-sdk/code/sdk-')) {
        const locate = 'let n=document.currentScript;if(!(n instanceof HTMLScriptElement)||!n.src)throw Error("Offline Presentation SDK requires an external classic script entry.");r.p=new URL("../",n.src).href;';
        js = replaceOnce(js, locate, 'r.p="officesdk-asset://bundle/ppt/";');
      }
      if (suite === 'document' && name.startsWith('writer/writer-sdk-')) {
        // wasm-bindgen accepts a BufferSource directly. The verified module is already in this JS bundle.
        const embedded = /new URL\(`data:application\/wasm;base64,([A-Za-z0-9+/=]+)`,``\+a\)/g;
        const matches = [...js.matchAll(embedded)];
        if (
          matches.length !== 1 ||
          !Buffer.from(matches[0][1], 'base64')
            .subarray(0, 4)
            .equals(Buffer.from([0, 97, 115, 109]))
        )
          throw Error('未知的 Writer WASM 入口');
        js = js.replace(embedded, (_, bytes) => 'Uint8Array.from(atob("' + bytes + '"), c=>c.charCodeAt(0))');
      }
      if (name === 'sdk-sheet/index.js') {
        const binarySearch =
          /73076:function\(t\)\{"use strict";function e\(t,e,n,r,i,o\).*?(?=,25730:function\()/s;
        if (!binarySearch.test(js)) throw Error('未知的表格查找组件');
        js = js.replace(binarySearch, () => '73076:' + bounds.toString());
        js = replaceOnce(
          js,
          'new URL("./", document.currentScript.src).href',
          '"officesdk-asset://bundle/sheet/"',
        );
      }
      code.push(await inlineImages(js, suite));
    }
    const stylesText = await Promise.all(
      styles.map(async (file) => ({ text: await css(file), href: file.replace(/^ppt\/ppt-sdk\//, '') })),
    );
    if (suite === 'sheet')
      stylesText.push({
        text: await readFile(path.join(out, 'resources/host-fonts/sheet-host-fonts.css'), 'utf8'),
      });
    const packed = gzipSync(Buffer.from(JSON.stringify({ code, styles: stylesText })), { level: 6 });
    const parts = [];
    for (let i = 0; i < packed.length; i += 192 * 1024) {
      const part = packed.subarray(i, i + 192 * 1024),
        key = digest(part);
      chunks.add(key);
      parts.push(key);
      await writeFile(path.join(dest, key), part);
    }
    suites[suite] = { parts, sha256: digest(packed) };
  }
  for (const name of await readdir(dest))
    if (/^[a-f0-9]{64}$/.test(name) && !chunks.has(name)) await unlink(path.join(dest, name));
  for (const old of ['editor.html', 'editor.js'])
    await unlink(path.join(out, 'web', old)).catch((e) => {
      if (e.code !== 'ENOENT') throw e;
    });
  await writeFile(path.join(out, 'web/assets.json'), JSON.stringify([...chunks]));
  const icons = {};
  for (const ext of ['docx', 'xlsx', 'pptx'])
    icons[ext] =
      'data:image/png;base64,' +
      (await readFile(path.join(out, 'web/icons', ext + '.png'))).toString('base64');
  const original = (await readFile(path.join(out, 'resources/editor/bundle/offline-editor.js'))).toString();
  if (digest(original) !== upstreamEditorSha256)
    throw Error('编辑器版本已变更，请重新验证宿主适配');
  let sdk =
    'import {isViewMedia} from ' + JSON.stringify(path.join(root, 'web/view-media.mjs')) + ';\n' + enableSheetLocales(original);
  sdk = replaceOnce(
    sdk,
    'const i=new URL(e.resolveReadUrl(r.url));',
    'const owned=e.resolveReadUrl(r.url);if(isViewMedia(owned))return {...r,url:owned};const i=new URL(owned);',
  );
  // Replace only resource acquisition. The three SDK factories, language check,
  // suite check, editor/session lifecycle and document transformations stay upstream.
  for (const [fn, name, file] of [
    ['ai', 'createWriterSDK', 'writer/esm/offline-loader.js'],
    ['oi', 'createSheetSDK', 'sdk-sheet-loader/esm/loader.js'],
    ['ui', 'createPresentationSDK', 'ppt/esm/loader.js'],
  ]) {
    await vetted(file);
    const header = 'async function ' + fn + '(e,t){';
    sdk =
      'import {' +
      name +
      '} from ' +
      JSON.stringify(path.join(kit, file)) +
      ';\n' +
      replaceOnce(sdk, header, header + 'if(t.builtin)return ' + name + ';');
  }
  sdk = replaceOnce(
    sdk,
    'async function ct(e){',
    'async function ct(e){if(e.builtin){await e.builtin(e.suite);await e.selectLanguage(e.language);await e.verifySuiteEntry();return {release(){}}}',
  );
  const imageFormats = JSON.parse(await vetted(catalog.suites.document.root + 'image-formats.json'));
  sdk = replaceOnce(sdk, 'async function _t(e){', 'async function _t(e){if(e.builtin)return $t(' + JSON.stringify(imageFormats) + ');');
  const entry = await readFile(path.join(core, 'kit-page-entry.mjs'), 'utf8');
  const kitPage = await readFile(path.join(core, 'kit-page.mjs'), 'utf8');
  let page = replaceOnce(
    kitPage,
    'loadEditor, createAgent })',
    'loadEditor, createAgent, pageUrl, appChannel, resolveMedia, loadAssets })',
  );
  page = page.replaceAll('window.location.href', 'pageUrl');
  page = replaceOnce(
    page,
    'if (event?.isTrusted !== false) acted = true;',
    "if (event?.isTrusted !== false && !event.composedPath().includes(document.getElementById('office-chrome'))) acted = true;",
  );
  page = replaceOnce(
    page,
    'if (!playbackFrame && document.documentElement?.dataset)',
    'if (!appChannel && !playbackFrame && document.documentElement?.dataset)',
  );
  page = replaceOnce(
    page,
    'const channel = createFrameChannel(',
    'const channel = appChannel ?? createFrameChannel(',
  );
  page = replaceOnce(
    page,
    'resources: { baseUrl: resourcesBase',
    'resources: { builtin: loadAssets, baseUrl: resourcesBase',
  );
  page = replaceOnce(
    page,
    'document.head.append(fonts);',
    '// The build includes sheet-host-fonts.css in the local stylesheet.',
  );
  page = replaceOnce(
    page,
    'return new URL(encodeURIComponent(kitReference), mediaBase).href;',
    'return resolveMedia(kitReference);',
  );
  page = replaceOnce(
    page,
    "if (meta.mode === 'view') await playReadOnly();\n        else await presentation.start();",
    'await presentation.start();',
  );
  const mediaModule = path.join(root, 'web/view-media.mjs');
  let sheetBridge =
    'import {viewBlob} from ' +
    JSON.stringify(mediaModule) +
    ';\n' +
    (await readFile(path.join(core, 'kit-sheet-assets.mjs'), 'utf8'));
  sheetBridge = replaceOnce(
    sheetBridge,
    'const reference = sheetMediaReference(url);',
    `const blob=viewBlob(url);
    if(blob)return blob.arrayBuffer().then(bytes=>({ok:true,status:200,contentType:blob.type,bytes}));
    const reference = sheetMediaReference(url);`,
  );
  const workerRead = "if (!url.startsWith('\${SCHEME}')) return nativeFetch(input, init);";
  sheetBridge = replaceOnce(
    sheetBridge,
    workerRead,
    `if(url.startsWith('data:image/') && url.length <= 16*1024*1024) {
      const comma=url.indexOf(','), mime=url.slice(5,comma).split(';');
      if(['image/png','image/jpeg','image/gif','image/webp'].includes(mime[0]) && mime[1]==='base64'){
        const pixels=Uint8Array.from(atob(url.slice(comma+1)),c=>c.charCodeAt(0));
        return Promise.resolve(new Response(pixels,{headers:{'content-type':mime[0]}}));
      }
    }
    if(!url.startsWith('\${SCHEME}') && !url.startsWith('blob:')) return nativeFetch(input,init);`,
  );
  const kitEntry =
    replaceOnce(
      entry.slice(0, entry.indexOf('startKitPage({ window, document, loadEditor')),
      'const loadEditor = url => import(/* @vite-ignore */ url);',
      'import * as sdk from "builtin-sdk"; const loadEditor = async () => sdk;',
    ) +
    '\nexport const startNative = options => startKitPage({window,document,loadEditor,createAgent,...options});';
  const bundle = await build({
    entryPoints: [path.join(root, 'web/builtin-app.mjs')],
    nodePaths: [path.join(repo,'node_modules')],
    bundle: true,
    format: 'iife',
    target: 'chrome130',
    write: false,
    minify: true,
    define: {
      BUILTIN_SUITES: JSON.stringify(suites),
      BUILTIN_VERSION: JSON.stringify(version),
      BUILTIN_CATALOG: JSON.stringify(catalog),
      BUILTIN_ICONS: JSON.stringify(icons),
    },
    plugins: [
      {
        name: 'pinned-editor',
        setup(b) {
          b.onResolve({ filter: /^(builtin-sdk|builtin-entry)$/ }, (args) => ({
            path: args.path,
            namespace: 'officesdk',
          }));
          b.onLoad({ filter: /.*/, namespace: 'officesdk' }, (args) => ({
            contents: args.path === 'builtin-sdk' ? sdk : kitEntry,
            resolveDir: core,
          }));
          b.onLoad({ filter: /\/kit-sheet-assets\.mjs$/ }, () => ({
            contents: sheetBridge,
            resolveDir: core,
          }));
          b.onLoad({ filter: /\/kit-page\.mjs$/ }, () => ({ contents: page, resolveDir: core }));
        },
      },
    ],
  });
  const loadingAsset = await readFile(path.join(repo, 'packages/workspace/editor-loading.svg'));
  const theme = editorLoadingCss('data:image/svg+xml;base64,' + loadingAsset.toString('base64')) +
    (await readFile(path.join(core, 'workspace-theme.css'), 'utf8')) +
    '\n' +
    (await readFile(path.join(root, 'web/theme.css'), 'utf8'));
  const html = (await readFile(path.join(root, 'web/widget.html'), 'utf8')).replace(
    '/* app-theme */',
    () => theme,
  );
  await writeFile(
    path.join(out, 'web/widget.html'),
    html.replace('<!-- file-website -->', () => layout?.websiteLink ?? '')
      .replace('/* file-website-style */', () => (layout?.websiteStyle ?? '')+(layout?.fileMenuStyle ?? ''))
      .replace('</head>', () => (layout ? '<style>' + layout.fileHeaderRibbon + '</style>' : '') + '</head>')
      .replace(
      '<!-- app-script -->',
      () => '<script>' + bundle.outputFiles[0].text.replace(/<\/script/gi, '<\\/script') + '</script>',
    ),
  );
}
