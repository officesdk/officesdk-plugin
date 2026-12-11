import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { installSharedEditorCatalog } from '../shared-editor-catalog.mjs';

const bundle = new URL('../../components/vendor/editor/bundle/offline-editor.js', import.meta.url);
test('the build refuses an unknown editor instead of silently dropping the compatibility hooks', () => {
  assert.throws(() => installSharedEditorCatalog(''), /Unrecognized Office Kit catalog hook/);
});

test('shared resource parsing and mount use only supported slots and retain path, digest and asset validation',
  { skip: existsSync(bundle) ? false : 'run npm run vendor to fetch the pinned editor' }, async t => {
    const dir = await mkdtemp(join(tmpdir(), 'editor-catalog-'));
    t.after(() => rm(dir, { recursive: true, force: true }));
    const file = join(dir, 'test-editor.mjs');
    // Export the pinned bundle's private mount and defaults only in this test.
    await writeFile(file, installSharedEditorCatalog(await readFile(bundle, 'utf8')) +
      '\nexport {Te as mountComponents, mn as defaults};');
    const sdk = await import(pathToFileURL(file));
    const digest = 'sha256-' + 'A'.repeat(43) + '=';
    const catalog = {
      format: 1,
      files: {},
      sharedLocales: { 'en-US': { path: 'locales/fe-common/en-US.js', namespaces: ['editor'] } },
      suites: { document: { root: 'writer/', scripts: ['editor.js'], styles: { ltr: [], rtl: [] },
        locales: { 'en-US': 'locales/writer/en-US.js' }, components: sdk.defaults('document') } },
    };
    const components = catalog.suites.document.components;
    for (const path of ['locales/fe-common/en-US.js', 'writer/editor.js', 'writer/locales/writer/en-US.js',
      ...components.scripts, ...components.styles, 'new.js', 'new.css']) catalog.files[path] = digest;
    assert.deepEqual(sdk.parseResourceCatalog(catalog).suites.document.components, components);
    catalog.suites.markdown = {};
    catalog.suites.diagram = {};
    assert.throws(() => sdk.parseResourceCatalog(catalog), /套件未接入/);
    components.slots = ['contextToolbar', 'findReplace'];
    components.scripts = ['new.js'];
    components.styles = ['new.css'];
    const parsed = sdk.parseSharedResourceCatalog(catalog);
    assert.deepEqual(Object.keys(parsed.suites), ['document']);
    const selected = parsed.suites.document.components;
    assert.deepEqual(selected, { slots: ['findReplace'], scripts: ['new.js'], styles: ['new.css'] });
    const doc = { defaultView: { OfflineSuiteComponents: { findReplace: { render() {} }, contextToolbar: { render() {} } } } };
    assert.deepEqual(Object.keys(sdk.mountComponents(doc, 'document', selected.slots)), ['findReplace']);
    assert.throws(() => sdk.mountComponents(doc, 'document'), sdk.ResourceError);
    assert.deepEqual(sdk.parseResourceCatalog(sdk.parseResourceCatalog(parsed)), parsed);
    assert.throws(() => sdk.parseResourceCatalog(structuredClone(parsed)), /组件资源映射错误/);
    assert.throws(() => sdk.parseResourceCatalog(catalog), /组件资源映射错误/);
    assert.deepEqual(components.slots, ['contextToolbar', 'findReplace']);
    for (const scripts of [['../escape.js'], ['https://invalid.example/a.js'], ['missing.js'], ['new.js', 'new.js'], [null]]) {
      components.scripts = scripts;
      assert.throws(() => sdk.parseSharedResourceCatalog(catalog), sdk.ResourceError);
    }
    components.scripts = ['new.js'];
    catalog.files['new.js'] = 'not-a-digest';
    assert.throws(() => sdk.parseSharedResourceCatalog(catalog), /资源摘要错误/);
  });
