// Only the card renderer is bundled. Leave the SDK entry and its imports readable.
import {build} from 'esbuild';
import {readFile, writeFile} from 'node:fs/promises';
import {fileURLToPath} from 'node:url';

const desktop = new URL('../../catalog/hermes/desktop/', import.meta.url);
const entry = new URL('plugin.js', desktop);
const plugin = await readFile(entry, 'utf8');
const boundary = plugin.indexOf('// src/desktop.mjs\n');
if (boundary < 0) throw Error('Missing Hermes SDK entry');
const bundle = await build({
  entryPoints: [fileURLToPath(new URL('card.mjs', desktop))],
  bundle: true, write: false, platform: 'browser', target: 'chrome125',
  format: 'iife', globalName: 'OfficeHermesCard', loader: {'.png':'dataurl'}, minify: true
});
const output = bundle.outputFiles[0].text + '\n' + plugin.slice(boundary);
if (process.argv.includes('--check')) {
  if (output !== plugin) throw Error('Rebuild the Hermes catalog cards with node tooling/suite/build-hermes-catalog-cards.mjs');
} else {
  await writeFile(entry, output);
}
