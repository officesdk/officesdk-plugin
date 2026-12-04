import { readFile, mkdir } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { OfficeKitRuntime } from './runtime.mjs';

const root = fileURLToPath(new URL('../', import.meta.url));
const data = process.argv[2];
if (process.platform !== 'darwin' || process.arch !== 'arm64' || !data || !path.isAbsolute(data)) {
  throw new Error('OfficeSDK for Hermes requires an Apple silicon Mac and an absolute plugin data directory.');
}
if (Number.parseInt(process.versions.node, 10) < 22 || (process.versions.node.startsWith('22.') && Number(process.versions.node.split('.')[1]) < 19)) throw new Error('Node.js 22.19 or newer is required.');
const manifest = JSON.parse(await readFile(path.join(root, 'kit-manifest.json'), 'utf8'));
const profile = { kit: [{id: 'release'}], editor: [{id: 'npm'}] };
const runtime = new OfficeKitRuntime({manifest, dataRoot: data, packageRoot: root, profile});
try {
  await runtime.binary();
  const workspace = path.join(data, 'workspace');
  await mkdir(workspace, {recursive: true, mode: 0o700});
  console.log(JSON.stringify({kit: runtime.kitDir, editor: runtime.editorDir, node: process.execPath,
    workspace, pdfConverter: '/Applications/LibreOffice.app/Contents/MacOS/soffice'}));
} finally {
  runtime.dispose();
}
