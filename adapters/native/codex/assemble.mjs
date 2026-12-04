// Run against the installed, verified SDK. The plugin archive carries only the
// recipe, the first-party integration, and the same pinned editor page as DSH.
import {fileURLToPath} from 'node:url';
import path from 'node:path';
import {readFile} from 'node:fs/promises';
import {build} from 'esbuild';
import {buildBuiltin} from './adapters/native/codex/scripts/builtin.mjs';
import * as layout from './packages/workspace/file-header.mjs';
const repo=fileURLToPath(new URL('.',import.meta.url));
const out=path.dirname(repo.replace(/\/$/,''));
const {version}=JSON.parse(await readFile(path.join(out,'plugin.json')));
await buildBuiltin({root:path.join(repo,'adapters/native/codex'),repo,out,version,build,layout,suiteRoot:process.argv[2]});
