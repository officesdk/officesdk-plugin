import {execFile} from 'node:child_process';
import {unlink} from 'node:fs/promises';
import path from 'node:path';
import {promisify} from 'node:util';
import {project} from './common.mjs';

const run = promisify(execFile);
const cache = new Map();
const inflight = new Map();

// Identical chat cards share the extraction. Keep only a small number of local previews in memory.
export function readCardPreview(key, snapshot, visibleSlides) {
  if (cache.has(key)) {
    const value = cache.get(key);
    cache.delete(key);
    cache.set(key, value);
    return Promise.resolve(value);
  }
  if (inflight.has(key)) return inflight.get(key);
  if (inflight.size >= 3) return Promise.resolve({retry: true});
  const job = (async () => {
    const source = await snapshot();
    try {
      const {stdout} = await run('/usr/bin/python3', [
        path.join(project, 'bin/card-preview.py'), source.file, JSON.stringify(visibleSlides)
      ], {timeout: 35000, maxBuffer: 2 * 1024 * 1024});
      const result = JSON.parse(stdout);
      cache.set(key, result);
      if (cache.size > 20) cache.delete(cache.keys().next().value);
      return result;
    } finally {
      if (source.temporary) await unlink(source.file).catch(() => {});
    }
  })().finally(() => inflight.delete(key));
  inflight.set(key, job);
  return job;
}
