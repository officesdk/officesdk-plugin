import fs from 'node:fs/promises';
import path from 'node:path';

// npm preserves the checkout's file modes in its tar header. Both build paths
// call this on a disposable copy only, never on the source or a linked file.
export async function normalizePackageFiles(root, bins = {}) {
  const executables = new Set(Object.values(bins).map(name => path.resolve(root, name)));
  for (const item of await fs.readdir(root, { recursive: true, withFileTypes: true })) {
    if (item.isDirectory()) continue;
    const file = path.resolve(item.parentPath, item.name);
    const stat = await fs.lstat(file);
    if (!stat.isFile() || stat.nlink !== 1) throw new Error(`unexpected distribution file: ${item.name}`);
    const mode = executables.has(file) ? 0o755 : 0o644;
    if ((stat.mode & 0o7777) !== mode) await fs.chmod(file, mode);
  }
}
