import {mkdir, readdir, unlink, writeFile} from 'node:fs/promises';
import path from 'node:path';

const modules = ['save', 'saveAs', 'print', 'focus', 'slideshow'];
const defaultHidden = new Set(['saveAs', 'print']);

// Each file records a single departure from the default. Different windows can
// change different buttons without rewriting each other's preferences.
export async function toolbarHidden(data) {
  const directory = path.join(data, 'toolbar-preferences');
  const overrides = await readdir(directory).catch(error => {
    if (error.code !== 'ENOENT') throw error;
    return [];
  });
  return modules.filter(id => defaultHidden.has(id) !== overrides.includes(id));
}

export async function setToolbarHidden(data, id, hidden) {
  if (!modules.includes(id) || typeof hidden !== 'boolean') throw Error('无效的快捷工具栏选项');
  const directory = path.join(data, 'toolbar-preferences');
  await mkdir(directory, {recursive:true, mode:0o700});
  const marker = path.join(directory, id);
  if (hidden !== defaultHidden.has(id)) {
    await writeFile(marker, '', {mode:0o600});
  } else {
    await unlink(marker).catch(error => { if (error.code !== 'ENOENT') throw error; });
  }
  return toolbarHidden(data);
}
