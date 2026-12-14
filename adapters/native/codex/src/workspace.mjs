import path from 'node:path';
import {homedir} from 'node:os';
import {fileURLToPath} from 'node:url';
import {lstat, mkdir, readFile, realpath} from 'node:fs/promises';

// Only an absent workspace may fall back. Never replace a denied or invalid project with cwd.
export async function codexRoots(server, home = homedir(), configured = process.env.OFFICESDK_WORKSPACE) {
  if (server.getClientCapabilities()?.roots) {
    let roots;
    try {
      ({roots} = await server.listRoots());
    } catch (error) {
      if (error.code !== -32601) throw Error('无法读取 Codex 工作区，请重新选择项目文件夹后重试。');
    }
    if (roots?.length) {
      const local = roots.filter(r => r.uri.startsWith('file:')).map(r => fileURLToPath(r.uri));
      if (!local.length) throw Error('请在 Codex 选择本地项目文件夹，或通过文件入口打开原件。');
      return local;
    }
  }
  const base = path.join(home, '.officesdk', 'codex');
  if (configured) {
    if (!path.isAbsolute(configured)) throw Error('请指定绝对路径作为 Codex 工作区。');
    return [configured];
  }
  let settings;
  try { settings = JSON.parse(await readFile(path.join(base,'settings.json'),'utf8')); }
  catch (error) { if (error.code !== 'ENOENT') throw error; }
  if (settings?.workspace) {
    if (!path.isAbsolute(settings.workspace)) throw Error('请重新选择 Codex 项目文件夹。');
    return [settings.workspace];
  }
  // Projectless chats can work with OfficeSDK's own originals only, never the home directory.
  let dir = await realpath(home);
  for (const part of ['.officesdk','codex','drafts']) {
    dir = path.join(dir, part);
    try { await mkdir(dir,{mode:0o700}); }
    catch (error) {
      if (error.code !== 'EEXIST') throw Error('无法创建 OfficeSDK 草稿目录，请在 Codex 选择可写项目文件夹后重试。');
    }
    if (!(await lstat(dir)).isDirectory() || await realpath(dir) !== dir)
      throw Error('OfficeSDK 草稿目录无效，请在 Codex 选择本地项目文件夹。');
  }
  return [dir];
}

// Resolve every segment before creating the next one. A recursive mkdir could
// otherwise create directories outside the workspace through an existing link.
export async function creationPath(roots, input, {planOnly=false}={}) {
  const file = path.resolve(roots[0], input);
  const root = roots.find(dir => {
    const rest = path.relative(dir, file);
    return rest && !path.isAbsolute(rest) && rest !== '..' && !rest.startsWith('..'+path.sep);
  });
  if (!root) throw Error('文件在当前工作区以外。请使用工作区内的相对文件名。');
  let dir = root;
  for (const part of path.relative(root, path.dirname(file)).split(path.sep).filter(Boolean)) {
    dir = path.join(dir, part);
    if (!planOnly) {
      try { await mkdir(dir, {mode:0o700}); }
      catch (error) {
        if (error.code !== 'EEXIST') throw Error('无法创建子目录，请改用当前工作区内的文件名。');
      }
    }
    let info;
    try { info = await lstat(dir); }
    catch (error) {
      if (planOnly && error.code === 'ENOENT') break;
      throw error;
    }
    if (!info.isDirectory() || await realpath(dir) !== dir)
      throw Error('请使用当前工作区内的普通目录。');
  }
  return file;
}
