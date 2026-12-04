'use strict';
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const {createHash} = require('node:crypto');

const projectStore = path.join(os.homedir(), 'Library/Application Support/OfficeSDK MiniMax/projects');
const trialRoot = path.join(os.homedir(), 'Documents/OfficeSDK-MiniMax');
function marker(folder, store) {
  const stat = fs.statSync(folder);
  const id = createHash('sha256').update(JSON.stringify([folder, stat.dev, stat.ino])).digest('hex');
  return path.join(store, id);
}
// Only the host's prompt hook registers its actual working directory. The Mini App
// cannot turn a path supplied by the model or by a web page into a project grant.
function registerProject(cwd, store = projectStore) {
  if (!cwd || !path.isAbsolute(cwd) || fs.realpathSync(cwd) !== fs.realpathSync(process.cwd())) return;
  const folder = fs.realpathSync(cwd);
  if (folder === path.parse(folder).root || folder === os.homedir() ||
      folder.split(path.sep).some(part => part.startsWith('.')) || !fs.statSync(folder).isDirectory()) return;
  if (folder === trialRoot) return folder;
  fs.mkdirSync(store, {recursive: true, mode: 0o700});
  const stat = fs.lstatSync(store);
  if (!stat.isDirectory() || stat.uid !== process.getuid() || (stat.mode & 0o077)) throw Error('项目目录登记不可用');
  try { fs.closeSync(fs.openSync(marker(folder, store), 'wx', 0o600)); }
  catch (error) { if (error.code !== 'EEXIST') throw error; }
  return folder;
}
function projectFor(directory, fallback, store = projectStore) {
  if (!path.isAbsolute(directory) || path.resolve(directory) !== directory ||
      directory.split(path.sep).some(part => part.startsWith('.')) ||
      fs.realpathSync(directory) !== directory || !fs.statSync(directory).isDirectory())
    throw Error('请选择当前本地项目中的普通目录');
  for (let parent = directory; parent !== path.dirname(parent); parent = path.dirname(parent)) {
    if (parent === fallback) return parent;
    try {
      const stat = fs.lstatSync(marker(parent, store));
      if (stat.isFile() && stat.uid === process.getuid() && !(stat.mode & 0o077)) return parent;
    } catch (error) { if (error.code !== 'ENOENT') throw error; }
  }
  throw Error('此目录尚未由 MiniMax 当前本地项目的办公请求打开');
}
function requireCreationPath(file) {
  if (typeof file !== 'string' || !path.isAbsolute(file)) {
    throw Error('聊天新建文件需要当前 MiniMax 项目内的完整绝对路径。请把本次会话的工作目录与文件名合并后重试。');
  }
}
module.exports = {projectStore, trialRoot, registerProject, projectFor, requireCreationPath};
