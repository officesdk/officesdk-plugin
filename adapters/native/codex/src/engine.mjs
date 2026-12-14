import path from 'node:path';
import { tmpdir,homedir } from 'node:os';
import { viewOperation } from './view-transport.mjs';
import { randomBytes, randomUUID } from 'node:crypto';
import { access, constants, copyFile, link, lstat, mkdtemp, readFile, realpath, rm, stat, writeFile } from 'node:fs/promises';
import { KitDocuments, KitProcess } from '@kit';
import { liveTools } from './live-tools.mjs';
import { template } from './templates.mjs';
import { creationPath } from './workspace.mjs';

const office = /\.(docx|xlsx|pptx)$/i;
const MAX = 64 * 1024 * 1024;
const cap = () => randomBytes(32).toString('hex');
export async function makeEngine(plugin, workspace) {
  const scratch = await realpath(await mkdtemp(path.join(tmpdir(), 'officesdk-codex-')));
  const sessions = new Map(),
    plans = new Map(),
    live = liveTools({
      onConnect: (id) => {
        sessions.get(id).ready = true;
      },
      onDisconnect: (id) => {
        if (sessions.has(id)) sessions.get(id).ready = false;
      },
    });
  const roots = async () => Promise.all((await workspace()).map((p) => realpath(p)));
  async function checked(input, { existing = true, image = false, planOnly = false } = {}) {
    const dirs = await roots();
    if (!dirs.length)
      throw Error('当前宿主未提供工作区。请从 Codex 的文件入口打开原件，或配置本地测试工作区。');
    if (
      typeof input !== 'string' ||
      !input ||
      input.includes('\0') ||
      !(image ? /\.(png|jpe?g)$/i : office).test(input)
    )
      throw Error('文件扩展名无效');
    const requested = existing ? path.resolve(dirs[0], input) : await creationPath(dirs,input,{planOnly});
    if (planOnly) return requested;
    const dir = await realpath(path.dirname(requested));
    const file = path.join(dir, path.basename(requested));
    if (!dirs.some((root) => file.startsWith(root + path.sep))) throw Error('文件在当前工作区以外。新建请用相对文件名，打开已有文件请先在 Codex 选择所在项目或原件。');
    if (!existing) {
      try { await access(dir, constants.W_OK); }
      catch { throw Error('当前目录不可写，请在 Codex 中选择可写的项目文件夹后重试。'); }
    }
    if (existing && (!(await lstat(file)).isFile() || (await realpath(file)) !== file))
      throw Error('请选择普通文件');
    return file;
  }
  async function publish(target, bytes) {
    const tmp = path.join(path.dirname(target), '.officesdk-' + randomUUID());
    try {
      await writeFile(tmp, bytes, { flag: 'wx', mode: 0o600 });
      await link(tmp, target);
    } finally {
      await rm(tmp, { force: true });
    }
  }
  function plan(file, count, style) {
    if (style === 'slide-000' && count !== 1) throw Error('空白单页风格只支持 1 页');
    const id = randomUUID();
    plans.set(id, { file, count, style });
    return { planId: id, count, ...(style ? {designMode:'template',style} : {designMode:'content'}), confirmationRequired: true };
  }
  async function prepare(args) {
    let file = await checked(args.path, { existing: !args.create, planOnly: !!args.create });
    const requested = file;
    let generation = {};
    if (args.create) {
      const choice = plans.get(args.planId);
      if (/\.pptx$/i.test(file) && (!args.confirmed || choice?.file !== file))
        throw Error('请先确认此文件的演示方案');
      file = await checked(requested, {existing:false});
      if (file !== requested) throw Error('工作区已变化，请重新确认文件位置。');
      const { bytes, ...settings } = await template(plugin, scratch, file, args, choice);
      await publish(file, bytes);
      generation = settings;
      if (choice) plans.delete(args.planId);
    }
    return open(file, true, false, generation, undefined, !!args.create);
  }
  async function attach({ name, blob, writable, resourceUri }) {
    if (!office.test(name) || name !== path.basename(name) || /[\\/\x00-\x1f]/.test(name))
      throw Error('文件名无效');
    if (blob.length > Math.ceil(MAX / 3) * 4) throw Error('文件超过 64 MiB');
    const bytes = Buffer.from(blob, 'base64');
    if (!bytes.subarray(0, 4).equals(Buffer.from([80, 75, 3, 4]))) throw Error('文件格式无效');
    const dir = await mkdtemp(path.join(scratch, 'host-'));
    const file = path.join(dir, name);
    await writeFile(file, bytes, { flag: 'wx', mode: 0o600 });
    return open(file, writable, true, {},resourceUri);
  }
  async function open(file, writable, hostFile, generation, resourceUri, created=false) {
    const key = cap(),
      dir = await mkdtemp(path.join(scratch, 'view-'));
    const kit = new KitProcess({
      binary: path.join(JSON.parse(await readFile(path.join(homedir(),'.officesdk/codex/settings.json'),'utf8')).kit,process.platform === 'win32' ? 'offline-kit-runtime.exe' : 'offline-kit-runtime'),
      work: path.join(dir, 'work'),
    });
    const peer = { id: randomUUID(), principal: 'owner', signal: new AbortController().signal };
    const docs = new KitDocuments({
      kit,
      exportRoot: path.join(dir, 'exports'),
      authorize: async (_p, _scope, _signal, req) => {
        if (req.path !== file || (await realpath(file)) !== file || !(await lstat(file)).isFile())
          throw Error('原文件位置已改变');
        if (!hostFile) await checked(file);
      },
      stat: async () => {
        const s = await stat(file);
        return { absolutePath: file, version: [s.dev, s.ino, s.size, s.mtimeMs, s.ctimeMs].join(':') };
      },
      writeAccess: async () => (writable ? 'allowed' : 'denied'),
    });
    try {
      const view = await docs.open({ workspaceRoot: path.dirname(file), sessionId: peer.id }, file, peer, {
        mode: writable ? 'edit' : 'view',
      });
      const id = view.id,
        name = path.basename(file);
      const session = {
        key,
        zoomIdentity:hostFile?resourceUri:file,
        id,
        file,
        name,
        writable,
        hostFile,
        docs,
        peer,
        generation,
        dir,
        suite: view.suite,
        ready: false, created, saved: false,
      };
      sessions.set(id, session);
      live.bind(id, id);
      return {
        viewId: id,
        name,
        suite: view.suite,
        writable,
        hostFile,
        capability: key,
        ...(!hostFile && { path: file }),
      };
    } catch (error) {
      await docs.dispose();
      throw error;
    }
  }
  function get(id) {
    const s = sessions.get(id);
    if (!s) throw Error('编辑器已关闭，请重新打开文件');
    return s;
  }
  async function close(id, shutdown = false) {
    const s = sessions.get(id);
    if (!s) return;
    await s.docs.whenIdle(id);
    const dirty = s.docs.views.get(id)?.unsaved || s.awaitingHost;
    if (dirty && !shutdown) throw Error('当前修改尚未写回原件，请先保存');
    if (dirty) {
      const recovered = await s.docs.export(id, s.peer, { target: 'download' });
      const dest = path.join(s.dir, '未保存-' + s.name);
      await copyFile(recovered.file, dest);
      s.recovery = dest;
      console.error('OfficeSDK recovery file:', dest);
    }
    sessions.delete(id);
    live.closed(id);
    await s.docs.close(id, s.peer, { autosave: false }).finally(() => s.docs.dispose());
    return s.recovery;
  }
  return {
    async operation(id, key, action, args, signal) {
      const s = get(id);
      if (s.key !== key) throw Error('视图授权不匹配');
      if (action === 'next') return live.next(id, signal);
      if (action === 'reply') return live.reply(id, args);
      const value = await viewOperation(s, action, args, { checked, publish, plugin });
      if (action === 'save' && value?.saved === s.file) s.saved = true;
      return value;
    },
    async deliveryPath(input) {
      const file = await checked(input);
      if ([...sessions.values()].some(s => s.file === file && s.created && (!s.saved || s.docs.views.get(s.id)?.unsaved)))
        throw Error('草稿尚未保存，请在原编辑器中完成写入并保存后再交付。');
      return file;
    },
    checked,
    plan,
    prepare,
    attach,
    get,
    close,
    async command(id, op, args, signal) {
      const s = get(id);
      if (['edit', 'rewrite'].includes(op) && !s.writable) throw Error('文件只读');
      if (op === 'edit') {
        const ops = [];
        for (const item of args.ops) {
          if (item.op === 'addImage' && item.imagePath) {
            const file = await checked(item.imagePath, { image: true }),
              meta = await stat(file);
            if (meta.size > 10 * 1024 * 1024) throw Error('单张图片上限为 10 MiB');
            const img = await readFile(file);
            const { imagePath, ...rest } = item;
            ops.push({
              ...rest,
              imageType: /\.png$/i.test(file) ? 'image/png' : 'image/jpeg',
              imageBase64: img.toString('base64'),
            });
          } else ops.push(item);
        }
        args = { ...args, ops };
      }
      return live.execute(id, op, args, signal);
    },
    async stop() {
      let keep = false;
      for (const id of [...sessions.keys()]) {
        try {
          if (await close(id, true)) keep = true;
        } catch (e) {
          keep = true;
          const s = sessions.get(id);
          console.error('OfficeSDK draft retained:', s?.dir, e.message);
          await s?.docs.kit.stop().catch(() => {});
        }
      }
      if (!keep) await rm(scratch, { recursive: true, force: true });
    },
  };
}
