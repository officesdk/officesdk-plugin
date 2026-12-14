import { AsyncLocalStorage } from 'node:async_hooks';
import { spawn } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { once } from 'node:events';
import { lstat, readFile, rename, unlink, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const creation = new AsyncLocalStorage();
const renderer = fileURLToPath(new URL('./initial-word.py', import.meta.url));
const digest = (data) => createHash('sha256').update(data).digest('hex');

const instance = randomUUID();

async function writePrivate(file, value) {
  const staging = file + '.' + randomUUID();
  await writeFile(staging, JSON.stringify(value), { mode: 0o600, flag: 'wx' });
  try { await rename(staging, file); }
  finally { await unlink(staging).catch((error) => { if (error.code !== 'ENOENT') throw error; }); }
}

async function readPrivate(file) {
  try { return JSON.parse(await readFile(file, 'utf8')); }
  catch (error) { if (error.code === 'ENOENT') return null; throw error; }
}

export function wordDelivery(directory, session) {
  const key = createHash('sha256').update(String(session)).digest('hex');
  const file = path.join(directory, '.word-created-' + key);
  return {
    async remember(target) {
      await writePrivate(file, { target, id: randomUUID(), instance, created: Date.now() });
    },
    async pending(seen) {
      const item = await readPrivate(file);
      if (!item) return {};
      if (typeof seen === 'string' && seen === item.id) {
        await writePrivate(file + '.seen', seen);
        return {};
      }
      if (await readPrivate(file + '.seen') === item.id) return {};
      // The live SDK owns delivery until its open-window request expires.
      if (item.instance === instance && Date.now() - item.created < 65000) return {};
      return { id: item.id, path: item.target };
    },
  };
}

export async function initializeWordBytes(target, bytes) {
  const job = creation.getStore();
  if (!job || target !== job.target) return bytes;
  if (!job.content) {
    job.hash = digest(bytes);
    return bytes;
  }
  const input = Buffer.from(job.content);
  const length = Buffer.alloc(4);
  length.writeUInt32BE(input.byteLength);
  const child = spawn(process.platform==='win32' ? (process.env.OFFICESDK_PYTHON || 'python.exe') : '/usr/bin/python3', [renderer], { stdio: ['pipe', 'pipe', 'ignore'] });
  const chunks = [];
  child.stdout.on('data', (part) => chunks.push(part));
  child.stdin.on('error', () => {});
  const completed = once(child, 'close');
  child.stdin.end(Buffer.concat([length, input, Buffer.from(bytes)]));
  const [status] = await completed;
  if (status !== 0) throw new Error('Word could not verify the initial paragraphs in the selected template.');
  const result = Buffer.concat(chunks);
  job.hash = digest(result);
  return result;
}

export async function verifyCreatedWord(target) {
  const job = creation.getStore();
  if (!job || target !== job.target) return;
  if (!job.hash || digest(await readFile(target)) !== job.hash) {
    throw new Error('The new Word original changed before it could be verified.');
  }
  job.committed = true;
  try { await job.delivery.remember(target); }
  catch { job.handoffAvailable = false; } // The verified original already exists.
  job.announce();
  return job.content !== undefined;
}

async function verifySavedParagraphs(target, content) {
  const child = spawn(process.platform==='win32' ? (process.env.OFFICESDK_PYTHON || 'python.exe') : '/usr/bin/python3', [renderer,'--verify',target], {stdio:['pipe','ignore','ignore']});
  const completed = once(child,'close');
  child.stdin.on('error',()=>{});
  child.stdin.end(content);
  const [status] = await completed;
  if (status !== 0) throw new Error('The saved Word original does not contain the requested paragraphs.');
}

function editorDeliveryError(message) {
  return typeof message === 'string' && /could not/i.test(message)
    && /open/i.test(message) && /editor|window/i.test(message);
}

export async function createWordWithReceipt(args, execute, delivery, liveEditor) {
  const target = args.path;
  if (typeof target !== 'string' || path.extname(target).toLowerCase() !== '.docx') return execute(args);
  let content;
  if (Object.hasOwn(args, 'content')) {
    if (typeof args.content !== 'string' || (args.content !== '' && !args.content.trim()) || Buffer.byteLength(args.content) > 1048576) {
      throw new Error('Supply the initial Word text (up to 1 MiB), or an empty string for a blank document.');
    }
    if (Buffer.from(args.content).toString('utf8') !== args.content) throw new Error('The initial Word text contains invalid Unicode.');
    content = args.content.replace(/\r\n?/g, '\n');
    if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(content)) {
      throw new Error('The initial Word text contains an invalid XML character.');
    }
    try {
      await lstat(target);
      throw new Error('The destination already exists. Open it to edit or choose another name.');
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
  }
  const { content: ignored, blankDocument, ...nativeArgs } = args;
  // The official layout already contains the full text. Staged paragraph
  // insertion would either duplicate it or leave delivery pending.
  if (nativeArgs.gongwen !== undefined) {
    if (content || blankDocument) throw new Error('Supply the official text only in gongwen.markdown and pass an empty content string.');
    return execute(nativeArgs);
  }
  if (content === undefined) return execute(nativeArgs);
  const lines = content === '' ? [] : content.split('\n');
  const editorReady = liveEditor && lines.every(line => line.length <= 5000) && await liveEditor.ready();
  const explicitlyBlank = blankDocument === true || /^(?:(?:create (?:an? )?)?(?:blank|empty)(?: word)? (?:document|file)|(?:新建)?空白(?:\s*Word)?文档)[.!。]?$/i.test(String(args.intent || '').trim());
  if (!lines.length && !explicitlyBlank) {
    if (!editorReady) throw new Error('No live editor is ready for staged writing. Retry document_create at the same path with the requested title and complete body in content. Set blankDocument=true only when the user asks for an empty document.');
    // The visible editor owns the staged draft until its explicit save or table finish.
    const draft = await execute(nativeArgs);
    return {...draft, deliveryPending:true};
  }
  if (editorReady) {
    // Start with the real template. The same editor that displays the selection writes and saves it.
    const created = await execute(nativeArgs);
    if (!created?.created) throw new Error('The editor could not create the Word original.');
    const onlyBlank = created.document?.paragraphCount === 1 && created.document.paragraphs[0]?.text === '';
    let index = 0, token = created.document?.readToken;
    while (index < lines.length) {
      const operations = [];
      let characters = 0;
      while (index < lines.length && operations.length < 100 && characters + lines[index].length <= 20000) {
        const text = lines[index];
        operations.push(index === 0 && onlyBlank
          ? {op:'setText',paragraph:0,text} : {op:'insertParagraph',at:'end',text});
        characters += text.length;
        index++;
      }
      const edit = await liveEditor.edit({path:target,summary:nativeArgs.intent || 'Write document',readToken:token,operations});
      if (edit?.applied !== operations.length) throw new Error('Writing stopped before all requested paragraphs were applied. The draft is still in the editor.');
      token = edit.readToken;
    }
    const saved = await liveEditor.save({path:target});
    if (!saved?.saved && !saved?.unchanged) throw new Error('The Word original could not be saved.');
    await verifySavedParagraphs(target,content);
    return {...created,path:target,generating:false,onDiskVerified:true,initialContentVerified:lines.length > 0,
      paragraphsWritten:lines.length,editorStatus:'written-in-editor'};
  }
  let announce;
  const committed = new Promise((resolve) => { announce = resolve; });
  const job = { target, content, delivery, announce, committed: false, handoffAvailable: true };
  function receipt(editorStatus) {
    return { status: 'created', created: true, path: target, onDiskVerified: true,
      initialContentVerified: lines.length > 0, paragraphsWritten: lines.length,
      editorStatus: editorStatus === 'awaiting-editor' && !job.handoffAvailable ? 'open-original-manually' : editorStatus };
  }
  const nativeCompletion = creation.run(job, async () => {
    try {
      const result = await execute(nativeArgs);
      if (!job.committed) {
        if (content !== undefined) throw new Error('The requested Word content was not committed to a new original.');
        return result;
      }
      if (result?.error || result?.isError) {
        const message = result.error?.message ?? result.error ?? result.content?.[0]?.text;
        if (editorDeliveryError(message)) return receipt('awaiting-editor');
        return result;
      }
      if (content === undefined) return result;
      return { ...(result && typeof result === 'object' ? result : {}), ...receipt('native-open-request-completed') };
    } catch (error) {
      if (job.committed && editorDeliveryError(error?.message)) return receipt('awaiting-editor');
      throw error;
    }
  });
  let timer;
  const visibleOrPending = committed.then(() => new Promise((resolve) => {
    timer = setTimeout(() => resolve(receipt('awaiting-editor')), 1500);
  }));
  try { return await Promise.race([nativeCompletion, visibleOrPending]); }
  finally { clearTimeout(timer); }
}
