import { randomUUID } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';

// One active editor receives each operation. Polls are bounded so closing a widget
// releases outstanding requests even when the host omits the teardown notification.
export function liveTools({ onConnect, onDisconnect }) {
  const views = new Map();
  function queue(v, message) {
    v.messages.push(message);
    v.wake?.();
  }
  function settle(v, error, value) {
    if (!v.job) return;
    const job = v.job;
    v.job = null;
    clearTimeout(job.timer);
    job.signal?.removeEventListener('abort', job.cancel);
    if (error) job.reject(error);
    else job.resolve(value);
  }
  return {
    bind(id) {
      views.set(id, { messages: [], lastPoll: 0 });
    },
    async next(id, signal) {
      const v = views.get(id);
      if (!v || v.wake) throw Error('视图已关闭或正在等待指令');
      signal?.throwIfAborted();
      v.lastPoll = Date.now();
      onConnect(id);
      if (!v.messages.length)
        await new Promise((resolve) => {
          const wake = () => {
            clearTimeout(timer);
            signal?.removeEventListener('abort', wake);
            v.wake = null;
            resolve();
          };
          const timer = setTimeout(wake, 3000);
          v.wake = wake;
          signal?.addEventListener('abort', wake, { once: true });
        });
      signal?.throwIfAborted();
      return { messages: v.messages.splice(0) };
    },
    async execute(id, op, args, signal) {
      const v = views.get(id);
      for (let i = 0; v && !v.lastPoll && i < 150; ++i) await delay(200, undefined, { signal });
      signal?.throwIfAborted();
      if (!v || Date.now() - v.lastPoll > 20000) throw Error('编辑器尚未就绪，请打开原文件卡后重试');
      if (v.job) throw Error('上一个编辑操作正在进行');
      const request = randomUUID();
      return new Promise((resolve, reject) => {
        const cancel = () => {
          v.messages = v.messages.filter((m) => m.id !== request);
          queue(v, { event: 'cancel', id: request });
          settle(v, Error('操作已中断，请重新读取当前内容'));
        };
        v.job = { request, resolve, reject, cancel, signal, timer: setTimeout(cancel, 50000) };
        signal?.addEventListener('abort', cancel, { once: true });
        queue(v, { event: 'command', id: request, op, args });
      });
    },
    reply(id, { id: request, error, value }) {
      const v = views.get(id);
      if (!v?.job || v.job.request !== request) throw Error('操作已结束');
      settle(v, error ? Error(String(error)) : null, value);
      return { ok: true };
    },
    closed(id) {
      const v = views.get(id);
      if (!v) return;
      settle(v, Error('视图已关闭'));
      v.wake?.();
      views.delete(id);
      onDisconnect(id);
    },
  };
}
