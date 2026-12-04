// Adapt Kit 0.3.0-rc.1's native floating-picture change after the upload
// resolves. A later save still runs all original Kit permission and conflict checks.
const transientPattern = /^\w{2}-image-uploading:[\w-]{8,64}:\d{10,16}$/;
const pictureAttribute = /(\$[\w-]*picture[\w-]*:\[\\")(\w{2}-image-uploading:[\w-]{8,64}:\d{10,16})(\\"(?=,))/i;
const unavailable = () => new Error('表格图片仍在写入。请等待图片就绪后再保存。');
const ambiguous = () => new Error('无法区分同时插入的图片。工作簿尚未保存。');

export function attachFloatingPictureBridge(docs) {
  const original = Object.fromEntries(['change','readMedia','writeMedia','save','export'].map(name => [name, docs[name].bind(docs)]));
  const known = new Map();
  let pending;
  let unmatched;
  let blocked = false;
  function newPicture(ref) {
    if (known.has(ref)) return known.get(ref);
    if (pending && pending.temp !== ref) {
      blocked = true;
      throw ambiguous();
    }
    let resolve;
    const ready = new Promise(done => { resolve = done; });
    const item = {temp:ref, ready, resolve, reference:null, committed:false};
    known.set(ref,item);
    pending = item;
    if (unmatched) {
      item.reference = unmatched;
      unmatched = null;
      resolve(item.reference);
    }
    return item;
  }
  async function resolved(item) {
    if (blocked) throw ambiguous();
    if (item.reference) return item.reference;
    let timer;
    try {
      const ref = await Promise.race([item.ready, new Promise(resolve => {
        timer = setTimeout(() => resolve(null), 15000);
      })]);
      if (!ref || blocked) throw unavailable();
      return ref;
    } finally {clearTimeout(timer);}
  }
  docs.writeMedia = async (...args) => {
    const answer = await original.writeMedia(...args);
    const ref = answer?.reference;
    if (typeof ref !== 'string' || !/\/media\//.test(ref)) return answer;
    if (pending && !pending.reference) {
      pending.reference = ref;
      pending.resolve(ref);
    } else if (!pending && !unmatched) {
      unmatched = ref;
    } else {
      blocked = true;
      throw ambiguous();
    }
    return answer;
  };
  docs.change = async (view, owner, change) => {
    const match = typeof change?.body === 'string' && pictureAttribute.exec(change.body);
    if (!match) {
      const result = await original.change(view,owner,change);
      if (unmatched && typeof change?.body === 'string' && change.body.includes(unmatched)) unmatched = null;
      return result;
    }
    const item = newPicture(match[2]);
    const ref = await resolved(item);
    const body = change.body.replace(pictureAttribute, (_all, start, _temp, end) => start+ref+end);
    const result = await original.change(view,owner,{...change,body});
    item.committed = true;
    if (pending === item) pending = null;
    return result;
  };
  docs.readMedia = async (view,owner,options) => {
    const ref = options?.reference || '';
    const leaf = ref.slice(ref.lastIndexOf('/') + 1);
    let token;
    try { token = decodeURIComponent(leaf); } catch { token = ''; }
    if (transientPattern.test(token)) {
      const item = newPicture(token);
      return original.readMedia(view,owner,{...options,reference:await resolved(item)});
    }
    return original.readMedia(view,owner,options);
  };
  for (const method of ['save','export']) {
    docs[method] = async (...args) => {
      if (blocked) throw ambiguous();
      if (pending) throw unavailable();
      return original[method](...args);
    };
  }
}
