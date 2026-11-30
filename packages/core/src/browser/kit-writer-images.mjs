// The Word JS API has a 4 MiB encoded request budget. Use a bounded layout copy
// for large photos; the DOCX media resource always receives the original file.
async function layoutImage(file, originalBase64) {
  const bitmap = await createImageBitmap(file);
  try {
    const scale = Math.min(1, 576 / bitmap.width, 420 / bitmap.height);
    if (scale === 1 && file.size <= 2 * 1024 * 1024) return originalBase64;
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    const context = canvas.getContext('2d');
    context.imageSmoothingQuality = 'high';
    context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL('image/png').split(',')[1];
  } finally {
    bitmap.close();
  }
}

/**
 * Writer's JS API allocates a per-document image URI for the live drawing. Kit allocates a
 * different URI when it accepts the bytes. Keep their association for this mount, including
 * subsequent edits and undo/redo. Only imageSrc fields cross this boundary in translated form.
 */
export function createWriterImages(store, delivered) {
  const aliases = new Map();
  let insertion;
  const resolve = uri => aliases.get(uri) ?? uri;
  function newPicture(block) {
    const uri = block?.type === 'image' && block.attrs?.imageSrc;
    // The pinned Writer JS API allocates image.png, image-2.png, … . Toolbar and
    // clipboard inserts use different names and keep their own attachment path.
    if (typeof uri === 'string' && /^modoc-asset:\/image\/image(?:-\d+)?\.png$/.test(uri) && !aliases.has(uri)) return uri;
    if (Array.isArray(block?.data)) {
      for (const child of block.data) {
        const found = newPicture(child);
        if (found) return found;
      }
    }
  }
  const translate = (json, capture = false) => {
    if ((!insertion && !aliases.size) || !json.includes('"imageSrc"')) return json;
    const model = JSON.parse(json);
    if (capture && insertion && !insertion.used) {
      for (const op of model.ops ?? []) {
        if (op.type !== 'insert_block') continue;
        const uri = newPicture(op.block);
        if (uri) {
          aliases.set(uri, insertion.ref);
          insertion.used = true;
          break;
        }
      }
    }
    return JSON.stringify(model, (key, value) => key === 'imageSrc' ? resolve(value) : value);
  };
  return {
    resolve,
    snapshot: json => translate(json),
    change: change => change.format === 'mow-v1' ? { ...change, body: translate(change.body, true) } : change,
    async insert(step, signal, write) {
      if (insertion) throw new Error('Another picture is being inserted.');
      const ext = step.imageType === 'image/jpeg' ? 'jpeg' : 'png';
      const bytes = typeof Uint8Array.fromBase64 === 'function' ? Uint8Array.fromBase64(step.imageBase64) : Uint8Array.from(atob(step.imageBase64), c => c.charCodeAt(0));
      const file = new Blob([bytes], { type: step.imageType });
      const display = await layoutImage(file, step.imageBase64);
      signal?.throwIfAborted();
      const { resourceRef } = await store.store({ bucket: 'images', name: 'picture.' + ext, mime: step.imageType, file, signal });
      const pending = { ref: resourceRef, used: false };
      try {
        signal?.throwIfAborted();
        insertion = pending;
        await write(display);
        if (!pending.used) throw new Error('Writer did not attach the registered picture to the document.');
        await delivered();
      } catch (error) {
        // Cancellation releases the save hold only. A change already accepted keeps its media.
        await store.cancel(resourceRef);
        throw error;
      } finally {
        insertion = undefined;
      }
    },
  };
}
