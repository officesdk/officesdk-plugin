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

function decodedBytes(base64) {
  return typeof Uint8Array.fromBase64 === 'function'
    ? Uint8Array.fromBase64(base64) : Uint8Array.from(atob(base64), c => c.charCodeAt(0));
}

// rc.33 registers JS API pictures through the same attachment store as toolbar inserts.
// When the Word request needs a smaller layout image, keep the original bytes in the DOCX.
export function createWriterImages(store, delivered) {
  const originals = new Map();
  function withOriginals(json) {
    if (!originals.size || !json.includes('"imageSrc"')) return json;
    return JSON.stringify(JSON.parse(json), (key, value) => key === 'imageSrc' ? originals.get(value) ?? value : value);
  }
  let inserting = false;
  let scaled;
  return {
    snapshot: withOriginals,
    change: change => change.format === 'mow-v1' ? {...change, body: withOriginals(change.body)} : change,
    attachmentStore: {
      cancel: ref => store.cancel(ref),
      async store(request) {
        const pending = scaled;
        if (pending && request.bucket === 'images' && request.file.size === pending.preview.length) {
          const bytes = new Uint8Array(await request.file.arrayBuffer());
          if (bytes.every((byte, index) => byte === pending.preview[index])) {
            pending.signal?.throwIfAborted();
            // Writer reads its registered preview back and checks the bytes. Keep that
            // reference valid for rendering and translate only the persisted model.
            const preview = await store.store(request);
            pending.previewRef = preview.resourceRef;
            const original = await store.store({ ...request, file: pending.original, mime: pending.original.type, name: pending.name });
            pending.originalRef = original.resourceRef;
            originals.set(preview.resourceRef, original.resourceRef);
            return preview;
          }
        }
        return store.store(request);
      },
    },
    async insert(step, signal, write) {
      if (inserting) throw new Error('Another picture is being inserted.');
      inserting = true;
      try {
        const original = new Blob([decodedBytes(step.imageBase64)], {type: step.imageType});
        const display = await layoutImage(original, step.imageBase64);
        signal?.throwIfAborted();
        if (display !== step.imageBase64) {
          const name = step.imageType === 'image/jpeg' ? 'picture.jpeg' : 'picture.png';
          scaled = {original, name, signal, preview: decodedBytes(display)};
        }
        await write(display);
        await delivered();
      } finally {
        const held = [scaled?.previewRef, scaled?.originalRef].filter(Boolean);
        try {
          await Promise.all(held.map(ref => store.cancel(ref)));
        } finally {
          scaled = undefined;
          inserting = false;
        }
      }
    },
  };
}
