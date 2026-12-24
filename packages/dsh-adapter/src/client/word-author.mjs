// Read only the profile already loaded by the DSH settings UI. Never request
// account details, and never copy the contact, credential, or avatar URL to Kit.
function anonymousSeed(win) {
  const key = 'officesdk.wordAuthor.seed.v1';
  try {
    const saved = win.localStorage.getItem(key);
    if (/^[0-9a-f]{8}$/.test(saved)) return parseInt(saved,16);
  } catch {}
  const seed = win.crypto.getRandomValues(new Uint32Array(1))[0];
  try { win.localStorage.setItem(key,seed.toString(16).padStart(8,'0')); } catch {}
  return seed;
}

function current(ctx) {
  try {
    const state = ctx.get?.('accountUi')?.getSnapshot?.();
    if (state?.failed || state?.view?.status !== 'credential-stored' ||
        state.details?.profile?.status !== 'ready') return {};
    const profile = state.details.profile.value;
    return { name: typeof profile.name==='string' ? profile.name.trim() : '',
      photo:state.avatar?.status==='ready' && state.avatar.url===profile.avatarUrl ? state.avatar.url : undefined };
  } catch { return {}; }
}

async function picture(doc, url) {
  if (!url || !/^(https:\/\/|data:image\/(?:png|jpeg|webp);base64,|blob:)/i.test(url)) return;
  const img = doc.createElement('img');
  img.crossOrigin = 'anonymous';
  img.referrerPolicy = 'no-referrer';
  img.src = url;
  let timer;
  try {
    await Promise.race([img.decode(),new Promise(resolve=>{timer=setTimeout(resolve,450);})]);
    const side = Math.min(img.naturalWidth,img.naturalHeight);
    if (!side) return;
    const canvas = doc.createElement('canvas');
    canvas.width = canvas.height = 64;
    canvas.getContext('2d').drawImage(img,(img.naturalWidth-side)/2,(img.naturalHeight-side)/2,side,side,0,0,64,64);
    return canvas.toDataURL('image/png');
  } catch { /* A picture the browser cannot safely read gets a local avatar. */ }
  finally { clearTimeout(timer); img.removeAttribute('src'); }
}

export function wordAuthorReader(ctx,doc) {
  let seed;
  return async () => {
    seed ??= anonymousSeed(doc.defaultView);
    const temporary = ['云雀','小鹿','松鼠','海豚','白鹭','青竹','海棠','青松'][seed%8] + (1000 + (seed>>>4)%9000);
    const info = current(ctx);
    const avatar = await picture(doc,info.photo);
    const latest = current(ctx);
    return { name:latest.name || temporary, color:(seed>>>8)%6,
      ...(avatar && latest.photo===info.photo && latest.name===info.name && {avatar}) };
  };
}
