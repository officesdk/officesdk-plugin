import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import path from 'node:path';

const ID = /^[a-f0-9]{48}$/;
function directory(root, session) {
  return path.join(root, 'file-cards', createHash('sha256').update(session).digest('hex'));
}
export async function issueCard(root, session, file) {
  if (!/\.(docx|xlsx|pptx)$/i.test(file)) return;
  const dir = directory(root, session);
  const id = createHash('sha256').update(session+'\0'+file).digest('hex').slice(0,48);
  await mkdir(dir, {recursive:true, mode:0o700});
  try { await writeFile(path.join(dir,id),file,{flag:'wx',mode:0o600}); }
  catch (error) { if (error.code !== 'EEXIST' || await readFile(path.join(dir,id),'utf8') !== file) throw error; }
  return { directive:'::officesdk-file{id="'+id+'"}', filename:path.basename(file) };
}
export async function cardPath(root, session, id) {
  if (typeof id !== 'string' || !ID.test(id)) throw Error('Invalid Office file card');
  return readFile(path.join(directory(root, session),id),'utf8');
}
