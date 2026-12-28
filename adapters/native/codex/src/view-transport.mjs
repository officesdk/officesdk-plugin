import {fileZoomPreference} from '../../../../packages/workspace/stored-zoom.mjs';
import {homedir} from 'node:os';
import {portableUpdate} from '../../../shared/registry-update.mjs';
import {workbookFontPoints} from '../../../../packages/workspace/workbook-font.mjs';
import {createBlankOfficeFile,chooseCopyTarget,revealOriginal,copyFeedbackEmail} from '../../../../packages/workspace/native-file-actions.mjs';
import { readFile, rm } from 'node:fs/promises';
import path from 'node:path';

const LIMIT = 64 * 1024 * 1024;
async function binary(result) {
  const parts = [];
  let length = 0;
  for await (const chunk of result.body) {
    length += chunk.length;
    if (length > LIMIT) throw Error('资源超过 64 MiB');
    parts.push(chunk);
  }
  return { blob: Buffer.concat(parts).toString('base64'), mime: result.contentType };
}

// The app receives a capability for one view. Kit resolves document references and fonts.
export async function viewOperation(s, action, data, { checked, publish, plugin }) {
  const { id, peer, docs } = s;
  const view = docs.view(id, peer);
  switch (action) {
    case 'updateStatus': return portableUpdate('codex',plugin);
    case 'installUpdate':
      if(typeof data.version!=='string')throw Error('缺少确认的版本');
      return portableUpdate('codex',plugin,data.version);
    case 'zoom':fileZoomPreference(path.join(homedir(),'.codex','officesdk'),s.zoomIdentity,data.value);return {};
    case 'normalFont':return workbookFontPoints(s.file);
    case 'state':
      return {
        id,
        suite: s.suite,
        name: s.name,
        generation: s.generation,
        previousZoom:Object.keys(s.generation).length?undefined:fileZoomPreference(path.join(homedir(),'.codex','officesdk'),s.zoomIdentity),
        hostFile: s.hostFile,
        writable: s.writable,
      };
    case 'meta':
      return {
        v: 1,
        id,
        suite: s.suite,
        name: s.name,
        mode: view.writer ? 'edit' : 'view',
        diskChanged: view.diskChanged,
        user: { uid: 'local:codex', name: '我' },
      };
    case 'content': {
      const content = await docs.content(id, peer);
      return { text: String(content.content), revision: content.nextChangeSetRevision };
    }
    case 'change':
      if (!s.writable) throw Error('文件只读');
      return docs.change(id, peer, {
        seq: data.seq,
        format: data.format,
        body: data.body,
        inert: data.inert === true,
      });
    case 'abandon':
      return docs.abandon(id, peer);
    case 'fontCatalog':
      return docs.fontCatalog();
    case 'font':
      return binary(await docs.readFont(data.resourceId));
    case 'media':
      return binary(
        await docs.readMedia(id, peer, { reference: data.reference, purpose: data.purpose || 'display' }),
      );
    case 'addMedia':
      if (!s.writable || typeof data.blob !== 'string' || data.blob.length > Math.ceil(LIMIT / 3) * 4)
        throw Error('无法写入附件');
      return docs.writeMedia(id, peer, {
        bytes: Buffer.from(data.blob, 'base64'),
        extension: data.extension,
        kind: data.kind,
      });
    case 'removeMedia':
      if (!s.writable) throw Error('文件只读');
      return docs.cancelMedia(id, peer, data.reference);
    case 'save':
      if (!s.writable) throw Error('文件只读');
      if (!s.hostFile) await checked(s.file);
      let expectedSequence;
      if (s.workspace || data.permit) {
        const grant=s.workspaceSave;
        if (!grant || grant.permit!==data.permit) throw Error('WORKSPACE_PLAN_REQUIRED');
        delete s.workspaceSave;
        expectedSequence=grant.sequence;
        await grant.check();
        await docs.checkDisk(id,peer);
        if (view.nextSeq!==grant.sequence || view.accepted!==grant.accepted) throw Error('LIVE_VERSION_CHANGED');
      } else {
        if ((s.workspaceDraft || s.workspaceSourceDraft) && data.automatic) throw Error('REVIEW_UNSAVED_WORKSPACE_DRAFT');
        await docs.checkDisk(id, peer);
      }
      await docs.save(id, peer, {expectedSequence});
      if (!s.hostFile) return { saved: s.file };
      s.awaitingHost = true;
      return { blob: (await readFile(s.file)).toString('base64') };
    case 'saved':
      if (!s.hostFile || !s.awaitingHost) throw Error('没有待确认的文件保存');
      s.awaitingHost = false;
      return { ok: true };
    case 'new':
      return createBlankOfficeFile(data.format,{
        folder:s.hostFile?undefined:path.dirname(await checked(s.file)),
        templateDir:path.join(plugin,'templates'), wordTemplate:path.join(plugin,'styles/shimo-docx/templates/blank.docx'),
        publish:s.hostFile?undefined:async(target,bytes)=>publish(await checked(target,{existing:false}),bytes)
      });
    case 'reveal':
      return revealOriginal(s.hostFile?s.file:await checked(s.file),{opaque:s.hostFile,name:s.name});
    case 'copyFeedbackEmail':
      return copyFeedbackEmail();
    case 'copy': {
      if(!s.hostFile && (typeof data.name!=='string'||path.basename(data.name)!==data.name))throw Error('请输入副本文件名');
      const target = s.hostFile ? await chooseCopyTarget(s.name) : await checked(path.join(path.dirname(s.file),data.name), { existing:false });
      if(!target)return {cancelled:true};
      if (path.extname(target).toLowerCase() !== path.extname(s.file).toLowerCase())
        throw Error('请保留原文件格式');
      const exported = await docs.export(id, peer, { target: 'download' });
      try {
        await publish(target, await readFile(exported.file));
      } finally {
        await rm(exported.file, { force: true });
      }
      return { saved: target };
    }
    default:
      throw Error('未知视图操作');
  }
}
