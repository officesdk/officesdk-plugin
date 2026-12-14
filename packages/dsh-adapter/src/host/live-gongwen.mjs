import { DOCX_LIMITS } from '../../../core/src/agent/docx.mjs';
import { SuiteError } from '../../../core/src/errors.mjs';
import { officialDocument } from './official-document.mjs';

// The same printable-width blank as the other live Word templates. Unlike
// whitespace it survives opening in Kit and keeps the run's font and colour.
const BLANK = '\u2800';
const changed = () => new SuiteError('source-changed', '公文底稿或段落已经变化。已保留当前内容，请重新读取原件，不要重复创建。');
const stopped = () => new SuiteError('cancelled', '已停止生成公文。已写入的内容保留在编辑器中，请勿自动续写或重建。');

// Only handle single text runs emitted by our own renderer, after all its layout
// and validation decisions. Leave rules, fields, tabs and mixed runs intact.
export function prepareLiveGongwen(input) {
  const lines = [];
  const data = officialDocument(input, xml => xml.replace(/<w:p>[^]*?<\/w:p>/g, paragraph => {
    if (/<w:(?:framePr|br|tab|pict|drawing|fldChar)\b/.test(paragraph)) return paragraph;
    const runs = [...paragraph.matchAll(/<w:t xml:space="preserve">([^<]*)<\/w:t>/g)];
    if (runs.length !== 1) return paragraph;
    const [run, encoded] = runs[0];
    const text = encoded.replaceAll('&quot;', '"').replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&amp;', '&');
    if (!text.trim() || text.length > DOCX_LIMITS.maxParagraphText || /[\r\n\u2028\u2029]/.test(text)) return paragraph;
    lines.push(text);
    return paragraph.replace(run, '<w:t xml:space="preserve">' + BLANK + '</w:t>');
  }));
  if (!lines.length) return { data };

  async function write(service, { sessionId, path, scope, generation, creationArea, approve, signal }) {
    const check = async () => {
      signal?.throwIfAborted();
      if (!generation || generation !== await service.generationOf(sessionId, scope, path)) throw changed();
      if (generation.stopped) throw stopped();
    };
    await check();
    const first = await service.agents.request(sessionId, { kind: 'read', path, creationArea }, signal);
    const slots = first.document?.paragraphs?.filter(p => p.text === BLANK);
    let token = first.document?.readToken;
    if (!token || slots?.length !== lines.length || first.unsaved) throw changed();
    // Use the normal Writer queue so Stop, concurrent edits and save permissions
    // have the same semantics as for an ordinary Word draft.
    for (let i = 0; i < lines.length;) {
      await check();
      const ops = [];
      let chars = 0;
      while (i < lines.length && ops.length < 8 && chars + lines[i].length <= DOCX_LIMITS.maxText) {
        ops.push({ op: 'setText', paragraph: slots[i].index, text: lines[i] });
        chars += lines[i++].length;
      }
      const result = await service.aiEdit(sessionId, {
        path, ops, readToken: token, summary: '公文排版与正文写入',
      }, signal);
      if (result.declined || generation.stopped) throw stopped();
      if (result.applied !== ops.length || !result.readToken) throw changed();
      token = result.readToken;
    }
    await check();
    const after = await service.aiRead(sessionId, path, signal);
    if (after.document?.readToken !== token) throw changed();
    await check();
    const saved = await service.aiSave(sessionId, path, { approve, signal });
    if (!saved.saved && !saved.unchanged) throw new SuiteError('write-unverified', '公文尚未保存，请核对当前原件。');
    const read = await service.aiRead(sessionId, path, signal);
    if (read.unsaved || read.document?.readToken !== token) throw changed();
    return read;
  }
  return { data, write };
}
