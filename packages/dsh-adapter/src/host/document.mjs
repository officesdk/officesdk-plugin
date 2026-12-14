import { officialDocument } from './official-document.mjs';
import { wordTemplate } from './template-match.mjs';
import { projectTemplate } from './project-template.mjs';
import { ordinaryLiveTemplate } from './ordinary-live-template.mjs';
import { readFileSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { lstat } from 'node:fs/promises';
import { join } from 'node:path';
import { parseRange } from '../../../core/src/agent/xlsx.mjs';
import { SuiteError } from '../../../core/src/index.mjs';

/**
 * Word documents the model writes live (spec 261105 §3.1). Templates are the bundled shimo-docx skill's
 * `templates/<name>.docx` (scripts/build_live_templates.py): page setup lives in the template because the Writer
 * JS API has none (office-kit K2). Reading, editing and saving use the Host's format-neutral aiRead / aiEdit / aiSave.
 */
export const DEFAULT_TEMPLATE = 'blank';
/** Workbooks start from shimo-xlsx's `templates/<name>.xlsx`. */
export const DEFAULT_SHEET_TEMPLATE = 'blank';
const TEMPLATE_NAME = /^[a-z0-9]+(?:-[a-z0-9]+)*$/;

export function templateNames(root, extension = '.docx') {
  try { return readdirSync(root, { withFileTypes: true }).filter(entry => entry.isFile() && entry.name.endsWith(extension) && TEMPLATE_NAME.test(entry.name.slice(0, -extension.length))).map(entry => entry.name.slice(0, -extension.length)).sort(); }
  catch { return []; }
}

export function loadTemplate(root, name = DEFAULT_TEMPLATE, extension = '.docx') {
  const available = templateNames(root, extension);
  if (typeof name !== 'string' || !available.includes(name)) throw new SuiteError('invalid-edit', `Unknown template ${JSON.stringify(name)}; available: ${available.join(', ') || 'none'}.`);
  try { return readFileSync(join(root, `${name}${extension}`)); }
  catch (error) { throw new SuiteError('invalid-edit', `Template ${name} cannot be read (${error?.name ?? 'error'}).`); }
}

/**
 * AI tool: a new .docx from a template, written where the Session may write (outside the workspace only with
 * `approve`), opened beside the conversation and read. Like presentation_create, the new file is the model's to
 * write: its edits apply without a card each time until the user presses Stop or the budget runs out.
 */
export function createDocument(service, sessionId, args, options) {
  return createFromTemplate(service, sessionId, args, options, { extension: '.docx', root: service.docTemplateRoot, tool: 'document_create', noun: 'document' });
}

/** AI tool: a new .xlsx from a shimo-xlsx template, generated live the same way (spreadsheet_create). */
export function createSpreadsheet(service, sessionId, args, options) {
  return createFromTemplate(service, sessionId, { ...args, template: args?.template ?? DEFAULT_SHEET_TEMPLATE }, options, { extension: '.xlsx', root: service.sheetTemplateRoot, tool: 'spreadsheet_create', noun: 'spreadsheet' });
}

async function createFromTemplate(service, sessionId, { path, template, intent, outputArea, projectMetadata, meetingDecisionCount, gongwen }, { approve, signal } = {}, { extension, root, tool, noun }) {
  const scope = await service.scopeOf(sessionId);
  if (typeof path !== 'string' || !path.toLowerCase().endsWith(extension)) throw new SuiteError('invalid-path', `${tool} makes ${extension} files; give a path ending in ${extension}.`);
  const isWord = extension === '.docx';
  if (gongwen !== undefined) {
    if (!isWord || (template != null && template !== 'gongwen')) throw new SuiteError('invalid-edit', '公文排版仅支持新建 gongwen 文档。');
    template = 'gongwen';
  }
  const creationArea = outputArea ?? (isWord ? 'page' : 'sheet');
  const cells = !isWord && parseRange(creationArea);
  const validArea = isWord ? ['page', 'opening'].includes(creationArea) : creationArea === 'sheet' ||
    (cells && cells.column + cells.columnCount <= 16384 && cells.row + cells.rowCount <= 1048576);
  if (!validArea) {
    throw new SuiteError('invalid-edit', isWord ? 'outputArea must be page or opening.' : 'outputArea must be an A1 range or sheet.');
  }
  // The universal package downloads the skill's templates on first use (spec 261110-universal-package §4.5).
  if (!isWord && template === DEFAULT_SHEET_TEMPLATE && (service.skills ? !service.skillIncluded('shimo-xlsx') : !templateNames(root, extension).includes(template))) {
    root = fileURLToPath(new URL('../../templates/', import.meta.url));
  } else if (service.skillRoot) {
    root = await service.skillRoot(isWord ? 'shimo-docx' : 'shimo-xlsx', sessionId, 'templates', { signal }) ?? root;
  }
  let fallback;
  if (isWord) {
    const available = templateNames(root, extension);
    template ??= wordTemplate(intent, path, available);
    // Older skills and conversations call ordinary A4 "basic". Honour an installed
    // version of that template; otherwise use the plain page shipped with the plugin.
    if (template === 'basic' && !available.includes('basic')) template = DEFAULT_TEMPLATE;
    if (template === DEFAULT_TEMPLATE && !available.includes(template)) {
      if (available.includes('basic')) template = 'basic';
      else root = fileURLToPath(new URL('../../skills/shimo-docx/templates/', import.meta.url));
    }
    if (template === 'redhead' && !available.includes(template) && available.includes('gongwen')) {
      fallback = { requested: template, used: 'gongwen', reason: 'This build of the plugin does not include the "redhead" template; the document was created from "gongwen" without a red letterhead. Tell the user.' };
      template = 'gongwen';
    }
  }
  if (projectMetadata !== undefined && (!isWord || template !== 'project-plan')) throw new SuiteError('invalid-edit', 'Project metadata is only available with project-plan.');
  if (meetingDecisionCount !== undefined && (!isWord || template !== 'meeting-minutes' || !Number.isInteger(meetingDecisionCount) || meetingDecisionCount<1 || meetingDecisionCount>12)) throw new SuiteError('invalid-edit','Meeting decision count must be 1–12 for meeting-minutes.');
  const ordinaryLive = isWord && ['weekly-report','product-requirements','meeting-minutes','formal-letter','project-proposal'].includes(template);
  // Only the DSH host provides this writer. Other adapters keep their original file contract.
  const live = gongwen !== undefined && service.prepareLiveGongwen?.(gongwen);
  const data = gongwen !== undefined ? (live?.data ?? officialDocument(gongwen))
    : isWord && template === 'project-plan' ? await projectTemplate({root, dataRoot:service.dataRoot, metadata:projectMetadata ?? {}, signal}) : ordinaryLive ? await ordinaryLiveTemplate({root,dataRoot:service.dataRoot,template,signal,...(template==='meeting-minutes' && {rows:meetingDecisionCount ?? 3}),...(template==='project-proposal' && {rows:5})}) : loadTemplate(root, template, extension);
  let created;
  try { created = await service.writer.create(scope, path, data, signal ?? AbortSignal.timeout(30_000)); }
  catch (error) {
    if (error?.code !== 'sandbox-denied' || !error.details?.outside) throw error;
    const outcome = await approve?.(`Create ${path} (outside the workspace) for a new ${noun}`);
    if (outcome !== 'allowed-once') throw new SuiteError('sandbox-denied', `The user did not allow creating ${path} outside the workspace (${outcome ?? 'no approval channel'}). Create it inside the workspace instead.`, { outside: true });
    created = await service.writer.create(scope, path, data, signal ?? AbortSignal.timeout(30_000), { approved: true });
  }
  const real = created.absolutePath;
  const identity = await lstat(real).catch(() => undefined);
  const windowed = Boolean(identity?.isFile() && await service.realPathOf(scope, real) === real);
  if (windowed) service.generations.set(`${sessionId}\0${real}`, { steps: 0, imageBytes: 0, reserved: { steps: 0, imageBytes: 0 }, stopped: false, dev: identity.dev, ino: identity.ino, template, ...(isWord && template === 'project-plan' && {milestoneCount: projectMetadata?.milestoneCount ?? 4}), ...(template==='meeting-minutes' && {decisionCount:meetingDecisionCount ?? 3}), ...(template==='project-proposal' && {proposalCount:5}) });
  // Some hosts commit the requested paragraphs with the original file, before opening the editor.
  if (isWord && (created.initialContentReady || gongwen !== undefined)) {
    let read;
    const key = `${sessionId}\0${real}`;
    const generation = service.generations.get(key);
    try {
      read = live?.write
        ? await live.write(service, { sessionId, path, scope, generation, creationArea, approve, signal })
        : await service.agents.request(sessionId, {kind:'read',path,creationArea,initialContentReady:true}, signal);
    } finally {
      if (service.generations.get(key) === generation) service.generations.delete(key);
    }
    const needsDocNo = gongwen?.letterhead === 'digital' && !gongwen.docNo;
    return {
      created:true, template,
      ...(gongwen !== undefined && {
        officialLayout: gongwen.format ?? 'ordinary', initialContentReady: true,
        fontCheck: 'Check title and body fonts on the viewing device.',
        ...(needsDocNo && { draft: true, missingFields: ['docNo'], draftNotice: '电子红头已预留发文字号位置。请告知用户这是待补文号的草稿，不要编造文号。' }),
      }),
      ...fallback && {templateFallback:fallback}, ...read, generating:false,
    };
  }
  const read = await service.agents.request(sessionId, { kind: 'read', path, creationArea, ...(isWord && template === 'project-plan' ? {initialBlank:'project'} : template==='meeting-minutes' ? {initialBlank:'meeting'} : template==='project-proposal' ? {initialBlank:'proposal'} : template==='formal-letter' ? {initialBlank:'letter'} : ordinaryLive ? {initialBlank:'template'} : {}) }, signal);
  return { created: true, template, ...fallback && { templateFallback: fallback }, ...read, generating: windowed };
}

/** What approval and error texts call a file the AI saves. */
export const nounOf = path => /\.docx$/i.test(path ?? '') ? 'document' : /\.xlsx$/i.test(path ?? '') ? 'spreadsheet' : 'presentation';
