import { generateGongwen } from './gbt9704.mjs';
import { SuiteError } from '../../../core/src/errors.mjs';

const text = description => ({ type: 'string', description });
const choices = (description, values) => ({ ...text(description), enum: values });
const list = description => ({ type: 'array', items: { type: 'string' }, description });

// The renderer only receives whitelisted data. It cannot open arbitrary paths.
const fields = {
  markdown: { ...text('Complete body in Markdown. Separate paragraphs with blank lines. Omit fields already passed separately.'), required: true },
  format: choices('Default ordinary. Use a special layout only if requested.', ['ordinary', 'formal', 'letter', 'command', 'minutes', 'horizontal-table']),
  letterhead: choices('Formal only. Default preprinted, digital draws the red header and requires org.', ['preprinted', 'digital']),
  title: text('Main title, not repeated in body.'), subtitle: text('Subtitle'), org: text('Exact issuing agency mark supplied by user'),
  to: text('Main addressee'), docNo: text('Document number, e.g. 示办〔2026〕7号'), sender: text('Signing organization'),
  date: text('Date in YYYY年M月D日'), signer: text('Signatory'), signerTitle: text('Signatory title'),
  upward: { type: 'boolean', description: 'Formal submission to a superior' },
  jointOrg: list('Additional joint issuing organizations in order'),
  copyNo: text('1 to 6 digits'), urgent: text('Urgency label'), secret: text('Classification marking only when explicitly provided'),
  letterheadReserveMm: { type: 'number', description: 'Preprinted paper mark position, 37–130 mm' },
  pageNumber: choices('Ordinary page numbering', ['center', 'standard', 'none']),
  attachmentNote: text('Attachment titles in order separated by ；'), attachments: list('Inline Markdown documents each beginning with # title. No file paths.'),
  attachmentDetached: { type: 'boolean', description: 'Use separate binding labels for attachments' },
  note: text('End note'), cc: text('Copy recipients'), printOrg: text('Printing unit'), printDate: text('Printing date YYYY年M月D日'),
  sealMode: choices('Leave room only, never generate a stamp.', ['seal', 'signed', 'unsigned']),
  attendees: text('Minutes attendees'), observers: text('Minutes observers'), absent: text('Minutes absences'),
};
export const officialDocumentSchema = {
  type: 'object', additionalProperties: false, properties: fields,
  description: 'Only for a new Chinese official document with template gongwen. Supply complete content. The editor fills the formatted original. Do not insert the contents again.',
};

export function officialDocument(input, prepare) {
  const invalid = message => { throw new SuiteError('invalid-edit', message); };
  if (!input || Array.isArray(input) || typeof input !== 'object' || !Object.hasOwn(input, 'markdown')) invalid('请提供公文正文 markdown。');
  const args = Object.create(null);
  let size = 0;
  for (const [key, value] of Object.entries(input)) {
    if (!Object.hasOwn(fields, key)) invalid('只允许公文排版字段，附件请传正文。');
    const field = fields[key];
    const values = field.type === 'array' ? value : [value];
    if (!Array.isArray(values) || values.length > 50) invalid('公文列表格式或长度有误。');
    for (const item of values) {
      if (typeof item !== (field.items?.type ?? field.type) || (field.enum && !field.enum.includes(item))) invalid('公文字段无效 ' + key);
      if (typeof item === 'string') {
        size += item.length;
        if (!item.trim() || size > 200000 || /[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(item)) invalid('公文内容为空、过长或含无效字符。');
      }
    }
    const name = key.replace(/[A-Z]/g, c => '-' + c.toLowerCase());
    args[name] = typeof value === 'string' ? value.trim() : value;
  }
  const format = args.format ?? 'ordinary';
  if (format !== 'formal' && (args.letterhead || args.upward || args['joint-org'])) invalid('版头、联合发文和上行文仅用于 formal。');
  if (args['joint-org'] && args.letterhead !== 'digital') invalid('联合机关标志需要完整电子红头。');
  if (args['letterhead-reserve-mm'] !== undefined && (format !== 'formal' || args.letterhead === 'digital')) invalid('预留距离仅用于预印套打。');
  if (args['page-number'] && format !== 'ordinary') invalid('自定义页码仅用于普通公文。');
  if (format === 'ordinary' && (args.org || args['doc-no'] || args.secret || args.urgent || args['copy-no'])) invalid('普通稿不绘制版头，请明确是否正式发文。');
  if (args.upward && (!args.signer || !args['doc-no'])) invalid('上行文需提供文号和签发人。');
  if (/^---\r?\n/.test(args.markdown)) invalid('请只传正文，不带文件元数据。');
  try { return generateGongwen(args, prepare); }
  catch (error) { invalid(error.message); }
}
