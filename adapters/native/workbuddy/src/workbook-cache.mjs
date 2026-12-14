import { unlink } from 'node:fs/promises';
import { setTimeout as sleep } from 'node:timers/promises';

// The preview and exporter can lag the visible Sheet by one calculation cycle.
// Compare coordinates, never use the formatted text as a replacement cell value.
export function visibleFormulaCells(book, letters) {
  const checks = [];
  for (const {name, cells} of book.sheets ?? []) {
    if (!cells) continue;
    for (const [r, row] of cells.rows.entries()) {
      for (const [c, cell] of row.entries()) {
        if (!cell?.formula || !String(cell.text ?? '').trim()) continue;
        checks.push([name, letters(cells.range.column + c) + (cells.range.row + r + 1)]);
        if (checks.length >= 256) return checks;
      }
    }
  }
  return checks;
}

export async function verifyGeneratedSheet({inspect, flush, recalculate, snapshot, missing, letters, wait=sleep}) {
  for (const delay of [0, 120, 420]) {
    if (delay) {
      await recalculate();
      await wait(delay);
    }
    const book = await inspect();
    if (book.sheets.some(sheet => sheet.cells?.rows.some(row => row.some(cell => cell?.calculationPending)))) continue;
    const checks = visibleFormulaCells(book, letters);
    if (!checks.length) {
      // Older pages do not distinguish a deferred calculation from an intentionally
      // empty result. Ask once before accepting a workbook with only blank formulas.
      if (!delay && book.sheets.some(sheet => sheet.cells?.rows.some(row => row.some(cell => cell?.formula)))) continue;
      return;
    }
    await flush();
    const {file} = await snapshot();
    try {
      if (!await missing(file, checks)) return;
    } finally {
      await unlink(file);
    }
  }
  throw Error('表格公式的计算结果尚未写入文件。请保留当前编辑页并重试保存，无需重新填写。');
}
