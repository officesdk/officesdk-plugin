// This Kit adapter exposes canvas ranges as CSS client rectangles. The pinned Sheet
// SDK's getBounding() mixes zoomed headers with unscaled column widths and row heights.
export function sheetClientRect(range, original, args) {
  const sheet = range.fs?._AGS;
  if (range.type !== 'cells' || !sheet?.getRangeRect || !sheet._getViewportRowLayout ||
      !sheet._getViewportColumnLayout || !sheet.FU || !sheet.GS) {
    return Reflect.apply(original, range, args);
  }
  const layout = sheet.FU();
  const canvas = sheet._getCanvas?.();
  const bounds = canvas?.getBoundingClientRect();
  const offset = bounds ?? sheet.GS();
  const left = bounds ? bounds.left : offset.left - window.scrollX;
  const top = bounds ? bounds.top : offset.top - window.scrollY;
  const scaleX = bounds && canvas.clientWidth ? bounds.width / canvas.clientWidth : 1;
  const scaleY = bounds && canvas.clientHeight ? bounds.height / canvas.clientHeight : 1;
  let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
  // The native painter has separate leading, scrolling, and trailing frozen panes.
  for (let r = 0; r < 3; r++) {
    const rows = sheet._getViewportRowLayout(r)?.data;
    if (!rows?.length) continue;
    const row = Math.max(range.row, rows[0].row);
    const endRow = Math.min(range.row + range.rowCount - 1, rows[rows.length - 1].row);
    if (row > endRow) continue;
    for (let c = 0; c < 3; c++) {
      const cols = sheet._getViewportColumnLayout(c)?.data;
      if (!cols?.length) continue;
      const col = Math.max(range.column, cols[0].col);
      const endCol = Math.min(range.column + range.columnCount - 1, cols[cols.length - 1].col);
      if (col > endCol) continue;
      const viewport = layout.Fi(r, c);
      const rect = sheet.getRangeRect(r, c, {row, col, rowCount:endRow-row+1, colCount:endCol-col+1});
      const x = Math.max(rect.x, viewport.x), y = Math.max(rect.y, viewport.y);
      const right = Math.min(rect.x + rect.width, viewport.x + viewport.width);
      const bottom = Math.min(rect.y + rect.height, viewport.y + viewport.height);
      if (right <= x || bottom <= y) continue;
      x0 = Math.min(x0,x); y0 = Math.min(y0,y);
      x1 = Math.max(x1,right); y1 = Math.max(y1,bottom);
    }
  }
  return x1 > x0 ? {left:left+x0*scaleX, top:top+y0*scaleY, width:(x1-x0)*scaleX, height:(y1-y0)*scaleY} : null;
}

export function installSheetRangeGeometry(source) {
  const call = 'R=Reflect.apply(v,s,E);';
  if (source.includes('function sheetClientRect(')) return source;
  if (source.split(call).length !== 2) throw Error('Unrecognized Kit Sheet method dispatch');
  return sheetClientRect.toString()+'\n'+source.replace(call,
    'R=d==="range"&&y==="getBounding"?sheetClientRect(s,v,E):Reflect.apply(v,s,E);');
}
