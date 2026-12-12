import type { EngineRect, EngineTextStyle } from '../types';

export interface CellCoord { row: number; col: number }
export interface SheetMerge { startRow: number; startCol: number; endRow: number; endCol: number }
export interface SheetGrid {
  colWidths: number[];
  rowHeights: number[];
  /** Frozen index headers, in CSS pixels (zero hides a header). */
  headerWidth?: number;
  headerHeight?: number;
  frozenRows?: number;
  frozenCols?: number;
  merges?: SheetMerge[];
}
export interface SheetCell { text: string; style?: Partial<EngineTextStyle> & { align?: 'left' | 'center' | 'right' } }
export interface CellRange { startRow: number; endRow: number; startCol: number; endCol: number }
const size = (value: number) => Number.isFinite(value) ? Math.max(0, value) : 0;
const prefix = (values: number[], end: number) => values.slice(0, end).reduce((sum, v) => sum + size(v), 0);
export const sheetHeaderWidth = (grid: SheetGrid) => size(grid.headerWidth ?? 48);
export const sheetHeaderHeight = (grid: SheetGrid) => size(grid.headerHeight ?? 28);
const freezeCount = (value: number | undefined, count: number) =>
  Number.isFinite(value) ? Math.min(count, Math.max(0, Math.floor(value!))) : 0;
export const sheetFrozenRows = (grid: SheetGrid) => freezeCount(grid.frozenRows, grid.rowHeights.length);
export const sheetFrozenCols = (grid: SheetGrid) => freezeCount(grid.frozenCols, grid.colWidths.length);
export const sheetFrozenWidth = (grid: SheetGrid) => prefix(grid.colWidths, sheetFrozenCols(grid));
export const sheetFrozenHeight = (grid: SheetGrid) => prefix(grid.rowHeights, sheetFrozenRows(grid));
export function mergedCell(grid: SheetGrid, row: number, col: number): SheetMerge | undefined {
  return grid.merges?.find(m => row >= m.startRow && row <= m.endRow && col >= m.startCol && col <= m.endCol);
}
export function cellToRect(grid: SheetGrid, row: number, col: number, scrollX = 0, scrollY = 0): EngineRect {
  if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0 || row >= grid.rowHeights.length || col >= grid.colWidths.length) {
    throw new RangeError('Cell is outside the grid');
  }
  const merge = mergedCell(grid, row, col);
  const r = merge?.startRow ?? row, c = merge?.startCol ?? col;
  return {
    x: sheetHeaderWidth(grid) + prefix(grid.colWidths, c) - (c < sheetFrozenCols(grid) ? 0 : Math.max(0, scrollX)),
    y: sheetHeaderHeight(grid) + prefix(grid.rowHeights, r) - (r < sheetFrozenRows(grid) ? 0 : Math.max(0, scrollY)),
    w: prefix(grid.colWidths, (merge?.endCol ?? c) + 1) - prefix(grid.colWidths, c),
    h: prefix(grid.rowHeights, (merge?.endRow ?? r) + 1) - prefix(grid.rowHeights, r),
  };
}
function indexAt(values: number[], offset: number): number {
  if (offset < 0) return -1;
  let edge = 0;
  for (let i = 0; i < values.length; i++) { edge += size(values[i]); if (offset < edge) return i; }
  return -1;
}
export function pointToCell(grid: SheetGrid, x: number, y: number, scrollX = 0, scrollY = 0): CellCoord | null {
  if (!Number.isFinite(x) || !Number.isFinite(y) || x < sheetHeaderWidth(grid) || y < sheetHeaderHeight(grid)) return null;
  const col = indexAt(grid.colWidths, x - sheetHeaderWidth(grid) + (x < sheetHeaderWidth(grid) + sheetFrozenWidth(grid) ? 0 : Math.max(0, scrollX)));
  const row = indexAt(grid.rowHeights, y - sheetHeaderHeight(grid) + (y < sheetHeaderHeight(grid) + sheetFrozenHeight(grid) ? 0 : Math.max(0, scrollY)));
  if (row < 0 || col < 0) return null;
  const merge = mergedCell(grid, row, col);
  return { row: merge?.startRow ?? row, col: merge?.startCol ?? col };
}
/** End indices are inclusive. An empty viewport/grid returns null. */
export function visibleCellRange(grid: SheetGrid, viewportW: number, viewportH: number, scrollX = 0, scrollY = 0): CellRange | null {
  const ranges = visibleSheetPanes(grid, viewportW, viewportH, scrollX, scrollY).map(pane => pane.range);
  return ranges.length ? {
    startRow: Math.min(...ranges.map(range => range.startRow)), endRow: Math.max(...ranges.map(range => range.endRow)),
    startCol: Math.min(...ranges.map(range => range.startCol)), endCol: Math.max(...ranges.map(range => range.endCol)),
  } : null;
}
/** Separate visible panes avoid traversing the offscreen gap between frozen and scrolled cells. */
export function visibleSheetPanes(grid: SheetGrid, viewportW: number, viewportH: number, scrollX = 0, scrollY = 0):
  { range: CellRange; clip: EngineRect; scrollX: number; scrollY: number }[] {
  const visible = (values: number[], offset: number, extent: number): [number, number] | null => {
    let edge = 0, start = -1, end = -1;
    for (let i = 0; i < values.length; i++) {
      const next = edge + size(values[i]);
      if (next > offset && edge < offset + extent && next > edge) { if (start < 0) start = i; end = i; }
      edge = next;
      if (edge >= offset + extent) break;
    }
    return start < 0 ? null : [start, end];
  };
  const w = viewportW - sheetHeaderWidth(grid), h = viewportH - sheetHeaderHeight(grid);
  if (w <= 0 || h <= 0) return [];
  const axes = (values: number[], count: number, extent: number, scroll: number) => {
    const frozen = prefix(values, count), pinned = Math.min(frozen, extent);
    return [
      { start: 0, end: count - 1, position: 0, extent: pinned, scroll: 0 },
      { start: count, end: values.length - 1, position: pinned, extent: extent - pinned, scroll: Math.max(0, scroll) },
    ].flatMap(part => {
      if (part.extent <= 0 || part.start > part.end) return [];
      const range = visible(values, part.position + part.scroll, part.extent);
      if (!range) return [];
      const start = Math.max(part.start, range[0]), end = Math.min(part.end, range[1]);
      return start <= end ? [{ ...part, start, end }] : [];
    });
  };
  const rows = axes(grid.rowHeights, sheetFrozenRows(grid), h, scrollY);
  const cols = axes(grid.colWidths, sheetFrozenCols(grid), w, scrollX);
  return rows.flatMap(row => cols.map(col => ({
    range: { startRow: row.start, endRow: row.end, startCol: col.start, endCol: col.end },
    clip: { x: sheetHeaderWidth(grid) + col.position, y: sheetHeaderHeight(grid) + row.position, w: col.extent, h: row.extent },
    scrollX: col.scroll, scrollY: row.scroll,
  })));
}
export function cellCoordToA1(row: number, col: number): string {
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 0 || col < 0 || row >= Number.MAX_SAFE_INTEGER || col >= Number.MAX_SAFE_INTEGER) throw new RangeError('Invalid cell coordinate');
  let letters = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
  return `${letters}${row + 1}`;
}
export function a1ToCellCoord(ref: string): CellCoord {
  const match = /^\$?([A-Z]+)\$?([1-9]\d*)$/i.exec(ref.trim());
  if (!match) throw new RangeError('Invalid A1 reference');
  let col = 0;
  for (const ch of match[1].toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64;
  const row = Number(match[2]);
  if (!Number.isSafeInteger(col) || !Number.isSafeInteger(row)) throw new RangeError('A1 reference is too large');
  return { row: row - 1, col: col - 1 };
}
