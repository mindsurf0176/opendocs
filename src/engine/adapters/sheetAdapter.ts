import type { SheetData, WorkbookModel } from '../../types/document';
import { cellKey, evaluateCellValue, formatCellDisplay } from '../../formats/spreadsheet';
import type { DirtyBlockTracker } from '../index';
import { cellCoordToA1 } from '../sheet/gridLayout';
import type { SheetCell, SheetGrid } from '../sheet/gridLayout';

export interface SheetAdapterOptions {
  /** Keys may be sheet-qualified A1, A1, or the model's zero-based row:col key. */
  evaluated?: Map<string, string | number>;
  frozenRows?: number;
  frozenCols?: number;
}

export interface EngineSheetData {
  // Freeze metadata is retained for consumers; the current canvas only freezes index headers.
  grid: SheetGrid & { frozenRows: number; frozenCols: number };
  cells: Record<string, SheetCell & { style?: SheetCell['style'] & { align?: 'left' | 'center' | 'right' } }>;
}

/** Adapt sparse model cells to the canvas's A1 display-cell contract. */
export function workbookSheetToEngineGrid(sheet: SheetData, options: SheetAdapterOptions = {}): EngineSheetData {
  // Older SheetData contracts have no rowHeights field. Accept it structurally without
  // changing or discarding the caller's model; all dimensions are already CSS pixels.
  const rowHeights = (sheet as SheetData & { rowHeights?: Record<number, number> }).rowHeights;
  const dimension = (value: number | undefined, fallback: number) =>
    value !== undefined && Number.isFinite(value) && value >= 0 ? value : fallback;
  const freezeCount = (value: number, count: number) =>
    Number.isFinite(value) ? Math.min(count, Math.max(0, Math.floor(value))) : 0;
  const grid: EngineSheetData['grid'] = {
    colWidths: Array.from({ length: sheet.colCount }, (_, col) => dimension(sheet.colWidths?.[col], 120)),
    rowHeights: Array.from({ length: sheet.rowCount }, (_, row) => dimension(rowHeights?.[row], 32)),
    merges: sheet.merges?.map(merge => ({
      startRow: merge.sRow, startCol: merge.sCol, endRow: merge.eRow, endCol: merge.eCol,
    })),
    frozenRows: freezeCount(options.frozenRows ?? (sheet.freezeTopRow ? 1 : 0), sheet.rowCount),
    frozenCols: freezeCount(options.frozenCols ?? 0, sheet.colCount),
  };
  const cells: EngineSheetData['cells'] = {};
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const match = /^(\d+):(\d+)$/.exec(key);
    if (!match) continue;
    const row = Number(match[1]), col = Number(match[2]);
    if (row >= sheet.rowCount || col >= sheet.colCount) continue;
    const ref = cellCoordToA1(row, col);
    const evaluated = options.evaluated?.get(`${sheet.name}!${ref}`)
      ?? options.evaluated?.get(ref) ?? options.evaluated?.get(key);
    const text = String(evaluated ?? evaluateCellValue(sheet, row, col));
    const style = cell.style;
    cells[ref] = {
      text: formatCellDisplay(text, style?.numFmt),
      ...(style ? { style: {
        bold: style.bold, italic: style.italic, align: style.align,
        color: style.color, backgroundColor: style.bg,
      } } : {}),
    };
  }
  return { grid, cells };
}

/** Copy only the edited path and retain original XLSX bytes, baseline, and styles. */
export function applySheetCellEdit(
  model: WorkbookModel, sheetName: string, row: number, col: number, rawValue: string,
  tracker?: DirtyBlockTracker,
): WorkbookModel {
  const ref = cellCoordToA1(row, col);
  const index = model.sheets.findIndex(sheet => sheet.name === sheetName);
  if (index < 0) throw new RangeError(`Unknown sheet: ${sheetName}`);
  const sheet = model.sheets[index];
  if (row >= sheet.rowCount || col >= sheet.colCount) throw new RangeError('Cell is outside the sheet');
  const key = cellKey(row, col);
  if ((sheet.cells[key]?.raw ?? '') === rawValue) return model;
  const nextSheet: SheetData = {
    ...sheet, cells: { ...sheet.cells, [key]: { ...sheet.cells[key], raw: rawValue } },
  };
  const sheets = model.sheets.slice();
  sheets[index] = nextSheet;
  tracker?.markDirty(`${sheetName}!${ref}`);
  return { ...model, sheets };
}

/** Return a snapshot in tracker insertion order; do not clear save-pending refs. */
export function formatSheetDirtyRefs(tracker: DirtyBlockTracker): string[] {
  return tracker.getDirtyIds().filter(ref => /^.+![A-Z]+[1-9]\d*$/.test(ref));
}
