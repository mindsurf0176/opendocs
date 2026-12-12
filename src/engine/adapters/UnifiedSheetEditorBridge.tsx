import { useEffect, useMemo, useRef, useState } from 'react';
import type { SheetData, WorkbookModel } from '../../types/document';
import { cellKey, evaluateCellValue } from '../../formats/spreadsheet';
import { patchXlsxInPlace } from '../../formats/inPlaceXml';
import type { AgentPatchOp } from '../../agent/engine';
import { createDirtyBlockTracker } from '../index';
import type { DirtyBlockTracker } from '../index';
import { UnifiedSheetCanvas } from '../sheet/UnifiedSheetCanvas';
import { a1ToCellCoord, cellCoordToA1 } from '../sheet/gridLayout';
import type { CellCoord } from '../sheet/gridLayout';
import { applySheetCellEdit, formatSheetDirtyRefs, workbookSheetToEngineGrid } from './sheetAdapter';

/** The format engine exposes evaluateCellValue; retain its cross-sheet/cycle semantics. */
export function evaluateWorkbook(model: WorkbookModel): Map<string, string | number> {
  const evaluated = new Map<string, string | number>();
  for (const sheet of model.sheets) for (const key of Object.keys(sheet.cells)) {
    const [row, col] = key.split(':').map(Number);
    evaluated.set(`${sheet.name}!${cellCoordToA1(row, col)}`, evaluateCellValue(sheet, row, col, new Set(), model));
  }
  return evaluated;
}

/** Patch original ZIP bytes; never silently fall back to a lossy model rebuild. */
export async function exportSheetEditsXlsxInPlace(model: WorkbookModel, tracker: DirtyBlockTracker): Promise<Uint8Array> {
  if (!model.originalBytes) throw new Error('Original XLSX bytes are required for lossless export');
  const ops: AgentPatchOp[] = formatSheetDirtyRefs(tracker).map(ref => {
    const separator = ref.lastIndexOf('!');
    const name = ref.slice(0, separator), cell = ref.slice(separator + 1);
    const sheet = model.sheets.find(candidate => candidate.name === name);
    if (!sheet) throw new RangeError(`Unknown sheet: ${name}`);
    const { row, col } = a1ToCellCoord(cell);
    return { op: 'set_cell', sheet: name, cell, value: sheet.cells[cellKey(row, col)]?.raw ?? '' };
  });
  if (!ops.length) return new Uint8Array(model.originalBytes);
  // Let the patcher read the original workbook, rather than passing the already edited model.
  const result = await patchXlsxInPlace(model.originalBytes, ops);
  if (!result.ok) throw new Error(result.reason);
  return result.bytes;
}

export interface UnifiedSheetEditorBridgeProps {
  model: WorkbookModel;
  onChange: (nextModel: WorkbookModel) => void;
  sheetName?: string;
  tracker?: DirtyBlockTracker;
  onDirtyChange?: (refs: string[]) => void;
  width?: number;
  height?: number;
  readOnly?: boolean;
  frozenRows?: number;
  frozenCols?: number;
}

export function UnifiedSheetEditorBridge(props: UnifiedSheetEditorBridgeProps) {
  const [ownTracker] = useState(createDirtyBlockTracker);
  const sheet = props.sheetName === undefined ? props.model.sheets[props.model.activeSheetIndex]
    : props.model.sheets.find(candidate => candidate.name === props.sheetName);
  if (!sheet) return <div role="status">표시할 시트가 없습니다.</div>;
  return <SheetEditor key={`${sheet.id}:${sheet.name}:${sheet.rowCount}:${sheet.colCount}`} {...props} sheet={sheet} tracker={props.tracker ?? ownTracker} />;
}

function SheetEditor({ model, sheet, onChange, tracker, onDirtyChange, width = 800, height = 480,
  readOnly = false, frozenRows, frozenCols }: UnifiedSheetEditorBridgeProps & { sheet: SheetData; tracker: DirtyBlockTracker }) {
  const [selected, setSelected] = useState<CellCoord>({ row: 0, col: 0 });
  const formulaInput = useRef<HTMLInputElement>(null);
  const currentModel = useRef(model);
  currentModel.current = model;
  const evaluated = useMemo(() => evaluateWorkbook(model), [model]);
  const { grid, cells } = useMemo(() => workbookSheetToEngineGrid(sheet, { evaluated, frozenRows, frozenCols }),
    [sheet, evaluated, frozenRows, frozenCols]);
  const valid = selected.row < sheet.rowCount && selected.col < sheet.colCount;
  const raw = valid ? sheet.cells[cellKey(selected.row, selected.col)]?.raw ?? '' : '';
  const [draft, setDraft] = useState(raw);
  useEffect(() => { setDraft(raw); }, [raw, selected.row, selected.col, model, readOnly]);

  function commit(row: number, col: number, value: string) {
    if (readOnly) return;
    const next = applySheetCellEdit(currentModel.current, sheet.name, row, col, value, tracker);
    if (next === currentModel.current) return;
    currentModel.current = next;
    onChange(next);
    onDirtyChange?.(formatSheetDirtyRefs(tracker));
  }

  return <div style={{ width, maxWidth: '100%' }} onKeyDownCapture={event => {
    // F2 must edit the underlying formula, not the canvas's evaluated display string.
    if (event.key === 'F2' && raw.trim().startsWith('=') && !readOnly && event.target instanceof HTMLTextAreaElement) {
      event.preventDefault(); event.stopPropagation(); formulaInput.current?.focus();
    }
  }}>
    <form aria-label="수식 입력줄" onSubmit={event => { event.preventDefault(); if (valid) commit(selected.row, selected.col, draft); }}>
      <label htmlFor={`sheet-formula-${sheet.id}`}>{valid ? cellCoordToA1(selected.row, selected.col) : '빈 시트'}</label>
      <input ref={formulaInput} id={`sheet-formula-${sheet.id}`} aria-label="셀 값 또는 수식" value={draft}
        readOnly={readOnly} disabled={!valid} onChange={event => setDraft(event.target.value)}
        onBlur={() => { if (valid) commit(selected.row, selected.col, draft); }}
        onKeyDown={event => {
          if (event.nativeEvent.isComposing || event.keyCode === 229) { if (event.key === 'Enter') event.preventDefault(); return; }
          if (event.key === 'Escape') { event.preventDefault(); setDraft(raw); }
        }} />
    </form>
    <UnifiedSheetCanvas grid={grid} cells={cells} width={width} height={height}
      readOnly={readOnly} onSelectionChange={setSelected} onCellChange={(row, col, value) => {
        // Re-tapping a formula opens the canvas display editor. An unchanged display
        // commit must not replace the stored formula with its calculated result.
        const previous = currentModel.current.sheets.find(candidate => candidate.name === sheet.name)?.cells[cellKey(row, col)]?.raw;
        if (previous?.trim().startsWith('=') && value === cells[cellCoordToA1(row, col)]?.text) return;
        commit(row, col, value);
      }} />
  </div>;
}
