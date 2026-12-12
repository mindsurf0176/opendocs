import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, createElement, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import JSZip from 'jszip';
import type { SheetData, WorkbookModel } from '../../types/document';
import { parseXlsx, serializeXlsx } from '../../formats/spreadsheet';
import { createDirtyBlockTracker } from '../index';
import { applySheetCellEdit, formatSheetDirtyRefs, workbookSheetToEngineGrid } from '../adapters/sheetAdapter';
import { evaluateWorkbook, exportSheetEditsXlsxInPlace, UnifiedSheetEditorBridge } from '../adapters/UnifiedSheetEditorBridge';
import type { UnifiedSheetEditorBridgeProps } from '../adapters/UnifiedSheetEditorBridge';

function workbook(): WorkbookModel {
  return {
    activeSheetIndex: 0,
    sheets: [{
      id: 'sheet-1', name: '예산!서울', rowCount: 4, colCount: 3,
      cells: { '0:0': { raw: '2', style: { bold: true, align: 'right', color: '#123456', bg: '#abcdef' } },
        '0:1': { raw: '=A1*3' }, '1:0': { raw: '원문' } },
      colWidths: { 0: 180, 2: 0 }, merges: [{ sRow: 1, sCol: 0, eRow: 2, eCol: 1 }],
    }, { id: 'sheet-2', name: 'Other', rowCount: 2, colCount: 2,
      cells: { '0:0': { raw: "='예산!서울'!B1+1" } } }],
  };
}

describe('workbook sheet adapter', () => {
  it('maps widths, structural row heights, merges, style, and A1 display cells', () => {
    const sheet: SheetData & { rowHeights: Record<number, number> } = {
      ...workbook().sheets[0], rowHeights: { 0: 44, 2: 0 },
    };
    const result = workbookSheetToEngineGrid(sheet);
    expect(result.grid.colWidths).toEqual([180, 120, 0]);
    expect(result.grid.rowHeights).toEqual([44, 32, 0, 32]);
    expect(result.grid.merges).toEqual([{ startRow: 1, startCol: 0, endRow: 2, endCol: 1 }]);
    expect(result.grid.merges?.[0]).not.toBe(sheet.merges?.[0]);
    expect(result.cells.A1).toEqual({ text: '2', style: {
      bold: true, italic: undefined, align: 'right', color: '#123456', backgroundColor: '#abcdef',
    } });
    expect(result.cells.A2.text).toBe('원문');
    expect(result.cells.B1.text).toBe('6');
    expect(sheet.cells['0:1'].raw).toBe('=A1*3');
  });

  it('uses evaluated formulas, including zero and empty-string values and number formats', () => {
    const sheet = workbook().sheets[0];
    sheet.cells['0:1'].style = { numFmt: 'currency_usd' };
    const evaluated = new Map<string, string | number>([['0:1', 12.5], ['A1', 0], ['A2', '']]);
    const cells = workbookSheetToEngineGrid(sheet, { evaluated }).cells;
    expect(cells.B1.text).toBe('$12.50');
    expect(cells.A1.text).toBe('0');
    expect(cells.A2.text).toBe('');
    evaluated.set(`${sheet.name}!B1`, 2);
    expect(workbookSheetToEngineGrid(sheet, { evaluated }).cells.B1.text).toBe('$2.00');
  });

  it('retains freeze metadata, defaulting freezeTopRow and clamping explicit indices', () => {
    const sheet = { ...workbook().sheets[0], freezeTopRow: true };
    expect(workbookSheetToEngineGrid(sheet).grid).toMatchObject({ frozenRows: 1, frozenCols: 0 });
    expect(workbookSheetToEngineGrid(sheet, { frozenRows: 0, frozenCols: 2 }).grid)
      .toMatchObject({ frozenRows: 0, frozenCols: 2 });
    expect(workbookSheetToEngineGrid(sheet, { frozenRows: 99, frozenCols: -1 }).grid)
      .toMatchObject({ frozenRows: 4, frozenCols: 0 });
  });

  it('supports empty sheets and skips malformed or out-of-grid sparse entries', () => {
    const sheet = workbook().sheets[0];
    sheet.cells.bad = { raw: 'bad' }; sheet.cells['999:0'] = { raw: 'outside' };
    expect(Object.keys(workbookSheetToEngineGrid(sheet).cells)).toEqual(['A1', 'B1', 'A2']);
    expect(workbookSheetToEngineGrid({ ...sheet, rowCount: 0, colCount: 0 })).toMatchObject({
      grid: { rowHeights: [], colWidths: [] }, cells: {},
    });
  });
});

describe('immutable sheet edits and dirty refs', () => {
  it('copies only the edited path and preserves styles, original bytes, and the baseline', () => {
    const model = { ...workbook(), originalBytes: new Uint8Array([1, 2]), originalBaseline: [] };
    const tracker = createDirtyBlockTracker();
    const originalCell = model.sheets[0].cells['0:0'];
    const next = applySheetCellEdit(model, '예산!서울', 0, 0, '=B1+1', tracker);
    expect(next).not.toBe(model); expect(next.sheets).not.toBe(model.sheets);
    expect(next.sheets[0]).not.toBe(model.sheets[0]); expect(next.sheets[1]).toBe(model.sheets[1]);
    expect(next.sheets[0].cells['0:0']).toEqual({ ...originalCell, raw: '=B1+1' });
    expect(next.sheets[0].cells['1:0']).toBe(model.sheets[0].cells['1:0']);
    expect(model.sheets[0].cells['0:0'].raw).toBe('2');
    expect(next.originalBytes).toBe(model.originalBytes); expect(next.originalBaseline).toBe(model.originalBaseline);
    expect(formatSheetDirtyRefs(tracker)).toEqual(['예산!서울!A1']);
  });

  it('preserves styled empty cells when clearing and creates cells without converting raw input', () => {
    const model = workbook();
    const cleared = applySheetCellEdit(model, '예산!서울', 0, 0, '');
    expect(cleared.sheets[0].cells['0:0']).toEqual({ raw: '', style: model.sheets[0].cells['0:0'].style });
    const next = applySheetCellEdit(model, 'Other', 1, 1, '0012');
    expect(next.sheets[1].cells['1:1']).toEqual({ raw: '0012' });
    expect(model.sheets[1].cells['1:1']).toBeUndefined();
  });

  it('deduplicates sheet-qualified A1 refs, ignores non-sheet blocks, and returns snapshots', () => {
    const tracker = createDirtyBlockTracker();
    const model = workbook();
    let next = applySheetCellEdit(model, 'Other', 1, 1, '3', tracker);
    next = applySheetCellEdit(next, 'Other', 1, 1, '4', tracker);
    applySheetCellEdit(next, '예산!서울', 0, 1, '=1+1', tracker);
    tracker.markDirty('paragraph:1');
    const refs = formatSheetDirtyRefs(tracker);
    expect(refs).toEqual(['Other!B2', '예산!서울!B1']);
    refs.pop(); expect(formatSheetDirtyRefs(tracker)).toHaveLength(2);
    expect(tracker.hasChanges()).toBe(true);
    tracker.clear(); expect(formatSheetDirtyRefs(tracker)).toEqual([]);
  });

  it('leaves unchanged cells and tracker untouched', () => {
    const model = workbook(), tracker = createDirtyBlockTracker();
    expect(applySheetCellEdit(model, 'Other', 1, 1, '', tracker)).toBe(model);
    expect(applySheetCellEdit(model, '예산!서울', 0, 0, '2', tracker)).toBe(model);
    expect(tracker.hasChanges()).toBe(false);
  });

  it.each([[-1, 0], [0, -1], [0.5, 0], [NaN, 0], [4, 0], [0, 3]])('rejects invalid cell %s:%s without dirtying', (row, col) => {
    const tracker = createDirtyBlockTracker();
    expect(() => applySheetCellEdit(workbook(), '예산!서울', row, col, 'x', tracker)).toThrow(RangeError);
    expect(tracker.hasChanges()).toBe(false);
  });

  it('rejects missing sheets', () => {
    expect(() => applySheetCellEdit(workbook(), 'missing', 0, 0, 'x')).toThrow('Unknown sheet');
  });
});

describe('live workbook evaluation and lossless export', () => {
  it('recalculates cross-sheet formulas and exposes cycles without rewriting raw inputs', () => {
    const model = workbook();
    expect(evaluateWorkbook(model).get('Other!A1')).toBe('7');
    const next = applySheetCellEdit(model, '예산!서울', 0, 0, '4');
    expect(evaluateWorkbook(next).get('Other!A1')).toBe('13');
    expect(next.sheets[0].cells['0:1'].raw).toBe('=A1*3');
    const cycle = applySheetCellEdit(next, '예산!서울', 0, 0, '=B1');
    expect(evaluateWorkbook(cycle).get('예산!서울!A1')).toMatch(/^#/);
  });

  it('patches original XLSX XML while preserving an unrelated ZIP entry and dirty refs', async () => {
    const initial = workbook();
    const zip = await JSZip.loadAsync(await serializeXlsx(initial));
    zip.file('customXml/adapter-test.xml', '<preserved>unchanged</preserved>');
    initial.originalBytes = await zip.generateAsync({ type: 'uint8array' });
    const tracker = createDirtyBlockTracker();
    let next = applySheetCellEdit(initial, '예산!서울', 0, 0, '5', tracker);
    next = applySheetCellEdit(next, 'Other', 1, 1, '=A1+1', tracker);
    const bytes = await exportSheetEditsXlsxInPlace(next, tracker);
    const exported = await JSZip.loadAsync(bytes);
    expect(await exported.file('customXml/adapter-test.xml')?.async('string')).toBe('<preserved>unchanged</preserved>');
    const reopened = await parseXlsx(bytes);
    expect(reopened.sheets[0].cells['0:0'].raw).toBe('5');
    expect(reopened.sheets[0].cells['0:0'].style?.bold).toBe(true);
    expect(reopened.sheets[1].cells['1:1'].raw).toBe('=A1+1');
    expect(formatSheetDirtyRefs(tracker)).toEqual(['예산!서울!A1', 'Other!B2']);
    expect(initial.sheets[0].cells['0:0'].raw).toBe('2');
  });

  it('rejects lossless export without original bytes', async () => {
    await expect(exportSheetEditsXlsxInPlace(workbook(), createDirtyBlockTracker())).rejects.toThrow('Original XLSX bytes');
  });
});

describe('interactive sheet bridge', () => {
  let root: Root | undefined;
  let host: HTMLDivElement | undefined;
  afterEach(() => {
    act(() => root?.unmount()); host?.remove(); root = undefined; host = undefined; vi.restoreAllMocks();
  });
  function mount(props: Partial<UnifiedSheetEditorBridgeProps> = {}) {
    Object.assign(globalThis, { IS_REACT_ACT_ENVIRONMENT: true });
    const context = new Proxy({}, { get: () => () => undefined, set: () => true });
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(context as CanvasRenderingContext2D);
    host = document.createElement('div'); document.body.append(host); root = createRoot(host);
    const onChange = vi.fn(), tracker = createDirtyBlockTracker();
    function Controlled() {
      const [model, setModel] = useState(props.model ?? workbook());
      return createElement(UnifiedSheetEditorBridge, { ...props, model, tracker, onChange: next => { onChange(next); setModel(next); } });
    }
    act(() => root?.render(createElement(Controlled)));
    return { el: host, onChange, tracker };
  }
  function key(target: Element, value: string, options: KeyboardEventInit = {}) {
    act(() => target.dispatchEvent(new KeyboardEvent('keydown', { key: value, bubbles: true, cancelable: true, ...options })));
  }
  function input(target: HTMLInputElement | HTMLTextAreaElement, value: string) {
    const prototype = target instanceof HTMLInputElement ? HTMLInputElement.prototype : HTMLTextAreaElement.prototype;
    act(() => {
      Object.getOwnPropertyDescriptor(prototype, 'value')!.set!.call(target, value);
      target.dispatchEvent(new Event('input', { bubbles: true }));
    });
  }
  function submit(el: Element) {
    act(() => el.querySelector('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })));
  }

  it('syncs selection to the raw formula bar and emits edits with recalculated dependencies', () => {
    const { el, onChange, tracker } = mount();
    const formula = el.querySelector('input')!, canvasInput = el.querySelector('textarea')!;
    expect(formula.value).toBe('2');
    key(canvasInput, 'ArrowRight'); expect(formula.value).toBe('=A1*3');
    expect(el.querySelector('label')?.textContent).toBe('B1');
    input(formula, '=A1*4'); submit(el);
    const next = onChange.mock.lastCall?.[0] as WorkbookModel;
    expect(next.sheets[0].cells['0:1'].raw).toBe('=A1*4');
    expect(evaluateWorkbook(next).get('Other!A1')).toBe('9');
    expect(formatSheetDirtyRefs(tracker)).toEqual(['예산!서울!B1']);
  });

  it('routes F2 formula editing to raw input and protects untouched canvas formula commits', () => {
    const { el, onChange } = mount();
    const canvasInput = el.querySelector('textarea')!, formula = el.querySelector('input')!;
    key(canvasInput, 'ArrowRight'); key(canvasInput, 'F2');
    expect(document.activeElement).toBe(formula); expect(formula.value).toBe('=A1*3');
    const grid = el.querySelector('[role=grid]')!;
    act(() => grid.dispatchEvent(new MouseEvent('pointerdown', { clientX: 230, clientY: 40, bubbles: true, cancelable: true })));
    expect(canvasInput.value).toBe('6'); key(canvasInput, 'Enter');
    expect(onChange).not.toHaveBeenCalled();
  });

  it('emits canvas edits and tracks dirty refs', () => {
    const { el, onChange, tracker } = mount();
    const canvasInput = el.querySelector('textarea')!;
    key(canvasInput, 'F2'); input(canvasInput, '10'); key(canvasInput, 'Enter');
    expect(onChange.mock.lastCall?.[0].sheets[0].cells['0:0'].raw).toBe('10');
    expect(formatSheetDirtyRefs(tracker)).toEqual(['예산!서울!A1']);
  });

  it('cancels formula draft on Escape and blocks read-only commits', () => {
    const { el, onChange } = mount();
    const formula = el.querySelector('input')!;
    input(formula, 'changed'); key(formula, 'Escape'); submit(el);
    expect(formula.value).toBe('2'); expect(onChange).not.toHaveBeenCalled();
    act(() => root?.render(createElement(UnifiedSheetEditorBridge, { model: workbook(), onChange, readOnly: true })));
    const readOnlyInput = el.querySelector('input')!;
    expect(readOnlyInput.readOnly).toBe(true); input(readOnlyInput, 'changed'); submit(el);
    expect(onChange).not.toHaveBeenCalled();
  });

  it('handles workbooks with no active sheet', () => {
    const { el } = mount({ model: { activeSheetIndex: 0, sheets: [] } });
    expect(el.querySelector('[role=status]')?.textContent).toBe('표시할 시트가 없습니다.');
  });
});
