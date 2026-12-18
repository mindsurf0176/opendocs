import { t } from '../i18n';
import { useDocumentFonts } from '../hooks/useDocumentFonts';
import { officeOptions } from '../platform/documentFonts';
import { useEffect, useRef, useState, type KeyboardEvent } from 'react';
import type { CellAddress, XlsxViewer } from '@silurus/ooxml/xlsx';
import JSZip from 'jszip';
import type { SheetData, WorkbookModel } from '../types/document';
import {
  cellKey, colIndexToLetter, editSheetCell, evaluateCellValue, originalWorkbook, patchWorkbookModel,
} from '../formats/spreadsheet';

export interface XlsxCellPosition { row: number; col: number }

/** The renderer uses one-based addresses; WorkbookModel uses zero-based coordinates. */
export function xlsxCellPosition(address: CellAddress, sheet?: SheetData): XlsxCellPosition | null {
  if (!Number.isInteger(address.row) || !Number.isInteger(address.col)
    || address.row < 1 || address.col < 1 || address.row > 1048576 || address.col > 16384) return null;
  const position = { row: address.row - 1, col: address.col - 1 };
  const merge = sheet?.merges?.find((m) => position.row >= m.sRow && position.row <= m.eRow
    && position.col >= m.sCol && position.col <= m.eCol);
  return merge ? { row: merge.sRow, col: merge.sCol } : position;
}

export function xlsxCellRef(position: XlsxCellPosition): string {
  return `${colIndexToLetter(position.col)}${position.row + 1}`;
}

export function updateLiveXlsxCell(model: WorkbookModel, sheetName: string, position: XlsxCellPosition, raw: string): WorkbookModel {
  const sheet = model.sheets.find((item) => item.name === sheetName);
  if (!sheet) return model;
  const hit = xlsxCellPosition({ row: position.row + 1, col: position.col + 1 }, sheet);
  if (!hit) return model;
  const before = sheet.cells[cellKey(hit.row, hit.col)]?.raw ?? '';
  if (raw === before) return model;
  const next = { ...sheet, cells: { ...sheet.cells } };
  editSheetCell(next, hit.row, hit.col, raw, before);
  return { ...model, sheets: model.sheets.map((item) => item === sheet ? next : item) };
}

/** Never rebuild an original archive for a live preview: a failed patch must be visible. */
export async function patchXlsxLiveLayout(model: WorkbookModel): Promise<Uint8Array> {
  const result = await patchWorkbookModel(model);
  if (!result.ok) throw new Error(result.reason);
  // The shared patcher recalculates modified sheets. Refresh caches on untouched dependent
  // sheets too: the canvas renderer does not run Excel's fullCalcOnLoad calculation pass.
  if (!result.updatedSheets.length) return result.bytes;
  const baseline = originalWorkbook(model);
  const touched = new Set(result.updatedSheets);
  const dependent = model.sheets.flatMap((sheet, index) => touched.has(sheet.name) ? [] :
    Object.entries(sheet.cells).flatMap(([key, cell]) => {
      if (!cell.raw.startsWith('=')) return [];
      const [row, col] = key.split(':').map(Number);
      const value = evaluateCellValue(sheet, row, col, new Set(), model);
      if (value === '#ERR' || value === '#CYCLE!'
        || value === evaluateCellValue(baseline.sheets[index], row, col, new Set(), baseline)) return [];
      return [{ sheetName: sheet.name, ref: xlsxCellRef({ row, col }), value }];
    }));
  if (!dependent.length) return result.bytes;
  const zip = await JSZip.loadAsync(result.bytes);
  const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
  const workbook = parse(await zip.file('xl/workbook.xml')!.async('string'));
  const relationships = parse(await zip.file('xl/_rels/workbook.xml.rels')!.async('string'));
  const targets = new Map(Array.from(relationships.getElementsByTagNameNS('*', 'Relationship'))
    .map((rel) => [rel.getAttribute('Id'), rel.getAttribute('Target')!]));
  for (const sheetElement of Array.from(workbook.getElementsByTagNameNS('*', 'sheet'))) {
    const cells = dependent.filter((cell) => cell.sheetName === sheetElement.getAttribute('name'));
    if (!cells.length) continue;
    const relation = sheetElement.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
      ?? sheetElement.getAttribute('r:id');
    const target = targets.get(relation);
    if (!target) throw new Error(t('종속 수식 시트의 원본 XML을 찾을 수 없습니다.', 'Cannot find the original XML for a dependent formula sheet.'));
    const path = new URL(target, 'https://opendocs.local/xl/workbook.xml').pathname.slice(1);
    const xml = parse(await zip.file(path)!.async('string'));
    const values = new Map(cells.map((cell) => [cell.ref, cell.value]));
    for (const cell of Array.from(xml.getElementsByTagNameNS('*', 'c'))) {
      const value = values.get(cell.getAttribute('r') ?? '');
      const formula = cell.getElementsByTagNameNS('*', 'f')[0];
      if (value === undefined || !formula || ['array', 'dataTable'].includes(formula.getAttribute('t') ?? '')) continue;
      for (const child of Array.from(cell.children)) if (['v', 'is'].includes(child.localName)) child.remove();
      const numeric = value !== '' && Number.isFinite(Number(value));
      if (numeric) cell.removeAttribute('t');
      else cell.setAttribute('t', /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!)$/.test(value) ? 'e' : 'str');
      const cached = xml.createElementNS(cell.namespaceURI, 'v');
      cached.textContent = numeric ? String(Number(value)) : value;
      cell.appendChild(cached);
    }
    zip.file(path, new XMLSerializer().serializeToString(xml));
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

interface Props {
  model: WorkbookModel;
  onChange: (model: WorkbookModel) => void;
  onSelectSheet: (name: string) => void;
  onSwitchToEdit: () => void;
}

export function XlsxWysiwygOverlay({ model, onChange, onSelectSheet, onSwitchToEdit }: Props) {
  const fonts = useDocumentFonts();
  const hostRef = useRef<HTMLDivElement>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const latest = useRef({ model, onChange, onSelectSheet });
  latest.current = { model, onChange, onSelectSheet };
  const [viewer, setViewer] = useState<XlsxViewer>();
  const loading = useRef(false);
  const alive = useRef(true);
  const queue = useRef(Promise.resolve());
  const [ready, setReady] = useState(false);
  const [error, setError] = useState('');
  const [selected, setSelected] = useState<XlsxCellPosition>({ row: 0, col: 0 });
  const selectedRef = useRef(selected);
  selectedRef.current = selected;
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState('');
  const editStart = useRef('');
  const [frame, setFrame] = useState<{ left: number; top: number; width: number; height: number;
    clipLeft: number; clipTop: number; clipWidth: number; clipHeight: number }>();
  const sheet = model.sheets[model.activeSheetIndex];
  const raw = sheet?.cells[cellKey(selected.row, selected.col)]?.raw ?? '';

  useEffect(() => {
    const root = rootRef.current;
    if (!root || !ready || !sheet) return;
    const restore = (event: Event) => {
      const { row, col } = (event as CustomEvent<XlsxCellPosition>).detail;
      if (editing || loading.current || !Number.isInteger(row) || !Number.isInteger(col) ||
          row < 0 || col < 0 || row >= 1048576 || col >= 16384) return;
      const cell = xlsxCellPosition({ row: row + 1, col: col + 1 }, sheet);
      if (cell) {
        setSelected(cell);
        requestAnimationFrame(() => {
          measureRef.current();
          const box = root.querySelector<HTMLElement>('[data-testid="xlsx-live-selection"]');
          if (box) {
            box.classList.add('review-highlight');
            window.setTimeout(() => box.classList.remove('review-highlight'), 2200);
          }
        });
      }
    };
    root.addEventListener('opendocs:restore-cell', restore);
    return () => root.removeEventListener('opendocs:restore-cell', restore);
  }, [ready, sheet, editing]);

  const measureRef = useRef(() => {});
  measureRef.current = () => {
    const root = rootRef.current;
    if (!viewer || !root || loading.current) return;
    const rect = viewer.getCellViewportRect(xlsxCellRef(selectedRef.current));
    const canvas = viewer.canvasElement.getBoundingClientRect();
    const bounds = root.getBoundingClientRect();
    if (!rect || !canvas.width || !canvas.height) { setFrame(undefined); return; }
    setFrame({ left: rect.x, top: rect.y, width: rect.width, height: rect.height,
      clipLeft: canvas.left - bounds.left, clipTop: canvas.top - bounds.top,
      clipWidth: canvas.width, clipHeight: canvas.height });
  };

  useEffect(() => {
    alive.current = true;
    setViewer(undefined);
    setReady(false);
    let disposed = false;
    let instance: XlsxViewer | undefined;
    const mount = document.createElement('div');
    mount.className = 'absolute inset-0';
    hostRef.current?.appendChild(mount);
    void import('@silurus/ooxml/xlsx').then(({ XlsxViewer, fontResolver }) => {
      if (disposed) return;
      instance = new XlsxViewer(mount, {
        ...officeOptions(fontResolver), enableHyperlinks: false, hiddenSheetMode: 'skip',
        onViewportChange: () => measureRef.current(),
        onScaleChange: () => requestAnimationFrame(() => measureRef.current()),
        onSheetChange: (index) => {
          if (disposed || loading.current) return;
          const name = instance?.sheetNames[index];
          if (name) {
            setEditing(false);
            setSelected({ row: 0, col: 0 });
            latest.current.onSelectSheet(name);
          }
        },
        onError: (err) => { if (!disposed) setError(err.message); },
      });
      setViewer(instance);
    }).catch((err: unknown) => { if (!disposed) setError(String(err)); });
    return () => { alive.current = false; disposed = true; instance?.destroy(); mount.remove(); };
  }, [fonts]);

  useEffect(() => {
    if (!viewer) return;
    let cancelled = false;
    // Coalesce keystrokes and serialize loads. An older render cannot overwrite a newer model.
    const timer = window.setTimeout(() => {
      queue.current = queue.current.then(async () => {
        if (cancelled) return;
        try {
          const bytes = await patchXlsxLiveLayout(model);
          if (cancelled) return;
          const offset = viewer.getViewportOffset();
          const scale = viewer.getScale();
          loading.current = true;
          await viewer.load(Uint8Array.from(bytes).buffer);
          // A newer keystroke can supersede this load, but restore the viewport before
          // the queued load takes its snapshot. Otherwise rapid input resets scrolling.
          if (!alive.current) return;
          const name = latest.current.model.sheets[latest.current.model.activeSheetIndex]?.name;
          const index = viewer.sheetNames.indexOf(name ?? '');
          if (index >= 0 && index !== viewer.sheetIndex) await viewer.goToSheet(index);
          viewer.setScale(scale);
          await viewer.setViewportOffset(offset);
          viewer.setSelection(xlsxCellRef(selectedRef.current));
          await viewer.scrollToCell(xlsxCellRef(selectedRef.current));
          if (!cancelled) { setReady(true); setError(''); }
        } catch (err) {
          if (!cancelled) setError(err instanceof Error ? err.message : String(err));
        } finally {
          loading.current = false;
          if (!cancelled) measureRef.current();
        }
      });
    }, 60);
    return () => { cancelled = true; window.clearTimeout(timer); };
  }, [viewer, model.sheets, model.originalBytes, model.originalBaseline, fonts]);

  useEffect(() => {
    if (!viewer || !ready || loading.current || !sheet) return;
    const index = viewer.sheetNames.indexOf(sheet.name);
    if (index >= 0 && index !== viewer.sheetIndex) {
      void viewer.goToSheet(index).then(() => measureRef.current()).catch((err: unknown) => setError(String(err)));
    }
  }, [viewer, ready, sheet?.name]);

  useEffect(() => { if (!editing) setDraft(raw); }, [raw, editing, selected.row, selected.col, sheet?.name]);
  useEffect(() => {
    if (editing) inputRef.current?.focus();
  }, [editing]);
  useEffect(() => {
    if (!viewer || !ready || loading.current) return;
    viewer.setSelection(xlsxCellRef(selected));
    void viewer.scrollToCell(xlsxCellRef(selected)).then(() => measureRef.current()).catch(() => {});
  }, [viewer, ready, selected, sheet?.name]);
  useEffect(() => {
    if (!rootRef.current || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(() => measureRef.current());
    observer.observe(rootRef.current);
    return () => observer.disconnect();
  }, [viewer]);

  const composingRef = useRef(false);
  const change = (value: string, forceCommit = false) => {
    setDraft(value);
    if (composingRef.current && !forceCommit) return;
    const current = latest.current.model;
    const name = current.sheets[current.activeSheetIndex]?.name;
    if (!name) return;
    const next = updateLiveXlsxCell(current, name, selectedRef.current, value);
    latest.current.model = next;
    if (next !== current) latest.current.onChange(next);
  };
  const begin = (replacement?: string) => {
    editStart.current = raw;
    setDraft(replacement ?? raw);
    setEditing(true);
    if (replacement !== undefined) change(replacement);
  };
  const navigate = (dr: number, dc: number) => {
    setEditing(false);
    const merge = sheet?.merges?.find((m) => m.sRow === selected.row && m.sCol === selected.col);
    const next = { row: Math.max(0, Math.min(1048575, (dr > 0 ? merge?.eRow ?? selected.row : selected.row) + dr)),
      col: Math.max(0, Math.min(16383, (dc > 0 ? merge?.eCol ?? selected.col : selected.col) + dc)) };
    setSelected(xlsxCellPosition({ row: next.row + 1, col: next.col + 1 }, sheet) ?? next);
    rootRef.current?.focus();
  };
  const keyDown = (event: KeyboardEvent<HTMLElement>, inInput = false) => {
    if (event.nativeEvent.isComposing || event.key === 'Process' || event.keyCode === 229) {
      if (!inInput) begin('');
      return;
    }
    // Preserve native text editing shortcuts and caret movement inside the editor.
    if (event.metaKey || event.ctrlKey || event.altKey) return;
    if (event.key === 'Escape') {
      event.preventDefault(); event.stopPropagation();
      if (editing || inInput) change(editStart.current);
      setEditing(false); rootRef.current?.focus();
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      event.preventDefault(); event.stopPropagation();
      if (editing || inInput) change(draft);
      navigate(event.key === 'Enter' ? (event.shiftKey ? -1 : 1) : 0,
        event.key === 'Tab' ? (event.shiftKey ? -1 : 1) : 0);
    } else if (!inInput && event.key.startsWith('Arrow')) {
      event.preventDefault(); event.stopPropagation();
      navigate(event.key === 'ArrowDown' ? 1 : event.key === 'ArrowUp' ? -1 : 0,
        event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0);
    } else if (!inInput && (event.key === 'F2' || event.key === 'Backspace' || event.key === 'Delete' || event.key.length === 1)) {
      event.preventDefault(); event.stopPropagation();
      begin(event.key === 'F2' ? undefined : event.key.length === 1 ? event.key : '');
    }
  };

  return <div className="flex flex-1 min-h-0 min-w-0 flex-col" data-testid="xlsx-layout-view">
    <div className="flex items-center gap-2 px-3 py-1.5 border-b border-[var(--border)] shrink-0">
      <span className="font-mono text-xs" aria-live="polite">{xlsxCellRef(selected)}</span>
      <input aria-label={t('셀 값 또는 수식', 'Cell value or formula')} placeholder={t('값 또는 수식 입력 (예: =SUM(B2:B5))', 'Enter a value or formula (e.g. =SUM(B2:B5))')}
        className="flex-1 min-w-0 h-7 px-2 font-mono text-sm border border-[var(--border)] bg-[var(--surface)] rounded"
        value={draft} disabled={!ready || Boolean(error)} onFocus={() => { editStart.current = raw; }}
        onCompositionStart={() => { composingRef.current = true; }}
        onCompositionEnd={(event) => { composingRef.current = false; change(event.currentTarget.value, true); }}
        onChange={(event) => change(event.target.value)} onKeyDown={(event) => keyDown(event, true)} />
    </div>
    {error && <div role="alert" className="p-2 text-sm">{t('원본 양식을 갱신하지 못했습니다:', 'Could not refresh the original layout:')} {error}
      <button type="button" className="toolbar-btn" onClick={onSwitchToEdit}>{t('셀 편집으로 전환', 'Switch to cell editing')}</button>
    </div>}
    <div ref={rootRef} tabIndex={0} role="region" aria-label={t('원본 양식 셀 편집', 'Edit cell in original layout')}
      className="relative flex-1 min-h-0 min-w-0 overflow-hidden outline-none" aria-busy={!ready}
      onKeyDown={(event) => { if (event.target === event.currentTarget) keyDown(event); }}
      onDoubleClickCapture={(event) => {
        if (!viewer || !ready || loading.current || error || (event.target as HTMLElement).tagName === 'INPUT') return;
        const bounds = viewer.canvasElement.getBoundingClientRect();
        if (event.clientX < bounds.left || event.clientX >= bounds.right || event.clientY < bounds.top || event.clientY >= bounds.bottom) return;
        const address = viewer.getCellAt(event.clientX, event.clientY);
        const position = address && xlsxCellPosition(address, sheet);
        if (!position) return;
        event.preventDefault(); event.stopPropagation();
        const value = sheet?.cells[cellKey(position.row, position.col)]?.raw ?? '';
        setSelected(position); editStart.current = value; setDraft(value); setEditing(true);
      }}
      onPointerDownCapture={(event) => {
        if (!viewer || !ready || loading.current || error || (event.target as HTMLElement).tagName === 'INPUT') return;
        const bounds = viewer.canvasElement.getBoundingClientRect();
        if (event.clientX < bounds.left || event.clientX >= bounds.right || event.clientY < bounds.top || event.clientY >= bounds.bottom) return;
        const address = viewer.getCellAt(event.clientX, event.clientY);
        const position = address && xlsxCellPosition(address, sheet);
        if (!position) return;
        event.preventDefault(); event.stopPropagation();
        if (position.row === selected.row && position.col === selected.col) {
          const value = sheet?.cells[cellKey(position.row, position.col)]?.raw ?? '';
          editStart.current = value; setDraft(value); setEditing(true);
          return;
        }
        setEditing(false); setSelected(position); rootRef.current?.focus();
      }}>
      <div ref={hostRef} className="absolute inset-0" data-testid="xlsx-layout-sheet" />
      {!ready && !error && <div role="status" className="absolute inset-0 flex items-center justify-center pointer-events-none">{t('원본 양식을 불러오는 중…', 'Loading original layout…')}</div>}
      {ready && frame && !error && <div className="absolute overflow-hidden pointer-events-none"
        style={{ left: frame.clipLeft, top: frame.clipTop, width: frame.clipWidth, height: frame.clipHeight }}>
        <div data-testid="xlsx-live-selection" className="absolute border-2 border-[var(--accent)] box-border"
          style={{ left: frame.left, top: frame.top, width: frame.width, height: frame.height }}>
          {editing && <input ref={inputRef} aria-label={t(`${sheet?.name}!${xlsxCellRef(selected)} 편집`, `Edit ${sheet?.name}!${xlsxCellRef(selected)}`)}
            data-testid="xlsx-live-cell-input" value={draft}
            className="absolute inset-0 w-full h-full min-w-0 px-1 bg-[var(--surface)] text-[var(--text-primary)] outline-none pointer-events-auto"
            style={{ fontWeight: sheet?.cells[cellKey(selected.row, selected.col)]?.style?.bold ? 'bold' : undefined }}
            onCompositionStart={() => { composingRef.current = true; }}
            onCompositionEnd={(event) => { composingRef.current = false; change(event.currentTarget.value, true); }}
            onChange={(event) => change(event.target.value)} onKeyDown={(event) => keyDown(event, true)}
            onBlur={() => { if (composingRef.current) { composingRef.current = false; change(draft, true); } setEditing(false); }} />}
        </div>
      </div>}
    </div>
  </div>;
}
