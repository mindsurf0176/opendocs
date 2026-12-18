import { t } from '../i18n';
import { Fragment, useEffect, useMemo, useRef, useState } from 'react';
import {
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  Plus,
  Trash2,
  FunctionSquare,
  Download,
  Undo2,
  Redo2,
  Combine,
  ArrowDownAZ,
  ArrowUpZA,
  Search,
  AlertTriangle,
  PanelTop,
  Eye,
  Edit3,
} from 'lucide-react';
import type {
  CellNumberFormat,
  DocumentFormat,
  SheetCell,
  SheetCellStyle,
  SheetMerge,
  WorkbookModel,
} from '../types/document';
import {
  parseCellRef,
  cellKey,
  colIndexToLetter,
  computeFillSeries,
  deleteSheetCol,
  deleteSheetRow,
  editSheetCell,
  evaluateCellValue,
  formatCellDisplay,
  insertSheetCol,
  insertSheetRow,
  inspectXlsxSaveStrategy,
  shiftFormulaRefs,
} from '../formats/spreadsheet';
import { highlightTarget, listenJump } from '../platform/documentJump';
import { spreadsheetFormCandidates, type FormCandidate } from '../platform/formCandidates';
import { loadDocViewState, saveDocViewState } from '../platform/docViewState';
import { SmartFormGenericModal } from './SmartFormGenericModal';
import { useUndoHistory } from '../hooks/useHistory';
import { FindBar } from '../components/FindBar';
import { XlsxWysiwygOverlay } from '../components/XlsxWysiwygOverlay';

interface SpreadsheetEditorProps {
  docId: string;
  resumeEnabled?: boolean;
  format: DocumentFormat;
  dirty: boolean;
  model: WorkbookModel;
  onChange: (next: WorkbookModel) => void;
  onSelectSheet: (index: number) => void;
  onExportFormat: (target: 'xlsx' | 'csv') => void;
  findOpen: boolean;
  onFindOpenChange: (open: boolean) => void;
}

const fillSwatches = () => [
  { label: t('없음', 'None'), hex: '' },
  { label: t('연회색', 'Light gray'), hex: '#F1F5F9' },
  { label: t('연파랑', 'Light blue'), hex: '#EFF6FF' },
  { label: t('연초록', 'Light green'), hex: '#ECFDF5' },
  { label: t('연노랑', 'Light yellow'), hex: '#FEF9C3' },
  { label: t('연분홍', 'Light pink'), hex: '#FFE4E6' },
];

const textColorSwatches = () => [
  { label: t('기본', 'Default'), hex: '' },
  { label: t('검정', 'Black'), hex: '#18181B' },
  { label: t('파랑', 'Blue'), hex: '#1D4ED8' },
  { label: t('초록', 'Green'), hex: '#059669' },
  { label: t('빨강', 'Red'), hex: '#DC2626' },
  { label: t('주황', 'Orange'), hex: '#D97706' },
];

export function SpreadsheetEditor({
  docId,
  resumeEnabled = true,
  format,
  model,
  onChange,
  onSelectSheet,
  onExportFormat,
  findOpen,
  onFindOpenChange,
}: SpreadsheetEditorProps) {
  const layoutBytes = format === 'xlsx' ? model.originalBytes : undefined;
  const savedView = useMemo(() => (resumeEnabled ? loadDocViewState(docId) : undefined), [docId, resumeEnabled]);
  const [layoutDocId, setLayoutDocId] = useState<string | null>(() => {
    if (format === 'xlsx' && Boolean(model.originalBytes)) {
      if (savedView?.viewMode === 'edit') return null;
      return docId;
    }
    return null;
  });
  const layoutActive = layoutDocId === docId && Boolean(layoutBytes) && !findOpen;
  const history = useUndoHistory(
    model,
    (next) => {
      const updated = { ...next, layoutLocked: model.layoutLocked, originalBytes: model.originalBytes,
        originalBaseline: model.originalBaseline, preservedFeatures: model.preservedFeatures };
      if (!model.layoutLocked || inspectXlsxSaveStrategy(updated).mode === 'in-place-xml') onChange(updated);
    },
    docId,
    true,
  );

  useEffect(() => {
    if (findOpen) setLayoutDocId(null);
  }, [findOpen]);
  const sheetIdx = Math.min(model.activeSheetIndex, Math.max(0, model.sheets.length - 1));
  const sheet = model.sheets[sheetIdx];

  const [selected, setSelected] = useState<{ row: number; col: number }>(() => savedView?.cell ?? { row: 0, col: 0 });
  const [rangeEnd, setRangeEnd] = useState<{ row: number; col: number }>(() => savedView?.rangeEnd ?? savedView?.cell ?? { row: 0, col: 0 });
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);
  const [renamingSheetIdx, setRenamingSheetIdx] = useState<number | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [fillPreview, setFillPreview] = useState<{
    sRow: number;
    eRow: number;
    sCol: number;
    eCol: number;
  } | null>(null);
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportH, setViewportH] = useState(600);
  const inlineInputRef = useRef<HTMLInputElement>(null);
  const renameInputRef = useRef<HTMLInputElement>(null);
  const gridScrollRef = useRef<HTMLDivElement>(null);
  const resizeRef = useRef<{ col: number; startX: number; origW: number } | null>(null);
  const internalClipboardRef = useRef<{
    plainTsv: string;
    originRow: number;
    originCol: number;
    items: Array<{ rOff: number; cOff: number; raw: string; style?: SheetCellStyle }>;
  } | null>(null);

  const pendingJumpRef = useRef<{ sheet?: number; cell?: string } | null>(null);

  const jumpToCellRef = (cellStr: string) => {
    if (!sheet) return;
    const ref = parseCellRef(cellStr.toUpperCase());
    if (!ref || ref.row < 0 || ref.col < 0 || ref.row >= sheet.rowCount || ref.col >= sheet.colCount) return;
    const region = document.querySelector('[data-testid="xlsx-layout-view"] [role="region"]');
    if (layoutActive && region) {
      region.dispatchEvent(new CustomEvent('opendocs:restore-cell', { detail: ref }));
      return;
    }
    setSelected(ref);
    setRangeEnd(ref);
    const grid = gridScrollRef.current;
    if (!grid) return;
    grid.scrollTop = Math.max(0, (ref.row - 3) * 32);
    setScrollTop(grid.scrollTop);
    requestAnimationFrame(() => {
      const el = grid.querySelector<HTMLElement>('td[data-row="' + ref.row + '"][data-col="' + ref.col + '"]');
      if (el?.isConnected) highlightTarget(el);
    });
  };

  useEffect(() => listenJump(({ sheet: targetSheet, cell }) => {
    if (editing) return;
    if (targetSheet && targetSheet >= 1 && targetSheet <= model.sheets.length && targetSheet - 1 !== sheetIdx) {
      pendingJumpRef.current = { sheet: targetSheet, cell };
      onSelectSheet(targetSheet - 1);
      return;
    }
    if (cell) jumpToCellRef(cell);
  }), [sheet, sheetIdx, model.sheets.length, editing, layoutActive, onSelectSheet]);

  useEffect(() => {
    const pending = pendingJumpRef.current;
    if (!pending) return;
    if (pending.sheet && pending.sheet - 1 !== sheetIdx) return;
    pendingJumpRef.current = null;
    if (pending.cell) {
      requestAnimationFrame(() => jumpToCellRef(pending.cell!));
    }
  }, [sheetIdx, sheet]);

  const initialRestoredRef = useRef(false);
  useEffect(() => {
    if (!resumeEnabled || initialRestoredRef.current) return;
    initialRestoredRef.current = true;
    if (savedView?.sheet !== undefined && savedView.sheet >= 0 && savedView.sheet < model.sheets.length && savedView.sheet !== sheetIdx) {
      onSelectSheet(savedView.sheet);
    }
    if (!layoutActive && gridScrollRef.current && (savedView?.scrollTop !== undefined || savedView?.scrollLeft !== undefined)) {
      const grid = gridScrollRef.current;
      requestAnimationFrame(() => {
        if (savedView.scrollTop !== undefined) {
          grid.scrollTop = savedView.scrollTop;
          setScrollTop(savedView.scrollTop);
        }
        if (savedView.scrollLeft !== undefined) grid.scrollLeft = savedView.scrollLeft;
      });
    }
  }, [resumeEnabled, savedView, layoutActive, model.sheets.length, sheetIdx, onSelectSheet]);

  useEffect(() => {
    if (!resumeEnabled) return;
    saveDocViewState(docId, {
      viewMode: layoutActive ? 'layout' : 'edit',
      sheet: sheetIdx,
      cell: selected,
      rangeEnd,
    });
  }, [docId, resumeEnabled, layoutActive, sheetIdx, selected, rangeEnd]);

  const spreadsheetFields = useMemo(() => spreadsheetFormCandidates(model), [model]);
  const applySpreadsheetFormUpdates = (updates: Array<{ field: FormCandidate; value: string }>) => {
    const nextSheets = model.sheets.map((s) => ({ ...s, cells: { ...s.cells } }));
    let changed = false;
    for (const { field, value } of updates) {
      const sIdx = (field.sheet ?? 1) - 1;
      const targetSheet = nextSheets[sIdx];
      if (!targetSheet || field.row < 0 || field.col < 0) continue;
      const before = targetSheet.cells[cellKey(field.row, field.col)]?.raw ?? '';
      if (value === before) continue;
      editSheetCell(targetSheet, field.row, field.col, value, before);
      changed = true;
    }
    if (changed) history.push({ ...model, sheets: nextSheets });
  };

  const selectedKey = cellKey(selected.row, selected.col);
  const selectedCell: SheetCell | undefined = sheet?.cells[selectedKey];
  const selectedRef = `${colIndexToLetter(selected.col)}${selected.row + 1}`;

  const selRect = {
    sRow: Math.min(selected.row, rangeEnd.row),
    eRow: Math.max(selected.row, rangeEnd.row),
    sCol: Math.min(selected.col, rangeEnd.col),
    eCol: Math.max(selected.col, rangeEnd.col),
  };

  useEffect(() => {
    if (!editing) {
      setDraft(selectedCell?.raw ?? '');
    }
  }, [selectedKey, selectedCell?.raw, editing, sheetIdx]);

  useEffect(() => {
    if (editing) {
      inlineInputRef.current?.focus();
    }
  }, [editing]);

  useEffect(() => {
    if (renamingSheetIdx !== null) {
      renameInputRef.current?.focus();
      renameInputRef.current?.select();
    }
  }, [renamingSheetIdx]);

  useEffect(() => {
    const el = gridScrollRef.current;
    if (!el) return;
    setViewportH(el.clientHeight || 600);
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => {
      setViewportH(el.clientHeight || 600);
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [sheetIdx, layoutActive]);

  // Precompute non-empty evaluated cell values once per sheet/workbook change
  const evaluatedMap = useMemo(() => {
    const map = new Map<string, string>();
    if (!sheet) return map;
    for (const k of Object.keys(sheet.cells)) {
      const [r, c] = k.split(':').map(Number);
      map.set(k, evaluateCellValue(sheet, r, c, new Set(), model));
    }
    return map;
  }, [sheet, model]);

  // Search matches across active sheet
  const searchMatches = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q || !sheet) return [];
    const hits: Array<{ row: number; col: number }> = [];
    for (let r = 0; r < sheet.rowCount; r++) {
      for (let c = 0; c < sheet.colCount; c++) {
        const k = cellKey(r, c);
        const raw = sheet.cells[k]?.raw ?? '';
        if (!raw) continue;
        const display = evaluatedMap.get(k) ?? raw;
        if (raw.toLowerCase().includes(q) || display.toLowerCase().includes(q)) {
          hits.push({ row: r, col: c });
        }
      }
    }
    return hits;
  }, [searchQuery, sheet, evaluatedMap]);

  useEffect(() => {
    setActiveMatchIdx(0);
    if (searchMatches[0]) {
      setSelected(searchMatches[0]);
      setRangeEnd(searchMatches[0]);
    }
  }, [searchQuery, searchMatches.length]);

  // Merge lookup maps for fast table rendering
  const mergeInfo = useMemo(() => {
    const origins = new Map<string, SheetMerge>();
    const covered = new Set<string>();
    for (const m of sheet?.merges ?? []) {
      origins.set(cellKey(m.sRow, m.sCol), m);
      for (let r = m.sRow; r <= m.eRow; r++) {
        for (let c = m.sCol; c <= m.eCol; c++) {
          if (r !== m.sRow || c !== m.sCol) covered.add(cellKey(r, c));
        }
      }
    }
    return { origins, covered };
  }, [sheet?.merges]);

  if (!sheet) return null;

  const updateSheet = (updater: (s: typeof sheet) => typeof sheet, recordHistory = true) => {
    const nextSheets = model.sheets.map((s, idx) => (idx === sheetIdx ? updater(s) : s));
    const nextModel = { ...model, sheets: nextSheets };
    if (recordHistory || model.layoutLocked) history.push(nextModel);
    else onChange(nextModel);
  };

  const commitCellValue = (row: number, col: number, rawValue: string) => {
    const key = cellKey(row, col);
    updateSheet((s) => {
      const existing = s.cells[key];
      const nextCells = { ...s.cells };
      if (!rawValue && !existing?.style) {
        delete nextCells[key];
      } else {
        nextCells[key] = { ...existing, raw: rawValue };
      }
      return { ...s, cells: nextCells };
    });
  };

  const toggleStyle = (patch: Partial<SheetCellStyle>) => {
    updateSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = selRect.sRow; r <= selRect.eRow; r++) {
        for (let c = selRect.sCol; c <= selRect.eCol; c++) {
          const k = cellKey(r, c);
          const existing = nextCells[k] ?? { raw: '' };
          const prevStyle = existing.style ?? {};
          const nextStyle: SheetCellStyle = { ...prevStyle, ...patch };
          if (patch.bg === '') delete nextStyle.bg;
          if (patch.color === '') delete nextStyle.color;
          if (patch.numFmt === 'general' || ('numFmt' in patch && patch.numFmt === undefined)) {
            delete nextStyle.numFmt;
          }
          nextCells[k] = { ...existing, style: nextStyle };
        }
      }
      return { ...s, cells: nextCells };
    });
  };

  const toggleMergeSelection = () => {
    const existingIdx = (sheet.merges ?? []).findIndex(
      (m) =>
        m.sRow <= selRect.eRow &&
        m.eRow >= selRect.sRow &&
        m.sCol <= selRect.eCol &&
        m.eCol >= selRect.sCol,
    );

    if (existingIdx >= 0) {
      // Unmerge any overlapping merge
      updateSheet((s) => ({
        ...s,
        merges: (s.merges ?? []).filter((_, idx) => idx !== existingIdx),
      }));
      return;
    }

    if (selRect.sRow === selRect.eRow && selRect.sCol === selRect.eCol) return;
    updateSheet((s) => ({
      ...s,
      merges: [...(s.merges ?? []), { ...selRect }],
    }));
  };

  const sortActiveColumn = (asc: boolean) => {
    const col = selected.col;
    // Detect if row 0 is a header row (non-empty text & bold, or row 1 has data)
    const startRow = sheet.cells[cellKey(0, col)]?.style?.bold ? 1 : 0;
    let lastDataRow = startRow - 1;
    for (const [k, c] of Object.entries(sheet.cells)) {
      if (!c.raw) continue;
      const r = Number(k.split(':')[0]);
      if (r >= startRow && r > lastDataRow) lastDataRow = r;
    }
    if (lastDataRow <= startRow) return;

    const rowIndices = Array.from({ length: lastDataRow - startRow + 1 }, (_, i) => startRow + i);
    rowIndices.sort((ra, rb) => {
      const va = evaluateCellValue(sheet, ra, col, new Set(), model);
      const vb = evaluateCellValue(sheet, rb, col, new Set(), model);
      const na = Number(va);
      const nb = Number(vb);
      if (va !== '' && vb !== '' && !Number.isNaN(na) && !Number.isNaN(nb)) {
        return asc ? na - nb : nb - na;
      }
      return asc ? va.localeCompare(vb, 'ko') : vb.localeCompare(va, 'ko');
    });

    updateSheet((s) => {
      const nextCells: Record<string, SheetCell> = {};
      for (const [k, cell] of Object.entries(s.cells)) {
        const r = Number(k.split(':')[0]);
        if (r < startRow || r > lastDataRow) nextCells[k] = cell;
      }
      rowIndices.forEach((oldRow, offset) => {
        const targetRow = startRow + offset;
        for (let c = 0; c < s.colCount; c++) {
          const oldCell = s.cells[cellKey(oldRow, c)];
          if (oldCell) nextCells[cellKey(targetRow, c)] = oldCell;
        }
      });
      return { ...s, cells: nextCells };
    });
  };

  const moveSelection = (dr: number, dc: number, extend = false) => {
    const base = extend ? rangeEnd : selected;
    const next = {
      row: Math.max(0, Math.min(sheet.rowCount - 1, base.row + dr)),
      col: Math.max(0, Math.min(sheet.colCount - 1, base.col + dc)),
    };
    if (extend) {
      setRangeEnd(next);
    } else {
      setSelected(next);
      setRangeEnd(next);
    }
  };

  const handleCopy = (e: React.ClipboardEvent) => {
    if (editing) return;
    const rows: string[] = [];
    const items: Array<{ rOff: number; cOff: number; raw: string; style?: SheetCellStyle }> = [];
    for (let r = selRect.sRow; r <= selRect.eRow; r++) {
      const cols: string[] = [];
      for (let c = selRect.sCol; c <= selRect.eCol; c++) {
        const k = cellKey(r, c);
        const cell = sheet.cells[k];
        const evaluated = evaluatedMap.get(k) ?? cell?.raw ?? '';
        cols.push(evaluated);
        items.push({
          rOff: r - selRect.sRow,
          cOff: c - selRect.sCol,
          raw: cell?.raw ?? '',
          style: cell?.style ? { ...cell.style } : undefined,
        });
      }
      rows.push(cols.join('\t'));
    }
    const plainTsv = rows.join('\n');
    e.clipboardData.setData('text/plain', plainTsv);
    e.preventDefault();
    internalClipboardRef.current = {
      plainTsv,
      originRow: selRect.sRow,
      originCol: selRect.sCol,
      items,
    };
  };

  const handlePaste = (e: React.ClipboardEvent) => {
    if (editing) return;
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();

    const clip = internalClipboardRef.current;
    if (clip && clip.plainTsv === text.replace(/\r\n/g, '\n')) {
      const dRow = selected.row - clip.originRow;
      const dCol = selected.col - clip.originCol;
      updateSheet((s) => {
        const nextCells = { ...s.cells };
        let maxR = s.rowCount;
        let maxC = s.colCount;
        for (const item of clip.items) {
          const r = selected.row + item.rOff;
          const c = selected.col + item.cOff;
          if (r + 1 > maxR) maxR = r + 5;
          if (c + 1 > maxC) maxC = c + 2;
          const shiftedRaw = shiftFormulaRefs(item.raw, dRow, dCol);
          const style = model.layoutLocked ? s.cells[cellKey(r, c)]?.style : item.style;
          if (!shiftedRaw && !style) {
            delete nextCells[cellKey(r, c)];
          } else {
            nextCells[cellKey(r, c)] = {
              raw: shiftedRaw,
              style: style ? { ...style } : undefined,
            };
          }
        }
        return { ...s, cells: nextCells, rowCount: maxR, colCount: maxC };
      });
      return;
    }

    const lines = text.replace(/\r\n/g, '\n').split('\n');
    updateSheet((s) => {
      const nextCells = { ...s.cells };
      let maxR = s.rowCount;
      let maxC = s.colCount;
      lines.forEach((line, rOff) => {
        const cols = line.split('\t');
        cols.forEach((val, cOff) => {
          const r = selected.row + rOff;
          const c = selected.col + cOff;
          if (r + 1 > maxR) maxR = r + 5;
          if (c + 1 > maxC) maxC = c + 2;
          nextCells[cellKey(r, c)] = { ...nextCells[cellKey(r, c)], raw: val };
        });
      });
      return { ...s, cells: nextCells, rowCount: maxR, colCount: maxC };
    });
  };

  const applyFillExtend = (target: { sRow: number; eRow: number; sCol: number; eCol: number }) => {
    const downCount = Math.max(0, target.eRow - selRect.eRow);
    const upCount = Math.max(0, selRect.sRow - target.sRow);
    const rightCount = Math.max(0, target.eCol - selRect.eCol);
    const leftCount = Math.max(0, selRect.sCol - target.sCol);
    if (downCount === 0 && upCount === 0 && rightCount === 0 && leftCount === 0) return;

    updateSheet((s) => {
      const nextCells = { ...s.cells };
      if (downCount > 0 || upCount > 0) {
        for (let c = selRect.sCol; c <= selRect.eCol; c++) {
          const srcRows = Array.from(
            { length: selRect.eRow - selRect.sRow + 1 },
            (_, idx) => selRect.sRow + idx,
          );
          const srcCells = srcRows.map((sr) => s.cells[cellKey(sr, c)]);
          const hasFormula = srcCells.some((cell) => cell?.raw.trim().startsWith('='));
          if (downCount > 0) {
            const series = hasFormula
              ? []
              : computeFillSeries(
                  srcCells.map((cell) => cell?.raw ?? ''),
                  downCount,
                );
            for (let i = 0; i < downCount; i++) {
              const destR = selRect.eRow + 1 + i;
              const srcIdx = i % srcRows.length;
              const srcCell = srcCells[srcIdx];
              const nextRaw = hasFormula
                ? shiftFormulaRefs(srcCell?.raw ?? '', destR - srcRows[srcIdx], 0)
                : series[i] ?? '';
              nextCells[cellKey(destR, c)] = {
                raw: nextRaw,
                style: model.layoutLocked ? s.cells[cellKey(destR, c)]?.style : srcCell?.style && { ...srcCell.style },
              };
            }
          }
          if (upCount > 0) {
            const revRaws = [...srcCells].reverse().map((cell) => cell?.raw ?? '');
            const revNums = revRaws.map((v) =>
              v.trim() && !v.trim().startsWith('=') ? Number(v) : Number.NaN,
            );
            const useSeries =
              !hasFormula &&
              revNums.length >= 2 &&
              revNums.every((n) => Number.isFinite(n));
            const series = useSeries ? computeFillSeries(revRaws, upCount) : [];
            for (let i = 0; i < upCount; i++) {
              const destR = selRect.sRow - 1 - i;
              const srcIdx = srcRows.length - 1 - (i % srcRows.length);
              const srcCell = srcCells[srcIdx];
              const nextRaw = hasFormula
                ? shiftFormulaRefs(srcCell?.raw ?? '', destR - srcRows[srcIdx], 0)
                : useSeries
                  ? series[i] ?? ''
                  : srcCell?.raw ?? '';
              nextCells[cellKey(destR, c)] = {
                raw: nextRaw,
                style: model.layoutLocked ? s.cells[cellKey(destR, c)]?.style : srcCell?.style && { ...srcCell.style },
              };
            }
          }
        }
      } else {
        for (let r = selRect.sRow; r <= selRect.eRow; r++) {
          const srcCols = Array.from(
            { length: selRect.eCol - selRect.sCol + 1 },
            (_, idx) => selRect.sCol + idx,
          );
          const srcCells = srcCols.map((sc) => s.cells[cellKey(r, sc)]);
          const hasFormula = srcCells.some((cell) => cell?.raw.trim().startsWith('='));
          if (rightCount > 0) {
            const series = hasFormula
              ? []
              : computeFillSeries(
                  srcCells.map((cell) => cell?.raw ?? ''),
                  rightCount,
                );
            for (let i = 0; i < rightCount; i++) {
              const destC = selRect.eCol + 1 + i;
              const srcIdx = i % srcCols.length;
              const srcCell = srcCells[srcIdx];
              const nextRaw = hasFormula
                ? shiftFormulaRefs(srcCell?.raw ?? '', 0, destC - srcCols[srcIdx])
                : series[i] ?? '';
              nextCells[cellKey(r, destC)] = {
                raw: nextRaw,
                style: model.layoutLocked ? s.cells[cellKey(r, destC)]?.style : srcCell?.style && { ...srcCell.style },
              };
            }
          }
          if (leftCount > 0) {
            for (let i = 0; i < leftCount; i++) {
              const destC = selRect.sCol - 1 - i;
              const srcIdx = srcCols.length - 1 - (i % srcCols.length);
              const srcCell = srcCells[srcIdx];
              const nextRaw = hasFormula
                ? shiftFormulaRefs(srcCell?.raw ?? '', 0, destC - srcCols[srcIdx])
                : srcCell?.raw ?? '';
              nextCells[cellKey(r, destC)] = {
                raw: nextRaw,
                style: model.layoutLocked ? s.cells[cellKey(r, destC)]?.style : srcCell?.style && { ...srcCell.style },
              };
            }
          }
        }
      }
      return { ...s, cells: nextCells };
    });
    setSelected({ row: target.sRow, col: target.sCol });
    setRangeEnd({ row: target.eRow, col: target.eCol });
  };

  const startFillDrag = (e: React.PointerEvent) => {
    e.stopPropagation();
    e.preventDefault();
    let latestPreview: { sRow: number; eRow: number; sCol: number; eCol: number } | null = null;

    const onMove = (ev: PointerEvent) => {
      const td = document
        .elementFromPoint(ev.clientX, ev.clientY)
        ?.closest('td[data-row][data-col]') as HTMLElement | null;
      if (!td) return;
      const r = Number(td.dataset.row);
      const c = Number(td.dataset.col);
      if (Number.isNaN(r) || Number.isNaN(c)) return;
      const dv = r > selRect.eRow ? r - selRect.eRow : r < selRect.sRow ? selRect.sRow - r : 0;
      const dh = c > selRect.eCol ? c - selRect.eCol : c < selRect.sCol ? selRect.sCol - c : 0;
      if (dv === 0 && dh === 0) {
        latestPreview = null;
        setFillPreview(null);
        return;
      }
      if (dv >= dh) {
        latestPreview = {
          sRow: Math.min(selRect.sRow, r),
          eRow: Math.max(selRect.eRow, r),
          sCol: selRect.sCol,
          eCol: selRect.eCol,
        };
      } else {
        latestPreview = {
          sRow: selRect.sRow,
          eRow: selRect.eRow,
          sCol: Math.min(selRect.sCol, c),
          eCol: Math.max(selRect.eCol, c),
        };
      }
      setFillPreview(latestPreview);
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      if (latestPreview) applyFillExtend(latestPreview);
      setFillPreview(null);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const handleCellKeyDown = (e: React.KeyboardEvent) => {
    if (editing) {
      if (e.key === 'Enter') {
        e.preventDefault();
        commitCellValue(selected.row, selected.col, draft);
        setEditing(false);
        moveSelection(1, 0);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        commitCellValue(selected.row, selected.col, draft);
        setEditing(false);
        moveSelection(0, e.shiftKey ? -1 : 1);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        setDraft(selectedCell?.raw ?? '');
        setEditing(false);
      }
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      moveSelection(1, 0, e.shiftKey);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      moveSelection(-1, 0, e.shiftKey);
    } else if (e.key === 'ArrowRight' || e.key === 'Tab') {
      e.preventDefault();
      moveSelection(0, 1, e.shiftKey && e.key !== 'Tab');
    } else if (e.key === 'ArrowLeft') {
      e.preventDefault();
      moveSelection(0, -1, e.shiftKey);
    } else if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      setEditing(true);
    } else if (e.key === 'Backspace' || e.key === 'Delete') {
      e.preventDefault();
      updateSheet((s) => {
        const nextCells = { ...s.cells };
        for (let r = selRect.sRow; r <= selRect.eRow; r++) {
          for (let c = selRect.sCol; c <= selRect.eCol; c++) {
            const k = cellKey(r, c);
            if (nextCells[k]?.style) nextCells[k] = { ...nextCells[k], raw: '' };
            else delete nextCells[k];
          }
        }
        return { ...s, cells: nextCells };
      });
    } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
      setDraft(e.key);
      setEditing(true);
    }
  };

  const startColResize = (e: React.PointerEvent, colIdx: number) => {
    e.stopPropagation();
    if (model.layoutLocked) return;
    const origW = sheet.colWidths?.[colIdx] ?? 120;
    resizeRef.current = { col: colIdx, startX: e.clientX, origW };
    const onMove = (ev: PointerEvent) => {
      if (!resizeRef.current) return;
      const nextW = Math.max(56, Math.min(480, resizeRef.current.origW + (ev.clientX - resizeRef.current.startX)));
      updateSheet(
        (s) => ({
          ...s,
          colWidths: { ...s.colWidths, [resizeRef.current!.col]: Math.round(nextW) },
        }),
        false,
      );
    };
    const onUp = () => {
      resizeRef.current = null;
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const addSheet = () => {
    const num = model.sheets.length + 1;
    const nextSheets = [
      ...model.sheets,
      {
        id: `sheet-${Date.now().toString(36)}`,
        name: `Sheet${num}`,
        cells: {},
        rowCount: 30,
        colCount: 12,
        merges: [],
      },
    ];
    history.push({ ...model, sheets: nextSheets, activeSheetIndex: nextSheets.length - 1 });
    setSelected({ row: 0, col: 0 });
    setRangeEnd({ row: 0, col: 0 });
  };

  const removeActiveSheet = () => {
    if (model.sheets.length <= 1) return;
    const nextSheets = model.sheets.filter((_, idx) => idx !== sheetIdx);
    history.push({
      ...model,
      sheets: nextSheets,
      activeSheetIndex: Math.max(0, sheetIdx - 1),
    });
  };

  const handleReplaceInSheet = (replacement: string, all: boolean) => {
    const q = searchQuery.trim();
    if (!q || searchMatches.length === 0) return;
    const targets = all ? searchMatches : [searchMatches[activeMatchIdx] ?? searchMatches[0]];
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    updateSheet((s) => {
      const nextCells = { ...s.cells };
      for (const pos of targets) {
        const k = cellKey(pos.row, pos.col);
        const existing = nextCells[k];
        if (existing) {
          nextCells[k] = { ...existing, raw: existing.raw.replace(regex, replacement) };
        }
      }
      return { ...s, cells: nextCells };
    });
  };

  const commitSheetRename = (idx: number) => {
    const trimmed = renameDraft.trim();
    const orig = model.sheets[idx]?.name ?? '';
    setRenamingSheetIdx(null);
    if (!trimmed || trimmed === orig) return;
    const duplicate = model.sheets.some(
      (s, i) => i !== idx && s.name.toLowerCase() === trimmed.toLowerCase(),
    );
    if (duplicate) return;
    const nextSheets = model.sheets.map((s, i) => (i === idx ? { ...s, name: trimmed } : s));
    history.push({ ...model, sheets: nextSheets });
  };

  const selectedEvaluated =
    evaluatedMap.get(selectedKey) ??
    evaluateCellValue(sheet, selected.row, selected.col, new Set(), model);
  const selectedFormatted = formatCellDisplay(selectedEvaluated, selectedCell?.style?.numFmt);
  const saveStrategy = useMemo(() => inspectXlsxSaveStrategy(model), [model]);
  const hasRangeOrMerge =
    selRect.sRow !== selRect.eRow ||
    selRect.sCol !== selRect.eCol ||
    (sheet.merges ?? []).some(
      (m) =>
        m.sRow <= selRect.eRow &&
        m.eRow >= selRect.sRow &&
        m.sCol <= selRect.eCol &&
        m.eCol >= selRect.sCol,
    );

  // Row virtualization only engages for sheets with > 80 rows
  const ROW_HEIGHT = 32;
  const OVERSCAN = 12;
  const useVirtual = sheet.rowCount > 80;
  const bodyMinRow = sheet.freezeTopRow ? 1 : 0;
  const visStart = useVirtual
    ? Math.max(bodyMinRow, Math.floor(scrollTop / ROW_HEIGHT) - OVERSCAN)
    : bodyMinRow;
  const visEnd = useVirtual
    ? Math.min(sheet.rowCount - 1, Math.ceil((scrollTop + viewportH) / ROW_HEIGHT) + OVERSCAN)
    : sheet.rowCount - 1;
  const visibleRows: number[] = [];
  if (sheet.freezeTopRow && sheet.rowCount > 0) visibleRows.push(0);
  for (let r = visStart; r <= visEnd; r++) visibleRows.push(r);
  const topSpacerH = useVirtual ? Math.max(0, visStart - bodyMinRow) * ROW_HEIGHT : 0;
  const bottomSpacerH = useVirtual ? Math.max(0, sheet.rowCount - 1 - visEnd) * ROW_HEIGHT : 0;

  const switchToEdit = () => setLayoutDocId(null);
  const switchToLayout = () => {
    setLayoutDocId(docId);
    setSearchQuery('');
    setEditing(false);
    setRenamingSheetIdx(null);
    setScrollTop(0);
    onFindOpenChange(false);
  };
  const modeSwitcher = !layoutActive && layoutBytes ? (
    <button
      type="button"
      aria-pressed={false}
      data-testid="xlsx-mode-layout"
      className="toolbar-btn shrink-0"
      onClick={switchToLayout}
      title={t('원본 양식으로 돌아가기', 'Return to original layout')}
    >
      <Eye className="w-3.5 h-3.5" /> {t('← 원본 양식', '← Original layout')}
    </button>
  ) : null;

  if (layoutActive && layoutBytes) {
    return (
      <div
        className="flex flex-col h-full min-h-0 min-w-0 bg-[var(--surface)]"
        onKeyDown={(event) => {
          const target = event.target as HTMLElement | null;
          const tag = target?.tagName;
          if (tag === 'INPUT' || tag === 'TEXTAREA') return;
          if ((event.metaKey || event.ctrlKey) && !event.altKey) {
            const key = event.key.toLowerCase();
            if (key === 'z' || key === 'y') {
              event.preventDefault();
              event.stopPropagation();
              if (key === 'y' || event.shiftKey) history.redo();
              else history.undo();
            }
          }
        }}
      >
        <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] overflow-x-auto shrink-0">
          <button
            type="button"
            onClick={history.undo}
            disabled={!history.canUndo}
            className="toolbar-icon-btn disabled:opacity-35"
            title={t('실행 취소 (Cmd/Ctrl+Z)', 'Undo (Cmd/Ctrl+Z)')}
            aria-label={t('실행 취소', 'Undo')}
          >
            <Undo2 className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={history.redo}
            disabled={!history.canRedo}
            className="toolbar-icon-btn disabled:opacity-35"
            title={t('다시 실행 (Cmd/Ctrl+Shift+Z)', 'Redo (Cmd/Ctrl+Shift+Z)')}
            aria-label={t('다시 실행', 'Redo')}
          >
            <Redo2 className="w-4 h-4" />
          </button>

          {saveStrategy.mode === 'in-place-xml' && (
            <>
              <div className="toolbar-divider" />
              <span className="inline-flex items-center px-2 py-0.5 rounded bg-emerald-50 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800 text-[11px] font-medium shrink-0">
                {t('원본 양식 편집', 'Edit original layout')}
              </span>
            </>
          )}

          <div className="flex-1" />

          {spreadsheetFields.length > 0 && (
            <SmartFormGenericModal
              fields={spreadsheetFields}
              onApply={applySpreadsheetFormUpdates}
              onJump={(f) => {
                if (f.sheet && f.sheet - 1 !== sheetIdx) onSelectSheet(f.sheet - 1);
                if (f.cell) requestAnimationFrame(() => jumpToCellRef(f.cell!));
              }}
            />
          )}

          <button
            type="button"
            aria-pressed={false}
            data-testid="xlsx-mode-edit"
            onClick={switchToEdit}
            className="toolbar-btn shrink-0"
            title={t('셀 서식·병합·행/열 삽입·틀 고정 편집', 'Format cells, merge, insert rows or columns and freeze panes')}
          >
            <Edit3 className="w-3.5 h-3.5" />
            <span>{t('서식·구조 편집', 'Format & structure')}</span>
          </button>
          <button
            type="button"
            onClick={() => onFindOpenChange(!findOpen)}
            className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
            title={t('찾기/바꾸기 (Cmd/Ctrl+F)', 'Find and replace (Cmd/Ctrl+F)')}
            aria-label={t('찾기', 'Find')}
          >
            <Search className="w-4 h-4" />
          </button>
          <button
            type="button"
            onClick={() => onExportFormat('xlsx')}
            className="toolbar-btn text-[11px] shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
            <span>XLSX</span>
          </button>
          <button
            type="button"
            onClick={() => onExportFormat('csv')}
            className="toolbar-btn text-[11px] shrink-0"
          >
            <Download className="w-3.5 h-3.5" />
            <span>CSV</span>
          </button>
        </div>
        <XlsxWysiwygOverlay
          key={docId}
          model={model}
          onChange={history.push}
          onSelectSheet={(name) => onSelectSheet(model.sheets.findIndex((item) => item.name === name))}
          onSwitchToEdit={switchToEdit}
        />
      </div>
    );
  }

  return (
    <div className="flex flex-col h-full min-h-0 bg-[var(--surface)] relative">
      <FindBar
        open={findOpen}
        onClose={() => {
          onFindOpenChange(false);
          setSearchQuery('');
        }}
        query={searchQuery}
        onQueryChange={setSearchQuery}
        matchCount={searchMatches.length}
        activeMatchIndex={activeMatchIdx}
        onPrev={() => {
          if (searchMatches.length === 0) return;
          const next = (activeMatchIdx - 1 + searchMatches.length) % searchMatches.length;
          setActiveMatchIdx(next);
          setSelected(searchMatches[next]);
          setRangeEnd(searchMatches[next]);
        }}
        onNext={() => {
          if (searchMatches.length === 0) return;
          const next = (activeMatchIdx + 1) % searchMatches.length;
          setActiveMatchIdx(next);
          setSelected(searchMatches[next]);
          setRangeEnd(searchMatches[next]);
        }}
        supportsReplace
        onReplace={(r) => handleReplaceInSheet(r, false)}
        onReplaceAll={(r) => handleReplaceInSheet(r, true)}
      />

      {/* Formatting toolbar */}
      <div className="editor-subbar flex items-center gap-1.5 px-3 py-1.5 border-b border-[var(--border)] overflow-x-auto shrink-0">
        {modeSwitcher}
        {modeSwitcher && <div className="toolbar-divider" />}
        <button
          type="button"
          onClick={history.undo}
          disabled={!history.canUndo}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('실행 취소 (Cmd/Ctrl+Z)', 'Undo (Cmd/Ctrl+Z)')}
          aria-label={t('실행 취소', 'Undo')}
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={history.redo}
          disabled={!history.canRedo}
          className="toolbar-icon-btn disabled:opacity-35"
          title={t('다시 실행 (Cmd/Ctrl+Shift+Z)', 'Redo (Cmd/Ctrl+Shift+Z)')}
          aria-label={t('다시 실행', 'Redo')}
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        {model.layoutLocked && (
          <span role="status" className="text-xs text-[var(--text-secondary)]">
            {t('셀 서식이나 시트 구조를 바꾸려면 원본 고정을 해제하세요.', 'Unlock the original layout to change formatting or sheet structure.')}
          </span>
        )}
        <fieldset disabled={model.layoutLocked} className="contents disabled:hidden">
        <button
          type="button"
          onClick={() => toggleStyle({ bold: !selectedCell?.style?.bold })}
          className={`toolbar-icon-btn ${selectedCell?.style?.bold ? 'active' : ''}`}
          title={t('굵게', 'Bold')}
          aria-label={t('굵게', 'Bold')}
        >
          <Bold className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => toggleStyle({ italic: !selectedCell?.style?.italic })}
          className={`toolbar-icon-btn ${selectedCell?.style?.italic ? 'active' : ''}`}
          title={t('기울임', 'Italic')}
          aria-label={t('기울임', 'Italic')}
        >
          <Italic className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => toggleStyle({ align: 'left' })}
          className={`toolbar-icon-btn ${selectedCell?.style?.align === 'left' ? 'active' : ''}`}
          title={t('왼쪽 정렬', 'Align left')}
          aria-label={t('왼쪽 정렬', 'Align left')}
        >
          <AlignLeft className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => toggleStyle({ align: 'center' })}
          className={`toolbar-icon-btn ${selectedCell?.style?.align === 'center' ? 'active' : ''}`}
          title={t('가운데 정렬', 'Center')}
          aria-label={t('가운데 정렬', 'Center')}
        >
          <AlignCenter className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => toggleStyle({ align: 'right' })}
          className={`toolbar-icon-btn ${selectedCell?.style?.align === 'right' ? 'active' : ''}`}
          title={t('오른쪽 정렬', 'Align right')}
          aria-label={t('오른쪽 정렬', 'Align right')}
        >
          <AlignRight className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <div className="flex items-center gap-1" title={t('글자 색', 'Text color')}>
          {textColorSwatches().map((sw) => (
            <button
              key={`fg-${sw.hex}`}
              type="button"
              onClick={() => toggleStyle({ color: sw.hex })}
              className="w-4 h-4 rounded-full border border-black/20 shrink-0 flex items-center justify-center text-[9px] font-bold"
              style={{
                backgroundColor: sw.hex || '#ffffff',
                color: sw.hex ? '#ffffff' : '#18181B',
              }}
              title={t(`글자 색: ${sw.label}`, `Text color: ${sw.label}`)}
              aria-label={t(`글자 색 ${sw.label}`, `Text color ${sw.label}`)}
            >
              {sw.hex ? '' : 'A'}
            </button>
          ))}
        </div>

        <div className="toolbar-divider" />

        <div className="flex items-center gap-1" title={t('셀 배경색', 'Cell fill')}>
          {fillSwatches().map((sw) => (
            <button
              key={`bg-${sw.hex}`}
              type="button"
              onClick={() => toggleStyle({ bg: sw.hex })}
              className="w-4 h-4 rounded border border-black/20 shrink-0"
              style={{ backgroundColor: sw.hex || '#ffffff' }}
              title={t(`배경: ${sw.label}`, `Fill: ${sw.label}`)}
              aria-label={t(`배경 ${sw.label}`, `Fill ${sw.label}`)}
            />
          ))}
        </div>

        <div className="toolbar-divider" />

        <select
          aria-label={t('숫자 서식', 'Number format')}
          data-testid="sheet-numfmt-select"
          value={selectedCell?.style?.numFmt ?? 'general'}
          onChange={(e) => {
            const val = e.target.value as CellNumberFormat;
            toggleStyle({ numFmt: val === 'general' ? undefined : val });
          }}
          className="h-7 px-1.5 text-xs rounded border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] outline-none shrink-0"
          title={t('숫자 서식', 'Number format')}
        >
          <option value="general">{t('일반', 'General')}</option>
          <option value="number">{t('천단위 (1,234)', 'Thousands (1,234)')}</option>
          <option value="currency_krw">{t('원화 (₩1,234)', 'Won (₩1,234)')}</option>
          <option value="currency_usd">{t('달러 ($1,234.00)', 'Dollar ($1,234.00)')}</option>
          <option value="percent">{t('백분율 (12.3%)', 'Percent (12.3%)')}</option>
        </select>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={toggleMergeSelection}
          disabled={!hasRangeOrMerge}
          className="toolbar-btn disabled:opacity-40"
          title={t('선택 범위 셀 병합 또는 해제 (Shift+클릭으로 범위 선택)', 'Merge or unmerge cells (Shift+click to select a range)')}
        >
          <Combine className="w-3.5 h-3.5" />
          <span className="hidden md:inline">{t('셀 병합', 'Merge cells')}</span>
        </button>
        <button
          type="button"
          onClick={() => sortActiveColumn(true)}
          className="toolbar-icon-btn"
          title={t('현재 열 오름차순 정렬', 'Sort column ascending')}
          aria-label={t('오름차순 정렬', 'Sort ascending')}
        >
          <ArrowDownAZ className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => sortActiveColumn(false)}
          className="toolbar-icon-btn"
          title={t('현재 열 내림차순 정렬', 'Sort column descending')}
          aria-label={t('내림차순 정렬', 'Sort descending')}
        >
          <ArrowUpZA className="w-4 h-4" />
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => updateSheet((s) => insertSheetRow(s, selected.row))}
          className="toolbar-btn"
          title={t('선택한 행 위에 빈 행 삽입', 'Insert a blank row above')}
        >
          <span>{t('행 삽입', 'Insert row')}</span>
        </button>
        <button
          type="button"
          onClick={() => {
            const nextRowCount = Math.max(1, sheet.rowCount - 1);
            updateSheet((s) => deleteSheetRow(s, selected.row));
            setSelected((p) => ({ ...p, row: Math.min(p.row, nextRowCount - 1) }));
            setRangeEnd((p) => ({ ...p, row: Math.min(p.row, nextRowCount - 1) }));
          }}
          disabled={sheet.rowCount <= 1}
          className="toolbar-btn text-rose-600 disabled:opacity-35"
          title={t('선택한 행 삭제', 'Delete selected row')}
        >
          <span>{t('행 삭제', 'Delete row')}</span>
        </button>
        <button
          type="button"
          onClick={() => updateSheet((s) => insertSheetCol(s, selected.col))}
          className="toolbar-btn"
          title={t('선택한 열 왼쪽에 빈 열 삽입', 'Insert a blank column to the left')}
        >
          <span>{t('열 삽입', 'Insert column')}</span>
        </button>
        <button
          type="button"
          onClick={() => {
            const nextColCount = Math.max(1, sheet.colCount - 1);
            updateSheet((s) => deleteSheetCol(s, selected.col));
            setSelected((p) => ({ ...p, col: Math.min(p.col, nextColCount - 1) }));
            setRangeEnd((p) => ({ ...p, col: Math.min(p.col, nextColCount - 1) }));
          }}
          disabled={sheet.colCount <= 1}
          className="toolbar-btn text-rose-600 disabled:opacity-35"
          title={t('선택한 열 삭제', 'Delete selected column')}
        >
          <span>{t('열 삭제', 'Delete column')}</span>
        </button>
        <button
          type="button"
          data-testid="sheet-freeze-toggle"
          onClick={() => updateSheet((s) => ({ ...s, freezeTopRow: !s.freezeTopRow }))}
          className={`toolbar-btn ${sheet.freezeTopRow ? 'bg-blue-50 dark:bg-blue-950/40 text-[var(--accent)] border border-[var(--accent)]/40' : ''}`}
          title={t('첫 행 틀 고정', 'Freeze top row')}
        >
          <PanelTop className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">{t('첫 행 고정', 'Freeze top row')}</span>
        </button>

        <div className="toolbar-divider" />

        <button
          type="button"
          onClick={() => updateSheet((s) => ({ ...s, rowCount: s.rowCount + 10 }))}
          className="toolbar-btn"
        >
          <Plus className="w-3.5 h-3.5" />
          <span>{t('행 +10', '+10 rows')}</span>
        </button>
        <button
          type="button"
          onClick={() => updateSheet((s) => ({ ...s, colCount: s.colCount + 4 }))}
          className="toolbar-btn"
        >
          <Plus className="w-3.5 h-3.5" />
          <span>{t('열 +4', '+4 columns')}</span>
        </button>
        </fieldset>

        <div className="flex-1" />

        {spreadsheetFields.length > 0 && (
          <SmartFormGenericModal
            fields={spreadsheetFields}
            onApply={applySpreadsheetFormUpdates}
            onJump={(f) => {
              if (f.sheet && f.sheet - 1 !== sheetIdx) onSelectSheet(f.sheet - 1);
              if (f.cell) requestAnimationFrame(() => jumpToCellRef(f.cell!));
            }}
          />
        )}

        <button
          type="button"
          onClick={() => onFindOpenChange(!findOpen)}
          className={`toolbar-icon-btn ${findOpen ? 'active' : ''}`}
          title={t('찾기/바꾸기 (Cmd/Ctrl+F)', 'Find and replace (Cmd/Ctrl+F)')}
          aria-label={t('찾기', 'Find')}
        >
          <Search className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => onExportFormat('xlsx')}
          className="toolbar-btn text-[11px]"
        >
          <Download className="w-3.5 h-3.5" />
          <span>XLSX</span>
        </button>
        <button
          type="button"
          onClick={() => onExportFormat('csv')}
          className="toolbar-btn text-[11px]"
        >
          <Download className="w-3.5 h-3.5" />
          <span>CSV</span>
        </button>
      </div>

      {/* Formula Bar */}
      <div className="flex items-center gap-2 px-3 py-1.5 border-b border-[var(--border)] bg-[var(--surface-muted)] shrink-0">
        <span className="min-w-12 text-center font-mono text-xs font-semibold px-1.5 py-1 rounded bg-[var(--surface)] border border-[var(--border)] tabular-nums">
          {selRect.sRow !== selRect.eRow || selRect.sCol !== selRect.eCol
            ? `${colIndexToLetter(selRect.sCol)}${selRect.sRow + 1}:${colIndexToLetter(selRect.eCol)}${selRect.eRow + 1}`
            : selectedRef}
        </span>
        <FunctionSquare className="w-4 h-4 text-[var(--text-secondary)] shrink-0" />
        <input
          type="text"
          value={draft}
          onChange={(e) => {
            setDraft(e.target.value);
            commitCellValue(selected.row, selected.col, e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitCellValue(selected.row, selected.col, draft);
              moveSelection(1, 0);
            }
          }}
          placeholder={t('값 또는 수식 입력 (예: =SUM(B2:B5), =VLOOKUP(...), =SUMIF(...))…', 'Enter a value or formula (e.g. =SUM(B2:B5), =VLOOKUP(...), =SUMIF(...))…')}
          className="flex-1 h-7 px-2.5 text-sm font-mono rounded border border-[var(--border)] bg-[var(--surface)] text-[var(--text-primary)] focus:outline-none focus:border-[var(--accent)]"
        />
        {selectedCell?.raw.startsWith('=') && (
          <span className="hidden sm:inline text-xs font-mono text-emerald-700 dark:text-emerald-400 tabular-nums shrink-0">
            = {selectedFormatted}
          </span>
        )}
      </div>

      {/* Format-loss warning banner for unsupported edits on formatted XLSX */}
      {model.originalBytes && saveStrategy.mode === 'model-rebuild' && (
        <div
          role="alert"
          className="flex items-start gap-2 px-3 py-2 text-xs bg-amber-50 dark:bg-amber-950/40 border-b border-amber-300 dark:border-amber-800 text-amber-950 dark:text-amber-200 shrink-0"
        >
          <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
          <span>
            {saveStrategy.reason ? `${saveStrategy.reason} ` : ''}
            {saveStrategy.preservedFeatures.length > 0 && <>
              <strong>{saveStrategy.preservedFeatures.join(', ')}</strong> {t('서식이 달라질 수 있습니다.', 'Formatting may change.')}{' '}
            </>}
            {t('이 변경은 변환 사본으로 저장해 주세요.', 'Save this change as a converted copy.')}
          </span>
        </div>
      )}

      {/* Grid */}
      <div
        ref={gridScrollRef}
        onScroll={(e) => {
          const el = e.currentTarget as HTMLDivElement;
          if (useVirtual) setScrollTop(el.scrollTop);
          if (resumeEnabled) {
            saveDocViewState(docId, {
              scrollTop: Math.round(el.scrollTop),
              scrollLeft: Math.round(el.scrollLeft),
            });
          }
        }}
        className="flex-1 min-h-0 overflow-auto outline-none"
        tabIndex={0}
        onKeyDown={handleCellKeyDown}
        onCopy={handleCopy}
        onPaste={handlePaste}
      >
        <table className="border-collapse table-fixed select-none w-max min-w-full">
          <thead>
            <tr>
              <th
                onClick={() => {
                  setSelected({ row: 0, col: 0 });
                  setRangeEnd({
                    row: Math.max(0, sheet.rowCount - 1),
                    col: Math.max(0, sheet.colCount - 1),
                  });
                }}
                title={t('전체 시트 선택', 'Select entire sheet')}
                className="sticky top-0 left-0 z-30 w-11 h-7 bg-[var(--surface-muted)] border-b border-r border-[var(--border)] text-[11px] font-medium text-[var(--text-secondary)] cursor-pointer hover:bg-blue-50/70 dark:hover:bg-blue-950/40"
              />
              {Array.from({ length: sheet.colCount }, (_, c) => {
                const colW = sheet.colWidths?.[c] ?? 124;
                const colInSel = c >= selRect.sCol && c <= selRect.eCol;
                return (
                  <th
                    key={c}
                    style={{ width: colW }}
                    onClick={(e) => {
                      if ((e.target as HTMLElement).dataset.colResize) return;
                      setSelected({ row: 0, col: c });
                      setRangeEnd({ row: Math.max(0, sheet.rowCount - 1), col: c });
                    }}
                    className={`sticky top-0 z-20 h-7 border-b border-r border-[var(--border)] text-[11px] font-semibold text-center relative cursor-pointer ${
                      colInSel
                        ? 'bg-blue-50 dark:bg-blue-950/50 text-[var(--accent)]'
                        : 'bg-[var(--surface-muted)] text-[var(--text-secondary)] hover:bg-black/5 dark:hover:bg-white/5'
                    }`}
                  >
                    {colIndexToLetter(c)}
                    {!model.layoutLocked && <span
                      data-col-resize="true"
                      onPointerDown={(e) => startColResize(e, c)}
                      onClick={(e) => e.stopPropagation()}
                      className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-[var(--accent)]/60"
                      title={t('드래그해 열 너비 조절', 'Drag to resize column')}
                    />}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {visibleRows.map((r, renderIdx) => {
              const rowInSel = r >= selRect.sRow && r <= selRect.eRow;
              const frozenRow = Boolean(sheet.freezeTopRow && r === 0);
              const showTopSpacerBefore =
                topSpacerH > 0 &&
                ((sheet.freezeTopRow && renderIdx === 1) || (!sheet.freezeTopRow && renderIdx === 0));
              return (
                <Fragment key={r}>
                  {showTopSpacerBefore && (
                    <tr aria-hidden="true">
                      <td
                        colSpan={sheet.colCount + 1}
                        style={{ height: topSpacerH, padding: 0, border: 0 }}
                      />
                    </tr>
                  )}
                  <tr>
                    <td
                      onClick={() => {
                        setSelected({ row: r, col: 0 });
                        setRangeEnd({ row: r, col: Math.max(0, sheet.colCount - 1) });
                      }}
                      title={t(`${r + 1}행 전체 선택`, `Select entire row ${r + 1}`)}
                      className={`sticky left-0 ${frozenRow ? 'top-7 z-[25]' : 'z-10'} w-11 h-8 border-b border-r border-[var(--border)] text-[11px] font-mono text-center tabular-nums cursor-pointer ${
                        rowInSel
                          ? 'bg-blue-50 dark:bg-blue-950/50 text-[var(--accent)] font-semibold'
                          : 'bg-[var(--surface-muted)] text-[var(--text-secondary)] hover:bg-black/5 dark:hover:bg-white/5'
                      }`}
                    >
                      {r + 1}
                    </td>
                    {Array.from({ length: sheet.colCount }, (_, c) => {
                      const k = cellKey(r, c);
                      if (mergeInfo.covered.has(k)) return null;
                      const mergeOrigin = mergeInfo.origins.get(k);
                      const colSpan = mergeOrigin ? mergeOrigin.eCol - mergeOrigin.sCol + 1 : 1;
                      const rowSpan = mergeOrigin ? mergeOrigin.eRow - mergeOrigin.sRow + 1 : 1;

                      const cell = sheet.cells[k];
                      const isPrimarySel = selected.row === r && selected.col === c;
                      const isBottomRightCorner = r === selRect.eRow && c === selRect.eCol;
                      const inRange =
                        r >= selRect.sRow &&
                        r <= selRect.eRow &&
                        c >= selRect.sCol &&
                        c <= selRect.eCol;
                      const inFillPreview =
                        fillPreview &&
                        !inRange &&
                        r >= fillPreview.sRow &&
                        r <= fillPreview.eRow &&
                        c >= fillPreview.sCol &&
                        c <= fillPreview.eCol;
                      const isSearchHit = searchMatches.some((m) => m.row === r && m.col === c);
                      const evaluated = evaluatedMap.get(k) ?? '';
                      const display = formatCellDisplay(evaluated, cell?.style?.numFmt);
                      const isNumeric = evaluated !== '' && !Number.isNaN(Number(evaluated));

                      return (
                        <td
                          key={c}
                          data-row={r}
                          data-col={c}
                          colSpan={colSpan > 1 ? colSpan : undefined}
                          rowSpan={rowSpan > 1 ? rowSpan : undefined}
                          onClick={(e) => {
                            if (editing && !isPrimarySel) {
                              commitCellValue(selected.row, selected.col, draft);
                              setEditing(false);
                            }
                            if (e.shiftKey) {
                              setRangeEnd({ row: r, col: c });
                            } else {
                              setSelected({ row: r, col: c });
                              setRangeEnd({ row: r, col: c });
                            }
                          }}
                          onDoubleClick={() => {
                            setSelected({ row: r, col: c });
                            setRangeEnd({ row: r, col: c });
                            setDraft(cell?.raw ?? '');
                            setEditing(true);
                          }}
                          className={`h-8 px-2 border-b border-r border-[var(--border)] text-[13px] ${
                            frozenRow ? 'sticky top-7 z-[15] shadow-[0_1px_0_var(--border)]' : 'relative'
                          } ${
                            isPrimarySel
                              ? `ring-2 ring-inset ring-[var(--accent)] ${frozenRow ? 'z-[18]' : 'z-[5]'}`
                              : inFillPreview
                                ? 'ring-1 ring-inset ring-dashed ring-[var(--accent)] bg-blue-50/40 dark:bg-blue-950/20'
                                : inRange
                                  ? 'bg-blue-50/60 dark:bg-blue-950/30'
                                  : isSearchHit
                                    ? 'bg-amber-100/70 dark:bg-amber-900/40'
                                    : ''
                          } ${isNumeric ? 'tabular-nums' : ''}`}
                          style={{
                            backgroundColor:
                              cell?.style?.bg ?? (frozenRow ? 'var(--surface)' : undefined),
                            color: cell?.style?.color,
                            fontWeight: cell?.style?.bold ? 600 : 400,
                            fontStyle: cell?.style?.italic ? 'italic' : 'normal',
                            textAlign: cell?.style?.align ?? (isNumeric ? 'right' : 'left'),
                          }}
                        >
                          {isPrimarySel && editing ? (
                            <input
                              ref={inlineInputRef}
                              type="text"
                              value={draft}
                              onChange={(e) => setDraft(e.target.value)}
                              onBlur={() => {
                                commitCellValue(r, c, draft);
                                setEditing(false);
                              }}
                              className="absolute inset-0 w-full h-full px-2 text-[13px] bg-[var(--paper)] text-[var(--text-primary)] outline-none"
                            />
                          ) : (
                            <div className="truncate w-full">{display}</div>
                          )}
                          {isBottomRightCorner && !editing && (
                            <div
                              data-testid="sheet-fill-handle"
                              onPointerDown={startFillDrag}
                              title={t('드래그해 수식·연속 데이터 채우기', 'Drag to fill formulas or series')}
                              className="absolute -bottom-1 -right-1 w-2.5 h-2.5 bg-[var(--accent)] border border-white rounded-[1px] cursor-crosshair z-20"
                            />
                          )}
                        </td>
                      );
                    })}
                  </tr>
                </Fragment>
              );
            })}
            {bottomSpacerH > 0 && (
              <tr aria-hidden="true">
                <td
                  colSpan={sheet.colCount + 1}
                  style={{ height: bottomSpacerH, padding: 0, border: 0 }}
                />
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {/* Sheet Tabs Bar */}
      <div className="flex items-center gap-1 px-2 py-1 border-t border-[var(--border)] bg-[var(--surface-muted)] overflow-x-auto shrink-0">
        {model.sheets.map((s, idx) => {
          const active = idx === sheetIdx;
          if (renamingSheetIdx === idx) {
            return (
              <input
                key={s.id}
                ref={renameInputRef}
                type="text"
                value={renameDraft}
                onChange={(e) => setRenameDraft(e.target.value)}
                onBlur={() => commitSheetRename(idx)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    commitSheetRename(idx);
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    setRenamingSheetIdx(null);
                  }
                }}
                aria-label={t('시트 이름 변경', 'Rename sheet')}
                className="w-28 px-2 py-1 rounded-md text-xs font-medium bg-[var(--surface)] text-[var(--text-primary)] border border-[var(--accent)] outline-none shrink-0"
              />
            );
          }
          return (
            <button
              key={s.id}
              type="button"
              onClick={() => {
                onSelectSheet(idx);
                setSelected({ row: 0, col: 0 });
                setRangeEnd({ row: 0, col: 0 });
                setEditing(false);
              }}
              onDoubleClick={() => {
                if (model.layoutLocked) return;
                setRenamingSheetIdx(idx);
                setRenameDraft(s.name);
              }}
              title={model.layoutLocked ? t('시트 전환', 'Switch sheet') : t('클릭해 전환 · 더블클릭해 시트 이름 변경', 'Click to switch · Double-click to rename')}
              className={`px-3 py-1 rounded-md text-xs font-medium transition-colors shrink-0 ${
                active
                  ? 'bg-[var(--surface)] text-[var(--accent)] border border-[var(--border)] shadow-2xs'
                  : 'text-[var(--text-secondary)] hover:bg-[var(--surface)]/60'
              }`}
            >
              {s.name}
            </button>
          );
        })}
        <button
          type="button"
          onClick={addSheet}
          disabled={model.layoutLocked}
          className="disabled:opacity-35 p-1.5 rounded-md text-[var(--text-secondary)] hover:bg-[var(--surface)]"
          title={t('새 시트 추가', 'Add sheet')}
          aria-label={t('새 시트 추가', 'Add sheet')}
        >
          <Plus className="w-3.5 h-3.5" />
        </button>
        {model.sheets.length > 1 && (
          <button
            type="button"
            onClick={removeActiveSheet}
            disabled={model.layoutLocked}
            className="disabled:opacity-35 p-1.5 rounded-md text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/30"
            title={t('현재 시트 삭제', 'Delete current sheet')}
            aria-label={t('현재 시트 삭제', 'Delete current sheet')}
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        )}
      </div>
    </div>
  );
}
