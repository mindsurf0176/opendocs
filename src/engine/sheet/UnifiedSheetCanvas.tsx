import { useEffect, useRef, useState } from 'react';
import type { KeyboardEvent } from 'react';
import { cellCoordToA1, cellToRect, mergedCell, pointToCell, sheetHeaderHeight, sheetHeaderWidth, sheetFrozenCols, sheetFrozenRows, sheetFrozenWidth, sheetFrozenHeight, visibleSheetPanes } from './gridLayout';
import type { CellCoord, SheetCell, SheetGrid } from './gridLayout';

export interface UnifiedSheetCanvasProps {
  grid: SheetGrid;
  /** Keys use A1 notation. Values are display text, including precomputed formula results. */
  cells: Readonly<Record<string, SheetCell | string>>;
  width?: number;
  height?: number;
  readOnly?: boolean;
  onCellChange?: (row: number, col: number, text: string) => void;
  onSelectionChange?: (cell: CellCoord) => void;
}
const textOf = (cell: SheetCell | string | undefined) => typeof cell === 'string' ? cell : cell?.text ?? '';

export function UnifiedSheetCanvas({ grid, cells, width = 800, height = 480, readOnly = false, onCellChange, onSelectionChange }: UnifiedSheetCanvasProps) {
  const container = useRef<HTMLDivElement>(null);
  const [measuredWidth, setMeasuredWidth] = useState(width);
  const viewportWidth = Math.min(width, measuredWidth);
  const canvas = useRef<HTMLCanvasElement>(null), proxy = useRef<HTMLTextAreaElement>(null), scroller = useRef<HTMLDivElement>(null);
  const composing = useRef(false), cancelled = useRef(false);
  const [active, setActive] = useState<CellCoord>({ row: 0, col: 0 });
  const [scroll, setScroll] = useState({ x: 0, y: 0 });
  const [editing, setEditing] = useState(false), [draft, setDraft] = useState('');
  const valid = active.row < grid.rowHeights.length && active.col < grid.colWidths.length;
  const rect = valid ? cellToRect(grid, active.row, active.col, scroll.x, scroll.y) : null;
  const headerW = sheetHeaderWidth(grid), headerH = sheetHeaderHeight(grid);
  const value = valid ? textOf(cells[cellCoordToA1(active.row, active.col)]) : '';

  useEffect(() => {
    if (!container.current || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(([entry]) => { if (entry.contentRect.width > 0) setMeasuredWidth(entry.contentRect.width); });
    observer.observe(container.current); return () => observer.disconnect();
  }, []);

  useEffect(() => {
    const ctx = canvas.current?.getContext('2d');
    if (!ctx || !canvas.current) return;
    const dpr = window.devicePixelRatio || 1;
    canvas.current.width = Math.round(viewportWidth * dpr); canvas.current.height = Math.round(height * dpr);
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, viewportWidth, height);
    const panes = visibleSheetPanes(grid, viewportWidth, height, scroll.x, scroll.y);
    for (const pane of panes) {
      const { range, clip } = pane;
      ctx.save(); ctx.beginPath(); ctx.rect(clip.x, clip.y, clip.w, clip.h); ctx.clip();
      const drawn = new Set<string>();
      for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) {
        const merge = mergedCell(grid, row, col), r = merge?.startRow ?? row, c = merge?.startCol ?? col;
        const key = cellCoordToA1(r, c); if (drawn.has(key)) continue; drawn.add(key);
        // A merge crossing a divider is clipped independently in each pane.
        const base = cellToRect(grid, r, c);
        const box = { ...base, x: base.x - pane.scrollX, y: base.y - pane.scrollY }, cell = cells[key];
        const style = typeof cell === 'string' ? undefined : cell?.style;
        ctx.fillStyle = style?.backgroundColor ?? '#ffffff'; ctx.fillRect(box.x, box.y, box.w, box.h);
        ctx.strokeStyle = '#e4e4e7'; ctx.lineWidth = 1; ctx.strokeRect(box.x, box.y, box.w, box.h);
        ctx.save(); ctx.beginPath(); ctx.rect(box.x + 3, box.y + 1, Math.max(0, box.w - 6), Math.max(0, box.h - 2)); ctx.clip();
        ctx.font = `${style?.italic ? 'italic ' : ''}${style?.bold ? 'bold ' : ''}${style?.fontSize ?? 13}px ${style?.fontFamily ?? 'sans-serif'}`;
        ctx.fillStyle = style?.color ?? '#18181b'; ctx.textBaseline = 'middle'; ctx.textAlign = style?.align ?? 'left';
        const textX = ctx.textAlign === 'center' ? box.x + box.w / 2 : ctx.textAlign === 'right' ? box.x + box.w - 5 : box.x + 5;
        ctx.fillText(textOf(cell), textX, box.y + box.h / 2);
        ctx.restore();
      }
      if (valid) {
        const base = cellToRect(grid, active.row, active.col);
        const box = { ...base, x: base.x - pane.scrollX, y: base.y - pane.scrollY };
        ctx.strokeStyle = '#2563eb'; ctx.lineWidth = 2; ctx.strokeRect(box.x + 1, box.y + 1, Math.max(0, box.w - 2), Math.max(0, box.h - 2));
        ctx.fillStyle = '#2563eb'; ctx.fillRect(box.x + box.w - 4, box.y + box.h - 4, 7, 7);
      }
      ctx.restore();
    }
    ctx.fillStyle = '#f4f4f5'; ctx.fillRect(0, 0, viewportWidth, headerH); ctx.fillRect(0, 0, headerW, height);
    ctx.font = '12px sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.lineWidth = 1;
    const columnStrips = new Set<number>(), rowStrips = new Set<number>();
    for (const { range, clip, scrollX, scrollY } of panes) {
      if (!columnStrips.has(clip.x)) {
        columnStrips.add(clip.x);
        ctx.save(); ctx.beginPath(); ctx.rect(clip.x, 0, clip.w, headerH); ctx.clip();
        for (let col = range.startCol; col <= range.endCol; col++) {
          // Header dimensions must not inherit a merged cell's dimensions or origin.
          const headerX = headerW + grid.colWidths.slice(0, col).reduce((s, v) => s + (Number.isFinite(v) ? Math.max(0, v) : 0), 0) - scrollX;
          ctx.fillStyle = '#52525b'; ctx.fillText(cellCoordToA1(0, col).replace(/1$/, ''), headerX + grid.colWidths[col] / 2, headerH / 2);
          ctx.strokeStyle = '#d4d4d8'; ctx.strokeRect(headerX, 0, grid.colWidths[col], headerH);
        }
        ctx.restore();
      }
      if (!rowStrips.has(clip.y)) {
        rowStrips.add(clip.y);
        ctx.save(); ctx.beginPath(); ctx.rect(0, clip.y, headerW, clip.h); ctx.clip();
        for (let row = range.startRow; row <= range.endRow; row++) {
          const y = headerH + grid.rowHeights.slice(0, row).reduce((s, v) => s + (Number.isFinite(v) ? Math.max(0, v) : 0), 0) - scrollY;
          ctx.fillStyle = '#52525b'; ctx.fillText(String(row + 1), headerW / 2, y + grid.rowHeights[row] / 2);
          ctx.strokeStyle = '#d4d4d8'; ctx.strokeRect(0, y, headerW, grid.rowHeights[row]);
        }
        ctx.restore();
      }
    }
    ctx.fillStyle = '#a1a1aa';
    if (sheetFrozenWidth(grid) > 0) ctx.fillRect(headerW + sheetFrozenWidth(grid) - 1, 0, 1, height);
    if (sheetFrozenHeight(grid) > 0) ctx.fillRect(0, headerH + sheetFrozenHeight(grid) - 1, viewportWidth, 1);
  }, [grid, cells, viewportWidth, height, scroll.x, scroll.y, active.row, active.col, headerW, headerH, rect?.x, rect?.y, rect?.w, rect?.h]);

  function commit() {
    if (editing && !readOnly && !cancelled.current) onCellChange?.(active.row, active.col, proxy.current?.value ?? draft);
    setEditing(false);
  }
  function beginEdit(replacement?: string) {
    if (!valid || readOnly) return;
    cancelled.current = false; setDraft(replacement ?? value); setEditing(true);
    // Focus synchronously, including the mobile second tap, to open the native keyboard.
    if (proxy.current) { proxy.current.value = replacement ?? value; proxy.current.focus({ preventScroll: true }); proxy.current.setSelectionRange(proxy.current.value.length, proxy.current.value.length); }
  }
  function select(next: CellCoord) {
    setActive(next); onSelectionChange?.(next);
    const box = cellToRect(grid, next.row, next.col);
    if (scroller.current) {
      const target = scroller.current;
      if (next.col >= sheetFrozenCols(grid)) {
        const left = headerW + sheetFrozenWidth(grid);
        if (box.x - target.scrollLeft < left) target.scrollLeft = Math.max(0, box.x - left);
        else if (box.x + box.w - target.scrollLeft > target.clientWidth) target.scrollLeft = Math.max(0, box.x + box.w - target.clientWidth);
      }
      if (next.row >= sheetFrozenRows(grid)) {
        const top = headerH + sheetFrozenHeight(grid);
        if (box.y - target.scrollTop < top) target.scrollTop = Math.max(0, box.y - top);
        else if (box.y + box.h - target.scrollTop > target.clientHeight) target.scrollTop = Math.max(0, box.y + box.h - target.clientHeight);
      }
    }
  }
  function keyDown(event: KeyboardEvent<HTMLTextAreaElement>) {
    if (composing.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
    if (event.key === 'Escape') { event.preventDefault(); cancelled.current = true; setEditing(false); setDraft(''); return; }
    if (event.key === 'F2') { event.preventDefault(); beginEdit(); return; }
    const delta: Record<string, [number, number]> = { Enter: [event.shiftKey ? -1 : 1, 0], Tab: [0, event.shiftKey ? -1 : 1], ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (delta[event.key] && valid && (!editing || event.key === 'Enter' || event.key === 'Tab')) {
      event.preventDefault(); commit();
      const [dr, dc] = delta[event.key], merge = mergedCell(grid, active.row, active.col);
      const row = Math.max(0, Math.min(grid.rowHeights.length - 1, (dr > 0 ? merge?.endRow ?? active.row : active.row) + dr));
      const col = Math.max(0, Math.min(grid.colWidths.length - 1, (dc > 0 ? merge?.endCol ?? active.col : active.col) + dc));
      const targetMerge = mergedCell(grid, row, col); select({ row: targetMerge?.startRow ?? row, col: targetMerge?.startCol ?? col });
    } else if (!editing && event.key.length === 1 && !event.metaKey && !event.ctrlKey && !event.altKey) { event.preventDefault(); beginEdit(event.key); }
  }
  const paneLeft = headerW + (active.col < sheetFrozenCols(grid) ? 0 : sheetFrozenWidth(grid));
  const paneTop = headerH + (active.row < sheetFrozenRows(grid) ? 0 : sheetFrozenHeight(grid));
  const proxyVisible = editing && rect && rect.x + rect.w > paneLeft && rect.y + rect.h > paneTop && rect.x < viewportWidth && rect.y < height;
  const activeStyle = valid ? cells[cellCoordToA1(active.row, active.col)] : undefined;
  return <div ref={container} style={{ position: 'relative', width, height, maxWidth: '100%', overflow: 'hidden' }}>
    <canvas ref={canvas} aria-hidden="true" style={{ width: viewportWidth, height, display: 'block' }} />
    <div ref={scroller} role="grid" aria-label="스프레드시트" aria-rowcount={grid.rowHeights.length} aria-colcount={grid.colWidths.length}
      style={{ position: 'absolute', inset: 0, overflow: 'auto' }}
      onScroll={e => setScroll({ x: e.currentTarget.scrollLeft, y: e.currentTarget.scrollTop })}
      onPointerDown={e => {
        const bounds = e.currentTarget.getBoundingClientRect();
        const next = pointToCell(grid, e.clientX - bounds.left, e.clientY - bounds.top, scroll.x, scroll.y);
        if (!next) return;
        e.preventDefault();
        if (next.row === active.row && next.col === active.col) beginEdit();
        else { commit(); select(next); proxy.current?.focus({ preventScroll: true }); }
      }}>
      <div style={{ width: headerW + grid.colWidths.reduce((s, v) => s + Math.max(0, v), 0), height: headerH + grid.rowHeights.reduce((s, v) => s + Math.max(0, v), 0), pointerEvents: 'none' }} />
    </div>
    <textarea ref={proxy} aria-label={valid ? `${cellCoordToA1(active.row, active.col)} 셀 편집` : '빈 시트'} value={editing ? draft : ''}
      readOnly={readOnly} spellCheck={false} autoComplete="off" onKeyDown={keyDown}
      onCompositionStart={() => { composing.current = true; if (!editing) { cancelled.current = false; setEditing(true); } }}
      onCompositionEnd={e => { composing.current = false; setDraft(e.currentTarget.value); }}
      onChange={e => { if (!readOnly) { setDraft(e.target.value); setEditing(true); } }}
      onBlur={() => { if (!composing.current) commit(); }}
      style={{ position: 'absolute', left: rect?.x ?? headerW, top: rect?.y ?? headerH, width: rect?.w ?? 1, height: rect?.h ?? 1,
        opacity: proxyVisible ? 1 : 0, pointerEvents: proxyVisible ? 'auto' : 'none', resize: 'none', boxSizing: 'border-box', padding: '4px', margin: 0,
        clipPath: `inset(${Math.max(0, paneTop - (rect?.y ?? paneTop))}px 0 0 ${Math.max(0, paneLeft - (rect?.x ?? paneLeft))}px)`,
        textAlign: typeof activeStyle === 'string' ? 'left' : activeStyle?.style?.align ?? 'left',
        border: '2px solid #2563eb', background: '#fff', color: '#18181b', font: '13px sans-serif', zIndex: 2 }} />
  </div>;
}
