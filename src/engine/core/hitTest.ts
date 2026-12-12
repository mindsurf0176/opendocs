import type { EngineCaret, EngineLayoutResult, EngineRect, EngineSelection, LayoutLineBox, TextMeasureFn } from '../types';
import { createDefaultTextMeasure } from './layout';

function entries(layout: EngineLayoutResult) {
  return layout.pages.flatMap(page => page.lines.map(line => ({ pageIndex: page.pageIndex, line })));
}

function caretLine(layout: EngineLayoutResult, caret: EngineCaret) {
  const matches = entries(layout).filter(e => e.line.blockId === caret.blockId && caret.offset >= e.line.startOffset && caret.offset <= e.line.endOffset);
  return caret.affinity === 'upstream' ? matches[0] : matches.at(-1);
}

function offsetX(line: LayoutLineBox, offset: number, measure: TextMeasureFn): number {
  for (const run of line.runs) {
    if (offset <= run.endOffset) return run.x + measure(run.text.slice(0, Math.max(0, offset - run.startOffset)), run.style);
  }
  return line.x + line.w;
}

function atX(line: LayoutLineBox, x: number, measure: TextMeasureFn): EngineCaret {
  let best = line.startOffset, distance = Math.abs(x - line.x);
  for (const run of line.runs) {
    let local = 0;
    for (const ch of run.text) {
      local += ch.length;
      const d = Math.abs(x - (run.x + measure(run.text.slice(0, local), run.style)));
      if (d < distance) { best = run.startOffset + local; distance = d; }
    }
  }
  return { blockId: line.blockId, offset: best, affinity: best === line.endOffset ? 'upstream' : 'downstream' };
}

export function pointToCaret(layout: EngineLayoutResult, pageIndex: number, x: number, y: number, measure = createDefaultTextMeasure()): EngineCaret | null {
  const page = layout.pages.find(p => p.pageIndex === pageIndex);
  if (!page?.lines.length) return null;
  const verticalDistance = (l: LayoutLineBox) => Math.max(l.y - y, 0, y - l.y - l.h);
  const horizontalDistance = (l: LayoutLineBox) => Math.max(l.x - x, 0, x - l.x - l.w);
  // Resolve the visual row first. Clicking past a short line must still place
  // the caret on that line, even if a longer line above is nearer in 2D.
  const line = page.lines.reduce((a, b) => {
    const dy = verticalDistance(b) - verticalDistance(a);
    return dy < 0 || (dy === 0 && horizontalDistance(b) < horizontalDistance(a)) ? b : a;
  });
  return atX(line, x, measure);
}

export function caretToRect(layout: EngineLayoutResult, caret: EngineCaret, measure = createDefaultTextMeasure()): { pageIndex: number; rect: EngineRect } | null {
  const entry = caretLine(layout, caret);
  return entry ? { pageIndex: entry.pageIndex, rect: { x: offsetX(entry.line, caret.offset, measure), y: entry.line.y, w: 1, h: entry.line.h } } : null;
}

export function selectionToRects(layout: EngineLayoutResult, selection: EngineSelection, measure = createDefaultTextMeasure()): { pageIndex: number; rect: EngineRect }[] {
  let a = selection.anchor, b = selection.focus;
  const ai = layout.paragraphOrder.indexOf(a.blockId), bi = layout.paragraphOrder.indexOf(b.blockId);
  if (ai < 0 || bi < 0) return [];
  if (ai > bi || (ai === bi && a.offset > b.offset)) [a, b] = [b, a];
  if (a.blockId === b.blockId && a.offset === b.offset) return [];
  const start = layout.paragraphOrder.indexOf(a.blockId), end = layout.paragraphOrder.indexOf(b.blockId);
  return entries(layout).flatMap(({ pageIndex, line }) => {
    const i = layout.paragraphOrder.indexOf(line.blockId);
    if (i < start || i > end) return [];
    const lo = Math.max(line.startOffset, line.blockId === a.blockId ? a.offset : 0);
    const hi = Math.min(line.endOffset, line.blockId === b.blockId ? b.offset : Infinity);
    if (hi <= lo) return [];
    const x = offsetX(line, lo, measure);
    return [{ pageIndex, rect: { x, y: line.y, w: offsetX(line, hi, measure) - x, h: line.h } }];
  });
}

export function moveCaret(layout: EngineLayoutResult, caret: EngineCaret, direction: 'left' | 'right' | 'up' | 'down' | 'home' | 'end', measure = createDefaultTextMeasure()): EngineCaret {
  const entry = caretLine(layout, caret);
  if (!entry) return caret;
  const { line } = entry;
  if (direction === 'home' || direction === 'end') return { blockId: caret.blockId, offset: direction === 'home' ? line.startOffset : line.endOffset, affinity: direction === 'home' ? 'downstream' : 'upstream' };
  if (direction === 'up' || direction === 'down') {
    const all = entries(layout).sort((a, b) => a.pageIndex - b.pageIndex || a.line.y - b.line.y || a.line.x - b.line.x);
    const at = all.findIndex(e => e.line === line);
    // Cells sharing the same visual row are not a vertical navigation destination.
    const candidates = direction === 'up' ? all.slice(0, at).reverse() : all.slice(at + 1);
    const next = candidates.find(e => e.pageIndex !== entry.pageIndex || (direction === 'up' ? e.line.y < line.y : e.line.y > line.y));
    if (!next) return caret;
    const x = offsetX(line, caret.offset, measure);
    const sameRow = all.filter(e => e.pageIndex === next.pageIndex && e.line.y === next.line.y);
    const closest = sameRow.reduce((a, b) => Math.abs(a.line.x + a.line.w / 2 - x) <= Math.abs(b.line.x + b.line.w / 2 - x) ? a : b);
    return atX(closest.line, x, measure);
  }
  const text = layout.paragraphTexts[caret.blockId] ?? '';
  const boundaries = [0];
  for (const ch of text) boundaries.push(boundaries.at(-1)! + ch.length);
  const offset = direction === 'left' ? boundaries.filter(n => n < caret.offset).at(-1) : boundaries.find(n => n > caret.offset);
  if (offset !== undefined) return { blockId: caret.blockId, offset, affinity: direction === 'left' ? 'upstream' : 'downstream' };
  const i = layout.paragraphOrder.indexOf(caret.blockId) + (direction === 'left' ? -1 : 1);
  const blockId = layout.paragraphOrder[i];
  return blockId ? { blockId, offset: direction === 'left' ? layout.paragraphTexts[blockId].length : 0 } : caret;
}
