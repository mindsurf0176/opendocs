import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { UnifiedSheetCanvas } from '../sheet/UnifiedSheetCanvas';
import { UnifiedSlideCanvas } from '../slide/UnifiedSlideCanvas';
import { a1ToCellCoord, cellCoordToA1, cellToRect, pointToCell, visibleCellRange } from '../sheet/gridLayout';
import type { SheetGrid } from '../sheet/gridLayout';
import { computeSnapGuides, pointToElement, resizeElement, wrapSlideText } from '../slide/slideEngine';
import type { SlideElement } from '../slide/slideEngine';

const grid: SheetGrid = { colWidths: [80, 120, 60], rowHeights: [24, 36, 48], headerWidth: 40, headerHeight: 20 };
const element: SlideElement = { id: 'a', kind: 'shape', x: 20, y: 30, w: 100, h: 60 };
const measure = (text: string) => Array.from(text).reduce((sum, ch) => sum + (/[^\x00-\x7f]/.test(ch) ? 10 : 5), 0);

describe('sheet coordinate pipeline', () => {
  it('maps variable cell sizes to one coordinate system', () => {
    expect(cellToRect(grid, 1, 1)).toEqual({ x: 120, y: 44, w: 120, h: 36 });
    expect(pointToCell(grid, 121, 45)).toEqual({ row: 1, col: 1 });
  });
  it('applies scroll to body coordinates while retaining fixed headers', () => {
    expect(cellToRect(grid, 1, 1, 50, 12)).toEqual({ x: 70, y: 32, w: 120, h: 36 });
    expect(pointToCell(grid, 71, 33, 50, 12)).toEqual({ row: 1, col: 1 });
    expect(pointToCell(grid, 39, 33, 50, 12)).toBeNull();
    expect(pointToCell(grid, 71, 19, 50, 12)).toBeNull();
  });
  it('uses half-open cell edges', () => {
    expect(pointToCell(grid, 120, 44)).toEqual({ row: 1, col: 1 });
    expect(pointToCell(grid, 300, 128)).toBeNull();
  });
  it.each([[0, 0], [0, 1], [1, 1], [2, 2]])('round trips cell %i,%i with scroll', (row, col) => {
    const box = cellToRect(grid, row, col, 3, 2);
    expect(pointToCell(grid, Math.max(40, box.x) + 1, Math.max(20, box.y) + 1, 3, 2)).toEqual({ row, col });
  });
  it('resolves every merged cell to the origin and complete rectangle', () => {
    const merged: SheetGrid = { ...grid, merges: [{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }] };
    expect(cellToRect(merged, 1, 1, 10, 5)).toEqual({ x: 30, y: 15, w: 200, h: 60 });
    expect(pointToCell(merged, 150, 65, 10, 5)).toEqual({ row: 0, col: 0 });
  });
  it('finds a merged origin outside the viewport', () => {
    const merged: SheetGrid = { ...grid, merges: [{ startRow: 0, endRow: 2, startCol: 0, endCol: 2 }] };
    expect(pointToCell(merged, 41, 21, 200, 60)).toEqual({ row: 0, col: 0 });
    expect(cellToRect(merged, 2, 2, 200, 60)).toEqual({ x: -160, y: -40, w: 260, h: 108 });
  });
  it('skips hidden zero-width columns and zero-height rows', () => {
    const hidden = { ...grid, colWidths: [0, 120], rowHeights: [0, 36] };
    expect(pointToCell(hidden, 40, 20)).toEqual({ row: 1, col: 1 });
    expect(visibleCellRange(hidden, 100, 40)).toEqual({ startRow: 1, endRow: 1, startCol: 1, endCol: 1 });
  });
  it('supports hidden headers and clamps negative scroll', () => {
    const noHeaders = { ...grid, headerWidth: 0, headerHeight: 0 };
    expect(pointToCell(noHeaders, 0, 0, -5, -10)).toEqual({ row: 0, col: 0 });
    expect(cellToRect(noHeaders, 0, 0, -5, -10)).toEqual({ x: 0, y: 0, w: 80, h: 24 });
  });
  it.each([[-1, 0], [0, -1], [3, 0], [0, 3], [0.5, 0]])('rejects out-of-grid rectangle %i,%i', (row, col) => {
    expect(() => cellToRect(grid, row, col)).toThrow(RangeError);
  });
  it('rejects non-finite and out-of-bounds hit points', () => {
    expect(pointToCell(grid, NaN, 30)).toBeNull(); expect(pointToCell(grid, 50, Infinity)).toBeNull();
    expect(pointToCell(grid, -1, -1)).toBeNull(); expect(pointToCell(grid, 301, 30)).toBeNull();
  });
});

describe('sheet viewport culling', () => {
  it('returns inclusive indices and excludes cells at the right/bottom boundary', () => {
    expect(visibleCellRange(grid, 120, 44)).toEqual({ startRow: 0, endRow: 0, startCol: 0, endCol: 0 });
  });
  it('includes partially exposed cells', () => {
    expect(visibleCellRange(grid, 121, 45)).toEqual({ startRow: 0, endRow: 1, startCol: 0, endCol: 1 });
  });
  it('culls cells before the scrolled viewport', () => {
    expect(visibleCellRange(grid, 160, 56, 80, 24)).toEqual({ startRow: 1, endRow: 1, startCol: 1, endCol: 1 });
  });
  it('returns the full occupied range in an oversized viewport', () => {
    expect(visibleCellRange(grid, 9999, 9999)).toEqual({ startRow: 0, endRow: 2, startCol: 0, endCol: 2 });
  });
  it('returns null for empty grids, header-only viewports, and overscroll', () => {
    expect(visibleCellRange({ ...grid, colWidths: [] }, 200, 200)).toBeNull();
    expect(visibleCellRange(grid, 40, 20)).toBeNull();
    expect(visibleCellRange(grid, 200, 200, 300, 0)).toBeNull();
    expect(visibleCellRange(grid, 200, 200, 0, 200)).toBeNull();
  });
});

describe('A1 conversion', () => {
  it.each([[0, 0, 'A1'], [0, 25, 'Z1'], [9, 26, 'AA10'], [99, 701, 'ZZ100'], [1048575, 16383, 'XFD1048576']])('round trips %i,%i as %s', (row, col, ref) => {
    expect(cellCoordToA1(row, col)).toBe(ref); expect(a1ToCellCoord(ref)).toEqual({ row, col });
  });
  it('accepts absolute references, lowercase, and surrounding whitespace', () => {
    expect(a1ToCellCoord(' $aa$42 ')).toEqual({ row: 41, col: 26 });
  });
  it.each(['', 'A0', 'A01', '1A', 'A1:B2', 'Sheet1!A1', 'A-1', 'A1.5', 'A99999999999999999'])('rejects invalid reference %s', ref => {
    expect(() => a1ToCellCoord(ref)).toThrow(RangeError);
  });
  it('rejects invalid numeric coordinates', () => {
    for (const value of [-1, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER]) expect(() => cellCoordToA1(value, 0)).toThrow(RangeError);
  });
});

describe('slide hit testing', () => {
  it('returns the topmost intersecting element and includes edges', () => {
    const top = { ...element, id: 'b' };
    expect(pointToElement([element, top], 20, 30)?.id).toBe('b');
    expect(pointToElement([element], 120, 90)?.id).toBe('a');
  });
  it('returns null for empty space and degenerate elements', () => {
    expect(pointToElement([], 0, 0)).toBeNull(); expect(pointToElement([element], 1, 1)).toBeNull();
    expect(pointToElement([{ ...element, w: 0 }], 20, 30)).toBeNull();
  });
  it('hit tests ellipses without selecting bounding box corners', () => {
    const ellipse = { ...element, shape: 'ellipse' as const };
    expect(pointToElement([ellipse], 20, 30)).toBeNull(); expect(pointToElement([ellipse], 70, 60)).toBe(ellipse);
  });
  it('transforms the pointer into rotated local coordinates', () => {
    const rotated = { ...element, rotation: 90 };
    expect(pointToElement([rotated], 70, 105)).toBe(rotated);
    expect(pointToElement([rotated], 115, 60)).toBeNull();
  });
});

describe('slide snap guides', () => {
  it('snaps the moving center to slide center', () => {
    expect(computeSnapGuides({ ...element, x: 197, y: 119 }, [], 500, 300)).toEqual([
      { axis: 'x', position: 250, delta: 3, source: 'slide' },
      { axis: 'y', position: 150, delta: 1, source: 'slide' },
    ]);
  });
  it('aligns sibling edges and excludes the active element', () => {
    const sibling = { ...element, id: 'b', x: 150, y: 200 };
    expect(computeSnapGuides({ ...element, x: 47, y: 31 }, [element, sibling], 1000, 1000)).toEqual([{ axis: 'x', position: 150, delta: 3, source: 'element' }]);
  });
  it('chooses the nearest target on each axis and respects tolerance', () => {
    const guides = computeSnapGuides({ ...element, x: 196, y: 70 }, [{ ...element, id: 'b', x: 198 }], 500, 300, 5);
    expect(guides.find(g => g.axis === 'x')?.delta).toBe(2);
    expect(computeSnapGuides(element, [], 1000, 1000, 1)).toEqual([]);
  });
  it('returns exact alignments with zero tolerance', () => {
    expect(computeSnapGuides({ ...element, x: 200 }, [], 500, 1000, 0)).toContainEqual({ axis: 'x', position: 250, delta: 0, source: 'slide' });
  });
});

describe('slide resizing', () => {
  it.each([
    ['nw', { x: 25, y: 37, w: 95, h: 53 }], ['n', { x: 20, y: 37, w: 100, h: 53 }],
    ['ne', { x: 20, y: 37, w: 105, h: 53 }], ['e', { x: 20, y: 30, w: 105, h: 60 }],
    ['se', { x: 20, y: 30, w: 105, h: 67 }], ['s', { x: 20, y: 30, w: 100, h: 67 }],
    ['sw', { x: 25, y: 30, w: 95, h: 67 }], ['w', { x: 25, y: 30, w: 95, h: 60 }],
  ] as const)('resizes with %s while preserving opposite edges', (handle, result) => {
    expect(resizeElement(element, handle, 5, 7)).toMatchObject(result);
  });
  it('prevents handle crossing and preserves a minimum size', () => {
    expect(resizeElement(element, 'nw', 1000, 1000)).toMatchObject({ x: 108, y: 78, w: 12, h: 12 });
    expect(resizeElement(element, 'se', -1000, -1000)).toMatchObject({ x: 20, y: 30, w: 12, h: 12 });
  });
  it('clamps to slide bounds without modifying the input', () => {
    expect(resizeElement(element, 'nw', -1000, -1000, { width: 200, height: 100 })).toMatchObject({ x: 0, y: 0, w: 120, h: 90 });
    expect(resizeElement(element, 'se', 1000, 1000, { width: 200, height: 100 })).toMatchObject({ x: 20, y: 30, w: 180, h: 70 });
    expect(element).toEqual({ id: 'a', kind: 'shape', x: 20, y: 30, w: 100, h: 60 });
  });
  it('normalizes imported out-of-bounds elements and tiny slide bounds', () => {
    const resized = resizeElement({ ...element, x: 900, y: 500 }, 'se', 100, 100, { width: 200, height: 100 });
    expect(resized).toMatchObject({ x: 188, y: 88, w: 12, h: 12 });
    expect(resizeElement(element, 'se', 10, 10, { width: 5, height: 5 })).toMatchObject({ x: 0, y: 0, w: 5, h: 5 });
  });
});

describe('slide live wrapping', () => {
  it('wraps Korean and CJK text to measured shape width', () => {
    expect(wrapSlideText('한글문서편집', 30, measure)).toEqual(['한글문', '서편집']);
    expect(wrapSlideText('日本語中文', 20, measure)).toEqual(['日本', '語中', '文']);
  });
  it('wraps ASCII words and breaks oversized words', () => {
    expect(wrapSlideText('one two', 20, measure)).toEqual(['one ', 'two']);
    expect(wrapSlideText('abcdefgh', 15, measure)).toEqual(['abc', 'def', 'gh']);
  });
  it('preserves empty lines, trailing newline, and CRLF', () => {
    expect(wrapSlideText('가\r\n\r\n나\n', 50, measure)).toEqual(['가', '', '나', '']);
    expect(wrapSlideText('', 50, measure)).toEqual(['']);
  });
  it('handles zero width and oversized glyphs without losing text', () => {
    expect(wrapSlideText('한글', 0, measure)).toEqual(['한', '글']);
    expect(wrapSlideText('가A나', 5, measure)).toEqual(['가', 'A', '나']);
  });
  it('preserves grapheme clusters and emoji sequences', () => {
    const text = 'e\u0301👩‍💻가';
    const lines = wrapSlideText(text, 1, () => 10);
    expect(lines).toEqual(['e\u0301', '👩‍💻', '가']);
    expect(lines.join('')).toBe(text);
  });
  it('passes the exact requested style to the measurer', () => {
    const style = { fontSize: 33, fontFamily: 'serif', bold: true };
    wrapSlideText('가나', 10, (_text, received) => { expect(received).toBe(style); return 30; }, style);
  });
  it('preserves all whitespace and text across mixed wrapping', () => {
    const text = 'A  한글\tlongword 中文';
    const lines = wrapSlideText(text, 25, measure);
    expect(lines.join('')).toBe(text);
    expect(lines.every(line => measure(line) <= 25)).toBe(true);
  });
});

describe('canvas input foundations', () => {
  let root: Root | undefined;
  let host: HTMLDivElement | undefined;
  afterEach(() => {
    act(() => root?.unmount()); host?.remove(); root = undefined; host = undefined; vi.restoreAllMocks();
  });
  function mount(node: ReturnType<typeof createElement>) {
    Object.assign(globalThis, { IS_REACT_ACT_ENVIRONMENT: true });
    const context = new Proxy({}, { get: (_target, key) => key === 'measureText' ? (text: string) => ({ width: text.length * 8 }) : () => undefined, set: () => true });
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(context as CanvasRenderingContext2D);
    host = document.createElement('div'); document.body.append(host); root = createRoot(host);
    act(() => root?.render(node)); return host;
  }
  function key(target: Element, value: string, options: KeyboardEventInit = {}) {
    const event = new KeyboardEvent('keydown', { key: value, bubbles: true, cancelable: true, ...options });
    act(() => target.dispatchEvent(event)); return event;
  }
  function pointer(target: Element, name: string, x: number, y: number) {
    const event = new MouseEvent(name, { clientX: x, clientY: y, bubbles: true, cancelable: true });
    Object.assign(event, { pointerId: 1, pointerType: 'touch' }); act(() => target.dispatchEvent(event));
  }
  it('scales the sheet backing buffer for DPR and exposes the active A1 input', () => {
    vi.stubGlobal('devicePixelRatio', 2);
    try {
      const el = mount(createElement(UnifiedSheetCanvas, { grid, cells: {}, width: 300, height: 150 }));
      expect(el.querySelector('canvas')?.width).toBe(600); expect(el.querySelector('canvas')?.height).toBe(300);
      expect(el.querySelector('textarea')?.getAttribute('aria-label')).toBe('A1 셀 편집');
    } finally { vi.unstubAllGlobals(); }
  });
  it('moves with Arrow, Enter, Tab and reverse Tab through merged anchors', () => {
    const select = vi.fn();
    const el = mount(createElement(UnifiedSheetCanvas, { grid: { ...grid, merges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }] }, cells: {}, onSelectionChange: select }));
    const input = el.querySelector('textarea')!; key(input, 'ArrowRight');
    expect(select).toHaveBeenLastCalledWith({ row: 0, col: 2 }); key(input, 'Enter');
    expect(select).toHaveBeenLastCalledWith({ row: 1, col: 2 }); key(input, 'Tab', { shiftKey: true });
    expect(select).toHaveBeenLastCalledWith({ row: 1, col: 1 });
  });
  it('starts F2 editing, retains native arrows, commits Enter, and cancels Escape', () => {
    const change = vi.fn(); const el = mount(createElement(UnifiedSheetCanvas, { grid, cells: { A1: '원문' }, onCellChange: change }));
    const input = el.querySelector('textarea')!; key(input, 'F2');
    expect(input.value).toBe('원문'); expect(input.style.opacity).toBe('1');
    expect(key(input, 'ArrowLeft').defaultPrevented).toBe(false);
    key(input, 'Enter'); expect(change).toHaveBeenCalledExactlyOnceWith(0, 0, '원문');
    key(input, 'F2'); key(input, 'Escape'); key(input, 'Tab'); expect(change).toHaveBeenCalledTimes(1);
  });
  it('does not commit or move during Korean IME composition', () => {
    const change = vi.fn(), select = vi.fn();
    const el = mount(createElement(UnifiedSheetCanvas, { grid, cells: {}, onCellChange: change, onSelectionChange: select }));
    const input = el.querySelector('textarea')!; key(input, 'F2');
    act(() => input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })));
    key(input, 'Enter'); key(input, 'Tab'); expect(change).not.toHaveBeenCalled(); expect(select).not.toHaveBeenCalled();
    act(() => input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '한' })));
    key(input, 'Enter', { isComposing: true }); expect(change).not.toHaveBeenCalled();
    key(input, 'Enter'); expect(change).toHaveBeenCalledTimes(1);
  });
  it('edits a selected cell on one touch re-tap and never edits read-only cells', () => {
    const el = mount(createElement(UnifiedSheetCanvas, { grid, cells: { B1: '둘' } }));
    const surface = el.querySelector('[role=grid]')!, input = el.querySelector('textarea')!;
    pointer(surface, 'pointerdown', 130, 30); expect(input.style.opacity).toBe('0');
    pointer(surface, 'pointerdown', 130, 30); expect(input.value).toBe('둘'); expect(input.style.opacity).toBe('1');
    act(() => root?.render(createElement(UnifiedSheetCanvas, { grid, cells: {}, readOnly: true })));
    key(input, 'Escape'); key(input, 'F2'); expect(input.style.opacity).toBe('0');
  });
  function slideSurface(readOnly = false) {
    const change = vi.fn();
    const el = mount(createElement(UnifiedSlideCanvas, { slide: { width: 500, height: 300, elements: [{ ...element, kind: 'text', text: '안녕' }] }, width: 500, height: 300, readOnly, onChange: change }));
    const surface = el.querySelector('canvas')!;
    vi.spyOn(surface, 'getBoundingClientRect').mockReturnValue({ x: 0, y: 0, left: 0, top: 0, width: 500, height: 300, right: 500, bottom: 300, toJSON: () => ({}) });
    surface.setPointerCapture = vi.fn(); surface.hasPointerCapture = () => false;
    return { el, surface, change };
  }
  it('enters slide text editing on a single re-tap at the same selected element', () => {
    const { el, surface } = slideSurface();
    pointer(surface, 'pointerdown', 70, 60); pointer(surface, 'pointerup', 70, 60);
    expect(document.activeElement).toBe(surface);
    pointer(surface, 'pointerdown', 70, 60); pointer(surface, 'pointerup', 70, 60);
    const input = el.querySelector('textarea')!;
    expect(document.activeElement).toBe(input); expect(input.value).toBe('안녕'); expect(input.style.left).toBe('4%'); expect(input.style.width).toBe('20%');
  });
  it('moves and resizes slide elements through captured pointer events', () => {
    const { surface, change } = slideSurface();
    pointer(surface, 'pointerdown', 70, 60); pointer(surface, 'pointermove', 80, 70); pointer(surface, 'pointerup', 80, 70);
    expect(change.mock.calls.at(-1)?.[0].elements[0]).toMatchObject({ x: 30, y: 40 });
    pointer(surface, 'pointerdown', 120, 90); pointer(surface, 'pointermove', 140, 110); pointer(surface, 'pointerup', 140, 110);
    expect(change.mock.calls.at(-1)?.[0].elements[0]).toMatchObject({ w: 120, h: 80 });
  });
  it('supports slide keyboard nudging and deletion', () => {
    const { surface, change } = slideSurface();
    pointer(surface, 'pointerdown', 70, 60); pointer(surface, 'pointerup', 70, 60);
    key(surface, 'ArrowRight', { shiftKey: true });
    expect(change.mock.calls.at(-1)?.[0].elements[0]).toMatchObject({ x: 30, y: 30 });
    key(surface, 'Delete'); expect(change.mock.calls.at(-1)?.[0].elements).toEqual([]);
  });
  it('prevents slide mutation in read-only mode', () => {
    const { surface, change } = slideSurface(true);
    pointer(surface, 'pointerdown', 70, 60); pointer(surface, 'pointermove', 100, 100); pointer(surface, 'pointerup', 100, 100);
    key(surface, 'ArrowRight'); key(surface, 'Delete'); key(surface, 'F2'); expect(change).not.toHaveBeenCalled();
  });
});
