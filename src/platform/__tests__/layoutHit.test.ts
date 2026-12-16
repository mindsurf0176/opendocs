import { describe, expect, it } from 'vitest';
import { layoutHit, layoutPoint } from '../layoutHit';
import type { PrintTextRun } from '../officeLayout';

const line = (x: number, y: number): PrintTextRun => ({ x, y, width: 18, height: 8, text: '가나' });
const cell = (x: number, y: number, w = 100, h = 40) => ({
  ...line(x + 10, y + 12), cell: { x, y, width: w, height: h },
});

describe('original page coordinates', () => {
  it('uses both sides of the actual line even when zoomed out, with no distant fallback', () => {
    const a = line(70, 10);
    const b = line(180, 18);
    const c = line(40, 27);
    expect(layoutHit([a, b, c], 180, 17)).toBe(a);
    expect(layoutHit([a, b, c], 40, 18)).toBe(b);
    expect(layoutHit([a, b, c], 5, 21)).toBe(b);
    expect(layoutHit([a, b, c], 70, 30)).toBe(c);
    expect(layoutHit([a, b, c], 130, 200)).toBeUndefined();
    expect(layoutHit([a], NaN, 14)).toBeUndefined();
  });
  it('resolves columns by distance and keeps uneditable text in the hit test', () => {
    const label = line(20, 15);
    const field = line(190, 15);
    expect(layoutHit([field, label], 22, 17)).toBe(label);
    expect(layoutHit([field, label], 168, 19)).toBe(field);
    expect(layoutHit([field, label], 222, 19)).toBe(field);
  });
  it('uses entire cells, respects adjacent edges and prefers nested cells', () => {
    const a = cell(10, 30);
    const b = cell(110, 30);
    const c = cell(110, 70);
    const nested = cell(155, 72, 53, 36);
    const grid = [a, b, c, nested];
    expect(layoutHit(grid, 109.9, 69)).toBe(a);
    expect(layoutHit(grid, 110, 69)).toBe(b);
    expect(layoutHit(grid, 110, 70)).toBe(c);
    expect(layoutHit(grid, 205, 105)).toBe(nested);
    expect(layoutHit(grid, 210, 105)).toBeUndefined();
  });
  it('chooses the nearest line within a cell and never expands unclipped table text', () => {
    const a = cell(10, 30);
    const b = { ...a, y: 54 };
    const orphan = { ...line(140, 42), docx: { source: { story: 'body' as const, storyInstance: 'body', path: [1, 0, 1, 0] } } };
    expect(layoutHit([a, b, orphan], 107, 30)).toBe(a);
    expect(layoutHit([a, b, orphan], 107, 69)).toBe(b);
    expect(layoutHit([a, b, orphan], 144, 46)).toBe(orphan);
    expect(layoutHit([a, b, orphan], 203, 46)).toBeUndefined();
  });
  it('accounts for both scrolling and CSS scaling relative to the whole page', () => {
    expect(layoutPoint({ left: -60, top: -500, width: 320 }, 800, 20, 100)).toEqual({ x: 200, y: 1500 });
  });
  it('rejects overlapping merged sibling addresses in either run order', () => {
    const a = { ...cell(10, 30, 200, 80), docx: { source: { story: 'body' as const, storyInstance: 'body', path: [0, 0, 0, 0] } } };
    const continuation = { ...cell(110, 70), docx: { source: { story: 'body' as const, storyInstance: 'body', path: [0, 1, 0, 0] } } };
    expect(layoutHit([a, continuation], 150, 80)).toBeUndefined();
    expect(layoutHit([continuation, a], 150, 80)).toBeUndefined();
    expect(layoutHit([a, continuation], 40, 40)).toBe(a);
    const paragraph = { ...a, y: 60, docx: { source: { ...a.docx.source, path: [0, 0, 0, 1] } } };
    expect(layoutHit([a, paragraph], 40, 64)).toBe(paragraph);
  });
  it('uses merged extents and nested source cells without extending into the next cell', () => {
    const a = { ...cell(10, 30, 200, 80), docx: { source: { story: 'body' as const, storyInstance: 'body', path: [0, 0, 0, 0] } } };
    const nested = { ...cell(110, 70, 80, 30), docx: { source: { ...a.docx.source, path: [0, 0, 0, 1, 0, 0, 0] } } };
    const adjacent = { ...cell(210, 30), docx: { source: { ...a.docx.source, path: [0, 0, 1, 0] } } };
    expect(layoutHit([a, nested, adjacent], 189, 99)).toBe(nested);
    expect(layoutHit([a, nested, adjacent], 209.99, 109.99)).toBe(a);
    expect(layoutHit([a, nested, adjacent], 210, 40)).toBe(adjacent);
    expect(layoutHit([{ ...a, cell: { ...a.cell, width: NaN } }], 30, 40)).toBeUndefined();
  });
});
