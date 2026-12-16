import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { OpenDocument } from '../../types/document';
import type { OfficeLayout } from '../officeLayout';
import { comparableFont, resolveHangulFonts } from '../documentFonts';
import { changeAreas, comparisonGrid, markDifferences, markInRegion, openComparison } from '../layoutComparison';
import { currentPrintSource, openPrintLayout } from '../printExport';

const saved = { format: 'docx' as const, bytes: Uint8Array.of(1) };
const current = { ...saved, bytes: Uint8Array.of(2) };
const form = { dirty: true, name: 'form.docx' } as OpenDocument;
vi.mock('../printExport', () => ({
  getOriginalPrintSource: () => saved,
  currentPrintSource: vi.fn(),
  openPrintLayout: vi.fn(),
}));

describe('on-device comparison', () => {
  const a = { widthPt: 540, heightPt: 720 };
  const b = { widthPt: 720, heightPt: 540 };
  const layout = () => ({ count: 1, pageSize: () => a, render: vi.fn(), destroy: vi.fn(), aspectRatio: () => 0.75 } satisfies OfficeLayout);

  beforeEach(() => {
    vi.resetAllMocks();
    vi.mocked(currentPrintSource).mockResolvedValue(current);
  });

  it('uses one scale for both orientations and bounds memory on large pages', () => {
    const grid = comparisonGrid(a, b);
    expect(grid.width).toBe(grid.height);
    expect(grid.width * grid.height).toBeLessThan(1_810_000);
    expect(comparisonGrid(a, a).scale).toBe(2);
    expect(comparisonGrid(a, { ...b, widthPt: 15000 }).width).toBeLessThanOrEqual(2048);
    for (const widthPt of [NaN, Infinity, 0, -1, 1e9])
      expect(() => comparisonGrid(a, { ...b, widthPt })).toThrow();
  });

  it('counts a one-channel change, preserves both input rasters and marks unchanged pixels in gray', () => {
    const left = Uint8ClampedArray.of(20, 20, 20, 255, 0, 0, 1, 255);
    const right = left.slice();
    right[6] = 0;
    const out = new Uint8ClampedArray(8);
    expect(markDifferences(left, left, out)).toBe(0);
    expect(markDifferences(left, right, out)).toBe(1);
    expect(out[0]).toBe(out[1]);
    expect(out[4]).toBeGreaterThan(out[5]);
    expect(left[6]).toBe(1);
    expect(right[6]).toBe(0);
    expect(() => markDifferences(left, right, out.slice(4))).toThrow();
  });

  it('counts only actual changes inside the union, keeping a single pixel outside visible', () => {
    const before = new Uint8ClampedArray(4 * 3 * 2);
    const after = before.slice();
    after[0] = after[4] = after[16] = after[20] = 1;
    const image = { width: 3, height: 2, data: before.slice() } as ImageData;
    expect(markDifferences(before, after, image.data)).toBe(4);
    const box = { left: 0, top: 0, right: 1, bottom: 0 };
    const { inside, overlay } = markInRegion(image, [box, { ...box, bottom: 1, left: 1 }]);
    expect(inside).toBe(3);
    expect(overlay[0]).toBeLessThan(overlay[1]);
    expect(image.data[0]).toBeGreaterThan(image.data[1]);
    expect(overlay[20]).toBeGreaterThan(overlay[21]);
    expect(() => markInRegion(image, [{ ...box, right: 3 }])).toThrow();
  });

  it('locates separate edits in reading order, without dropping lone pixels or wrapping edges', () => {
    const width = 83, height = 80;
    const left = new Uint8ClampedArray(width * height * 4);
    const right = left.slice(), data = right.slice();
    for (const [x, y] of [[82, 0], [0, 4], [1, 5], [7, 6], [8, 8], [48, 72]])
      right[4 * (x + y * width)] = 1;
    expect(markDifferences(left, right)).toBe(6);
    expect(markDifferences(left, right, data)).toBe(6);
    expect(changeAreas({width, height, data} as ImageData)).toEqual([
      {left: 82, right: 82, top: 0, bottom: 0, pixels: 1},
      {left: 0, right: 8, top: 4, bottom: 8, pixels: 4},
      {left: 48, right: 48, top: 72, bottom: 72, pixels: 1},
    ]);
  });

  it('compares the actual pending bytes with the saved bytes using one clock and closes both handles', async () => {
    const left = layout(), right = layout();
    vi.mocked(openPrintLayout).mockResolvedValueOnce(left).mockResolvedValueOnce(right);
    const pair = await openComparison(form, undefined, new AbortController().signal);
    const [first, second] = vi.mocked(openPrintLayout).mock.calls;
    expect(first[1]).toBe(saved);
    expect(second[1]).toBe(current);
    expect(first[5]).toBe(second[5]);
    await expect(pair.read(1)).rejects.toThrow('쪽 번호');
    pair.destroy();
    expect(left.destroy).toHaveBeenCalledOnce();
    expect(right.destroy).toHaveBeenCalledOnce();
  });

  it('closes a reference on failure and never substitutes saved bytes when a patch fails', async () => {
    const left = layout();
    const pdf = Uint8Array.of(3);
    const signal = new AbortController().signal;
    vi.mocked(openPrintLayout).mockResolvedValueOnce(left).mockRejectedValueOnce(Error('broken'));
    await expect(openComparison(form, pdf, signal)).rejects.toThrow('broken');
    expect(vi.mocked(openPrintLayout).mock.calls[0][1]).toEqual({ format: 'pdf', bytes: pdf });
    expect(left.destroy).toHaveBeenCalledOnce();
    vi.mocked(currentPrintSource).mockRejectedValueOnce(Error('cannot patch'));
    await expect(openComparison(form, undefined, signal)).rejects.toThrow('cannot patch');
    expect(openPrintLayout).toHaveBeenCalledTimes(2);
  });
});

describe('bundled Korean fallback', () => {
  it('ignores only per-load aliases before our own bundled fonts, preserving authored styles', () => {
    const body = '11px "ooxml-font-source-45-1", "OpenDocs Gothic", 함초롬돋움, sans-serif';
    expect(comparableFont(body)).toBe(comparableFont(body.replace('45-1', '21-0')));
    expect(comparableFont(body)).not.toBe(comparableFont(body.replace('돋움', '바탕')));
    expect(comparableFont(body)).not.toBe(comparableFont(body.replace('11px', '10px')));
    expect(comparableFont('11px ooxml-font-source-7-2, 다른글꼴')).toBe('11px ooxml-font-source-7-2, 다른글꼴');
  });

  it('prefers installed, embedded and author-specified alternatives and leaves unknown fonts alone', () => {
    const plan = {
      embeddedFamilies: ['BATANG'],
      requests: [
        { source: '바탕', primary: ['Batang'] },
        { source: '함초롬바탕', primary: ['HCR Batang'] },
        { source: '돋움', primary: [], substitute: ['Local'] },
        { source: '맑은 고딕', primary: [] },
        { source: '한컴바탕', primary: [] },
        { source: 'Unknown', primary: [] },
      ],
    };
    const result = resolveHangulFonts(plan, name => name === 'HCR Batang' || name === 'Local');
    expect(result.missing).toEqual(['돋움', '맑은 고딕', '한컴바탕', 'Unknown']);
    expect([...result.replace]).toEqual([['맑은 고딕', 'OpenDocs Gothic'], ['한컴바탕', 'OpenDocs Myeongjo']]);
  });
});
