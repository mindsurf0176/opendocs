import { describe, expect, it } from 'vitest';
import { computeTextSpanBox } from './pdfGlyphMetrics';
import { findPdfHits, spanHighlights } from './pdfSearch';
import { uniquePdfText } from '../../formats/pdfText';

describe('pdfGlyphMetrics, RTL highlights, and rotated deduplication', () => {
  it('computes accurate span box height under shear and standard viewport flip', () => {
    const viewport = {
      scale: 2,
      transform: [2, 0, 0, -2, 0, 1000],
    };
    const item = {
      str: 'Slant',
      dir: 'ltr',
      width: 40,
      height: 12,
      // Skew matrix: scale 12, shear tan ~ 0.3
      transform: [12, 0, 3.6, 12, 50, 200],
      fontName: 'g_f1',
      hasEOL: false,
    };
    const box = computeTextSpanBox(item as never, viewport, { ascent: 0.9, descent: -0.1 }, 1);
    expect(box.fontSize).toBeCloseTo(24, 1);
    expect(box.width).toBeCloseTo(80, 1);
    expect(box.left).toBeCloseTo(100, 1);
    expect(box.dir).toBe('ltr');
    expect(box.vertical).toBe(false);
  });

  it('computes vertical ttb and rotated 90deg span geometry', () => {
    const viewport = { scale: 1, transform: [1, 0, 0, -1, 0, 800] };
    const ttbItem = {
      str: '세로',
      dir: 'ttb',
      width: 0,
      height: 30,
      transform: [12, 0, 0, 12, 120, 400],
      fontName: 'g_v1',
      hasEOL: false,
    };
    const box = computeTextSpanBox(ttbItem as never, viewport, { vertical: true }, 1.5);
    expect(box.dir).toBe('ttb');
    expect(box.vertical).toBe(true);
    expect(box.width).toBeCloseTo(45, 1);
    expect(box.angle).toBeCloseTo(Math.PI / 2, 3);
  });

  it('mirrors highlight offsets for RTL spans and clamps to [0, 1]', () => {
    const strings = ['ABCDE'];
    const hits = findPdfHits('ABCDE', 'AB');
    const marks = spanHighlights(strings, hits, undefined, { rtl: true });
    expect(marks[0]).toHaveLength(1);
    expect(marks[0][0].left).toBeCloseTo(0.6, 4);
    expect(marks[0][0].width).toBeCloseTo(0.4, 4);
  });

  it('deduplicates OCR whole-line runs overlapping native runs at 90deg and 270deg rotation', () => {
    const makeItem = (str: string, transform: number[], width: number, height = 10) => ({
      str,
      dir: 'ltr',
      width,
      height,
      transform,
      fontName: 'F1',
      hasEOL: false,
    });
    // 90 deg rotation (ux=0, uy=1, nx=-1, ny=0) -> moving along +y
    const r90 = [
      makeItem('AB', [0, 10, -10, 0, 100, 50], 20),
      makeItem('CD', [0, 10, -10, 0, 100, 72], 20),
      makeItem('ABCD', [0, 10, -10, 0, 100, 50], 42),
    ];
    const dedup90 = uniquePdfText(r90 as never);
    expect(dedup90.map((i) => i.str)).toEqual(['AB', 'CD']);

    // 270 deg rotation (ux=0, uy=-1, nx=1, ny=0) -> moving along -y
    const r270 = [
      makeItem('XY', [0, -10, 10, 0, 200, 300], 20),
      makeItem('ZW', [0, -10, 10, 0, 200, 278], 20),
      makeItem('XYZW', [0, -10, 10, 0, 200, 300], 42),
    ];
    const dedup270 = uniquePdfText(r270 as never);
    expect(dedup270.map((i) => i.str)).toEqual(['XY', 'ZW']);
  });
});
