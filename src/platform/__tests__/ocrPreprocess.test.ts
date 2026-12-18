import { describe, expect, it, vi } from 'vitest';
import { analyzeScanImage, adaptiveInkMask, extractVerticalColumnsForOcr, preprocessScanCanvas } from '../ocrPreprocess';
import { estimateRows } from '../ocrAlignment';
import { readOcrLines } from '../ocrLines';

function makeSyntheticImage(width: number, height: number, fillFn: (x: number, y: number) => [number, number, number]) {
  const data = new Uint8ClampedArray(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const [r, g, b] = fillFn(x, y);
      const idx = (y * width + x) * 4;
      data[idx] = r;
      data[idx + 1] = g;
      data[idx + 2] = b;
      data[idx + 3] = 255;
    }
  }
  return { data, width, height } as unknown as ImageData;
}

describe('ocrPreprocess, deskew alignment, vertical segmentation, and TSV confidence filter', () => {
  it('separates dark ink from heavy camera shadow via adaptive thresholding', () => {
    const img = makeSyntheticImage(120, 80, (x, y) => {
      // Strong shadow gradient left (95) -> right (240)
      const paper = Math.round(95 + (x / 120) * 145);
      const isTextStroke = y >= 30 && y <= 36 && x >= 15 && x <= 105 && (x % 8 < 5);
      const v = isTextStroke ? Math.max(0, paper - 65) : paper;
      return [v, v, v];
    });
    const diag = analyzeScanImage(img);
    expect(diag.shadowVariance).toBeGreaterThan(34);
    expect(diag.lowRes).toBe(true);

    const { mask, inkCount } = adaptiveInkMask(img);
    expect(inkCount).toBeGreaterThan(100);
    // Clean sunlit paper pixels without ink must stay 0 even on darker shadowed left side
    expect(mask[10 * 120 + 18]).toBe(0);
    expect(mask[33 * 120 + 17]).toBe(1);
  });

  it('estimates skew angles up to +-15 degrees for tilted scans', () => {
    const width = 220;
    const height = 160;
    const slope = Math.tan((-9 * Math.PI) / 180);
    const img = makeSyntheticImage(width, height, (x, y) => {
      const isLine1 = Math.abs(y - (45 + (x - 110) * slope)) <= 1.6 && x >= 25 && x <= 195;
      const isLine2 = Math.abs(y - (85 + (x - 110) * slope)) <= 1.6 && x >= 25 && x <= 195;
      const isLine3 = Math.abs(y - (125 + (x - 110) * slope)) <= 1.6 && x >= 25 && x <= 195;
      const v = isLine1 || isLine2 || isLine3 ? 25 : 248;
      return [v, v, v];
    });
    const est = estimateRows(img);
    expect(est).toBeDefined();
    expect(est!.sideways).toBe(false);
    expect(Math.abs(est!.skew - 9)).toBeLessThanOrEqual(1);
  });

  it('extracts right-to-left vertical columns and preprocesses real node canvas images', async () => {
    if (typeof ImageData === 'undefined') {
      (globalThis as Record<string, unknown>).ImageData = class PolyImageData {
        data: Uint8ClampedArray;
        width: number;
        height: number;
        constructor(data: Uint8ClampedArray | number, widthOrHeight?: number, maybeHeight?: number) {
          if (typeof data === 'number') {
            this.width = data;
            this.height = widthOrHeight ?? 1;
            this.data = new Uint8ClampedArray(this.width * this.height * 4);
          } else {
            this.data = data;
            this.width = widthOrHeight ?? 1;
            this.height = maybeHeight ?? 1;
          }
        }
      };
    }
    const { loadNodeCanvas } = await import('../formLayout');
    const factory = await loadNodeCanvas();
    const createOrig = document.createElement.bind(document);
    const spy = vi.spyOn(document, 'createElement').mockImplementation(((tag: string) => {
      if (tag === 'canvas') return factory.createCanvas(1, 1) as unknown as HTMLCanvasElement;
      return createOrig(tag);
    }) as typeof document.createElement);
    try {
      const src = factory.createCanvas(200, 200) as unknown as HTMLCanvasElement;
      const ctx = src.getContext('2d')!;
      ctx.fillStyle = '#d4d4d4';
      ctx.fillRect(0, 0, 200, 200);
      // Draw shadow on left + two vertical glyph columns
      ctx.fillStyle = '#8e8e8e';
      ctx.fillRect(0, 0, 90, 200);
      ctx.fillStyle = '#111111';
      // Column 1 (left, older): two stacked glyphs
      ctx.fillRect(40, 30, 18, 18);
      ctx.fillRect(40, 62, 18, 18);
      // Column 2 (right, first in RTL): two stacked glyphs
      ctx.fillRect(140, 30, 18, 18);
      ctx.fillRect(140, 62, 18, 18);

      const pre = preprocessScanCanvas(src, 'auto');
      expect(pre.pngBase64.length).toBeGreaterThan(20);
      expect(pre.applied.length).toBeGreaterThan(0);

      const cols = extractVerticalColumnsForOcr(src);
      expect(cols).toHaveLength(2);
      // First column must be rightmost (x ~ 0.7), second leftmost (x ~ 0.2)
      expect(cols[0].x).toBeGreaterThan(cols[1].x);
      expect(cols[0].stripBase64.length).toBeGreaterThan(20);
    } finally {
      spy.mockRestore();
    }
  });

  it('filters low-confidence punctuation artifacts while retaining alphanumeric/Hangul tokens', () => {
    const tsv = [
      'level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\ttop\twidth\theight\tconf\ttext',
      '1\t1\t0\t0\t0\t0\t0\t0\t1000\t1000\t-1\t',
      '4\t1\t1\t1\t1\t0\t50\t50\t300\t40\t-1\t',
      '5\t1\t1\t1\t1\t1\t50\t50\t120\t40\t92\t안녕하세요',
      '5\t1\t1\t1\t1\t2\t180\t50\t20\t40\t12\t~.',
      '5\t1\t1\t1\t1\t3\t210\t50\t80\t40\t18\tOK',
    ].join('\n');
    const lines = readOcrLines(tsv);
    expect(lines).toHaveLength(1);
    expect(lines[0].text).toBe('안녕하세요 OK');
  });
});
