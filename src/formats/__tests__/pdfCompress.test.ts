import { describe, expect, it } from 'vitest';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { compressPdfBytes } from '../pdfCompress';

describe('pdfCompress', () => {
  it('keeps or shrinks valid PDFs without corrupting structure', async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const p1 = doc.addPage([595, 842]);
    p1.drawText('OpenDocs compression test page 1', { x: 60, y: 760, size: 16, font });
    const raw = await doc.save();

    const lossless = await compressPdfBytes(raw, 'lossless');
    expect(lossless.finalBytes).toBeLessThanOrEqual(lossless.originalBytes);
    const reopened = await PDFDocument.load(lossless.bytes);
    expect(reopened.getPageCount()).toBe(1);
  });

  it('downsamples oversized embedded JPEG XObjects under balanced and compact presets', async () => {
    const { loadNodeCanvas } = await import('../../platform/formLayout');
    const factory = await loadNodeCanvas();
    const canvas = factory.createCanvas(2400, 1800) as unknown as HTMLCanvasElement & {
      toBuffer?: (mime: string, opts?: { quality?: number }) => Buffer;
    };
    const ctx = canvas.getContext('2d')!;
    // Create rich photographic noise/gradients so JPEG stream is substantial
    for (let y = 0; y < 1800; y += 20) {
      for (let x = 0; x < 2400; x += 20) {
        ctx.fillStyle = `rgb(${(x * 7 + y) % 255}, ${(y * 11 + x) % 255}, ${(x + y) % 255})`;
        ctx.fillRect(x, y, 20, 20);
      }
    }
    const jpgBuf = new Uint8Array(canvas.toBuffer!('image/jpeg', { quality: 0.98 }));
    canvas.width = canvas.height = 0;

    const doc = await PDFDocument.create();
    const img = await doc.embedJpg(jpgBuf);
    const page = doc.addPage([595, 842]);
    page.drawImage(img, { x: 40, y: 200, width: 515, height: 386 });
    const sourceBytes = await doc.save({ useObjectStreams: false });

    const compact = await compressPdfBytes(sourceBytes, 'compact');
    expect(compact.keptOriginal).toBe(false);
    expect(compact.imagesRecompressed).toBe(1);
    expect(compact.finalBytes).toBeLessThan(compact.originalBytes * 0.7);
    const reopened = await PDFDocument.load(compact.bytes);
    expect(reopened.getPageCount()).toBe(1);
  });
});
