import { describe, expect, it } from 'vitest';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { createRequire } from 'node:module';
import { detectPdfPiiOnPage } from '../pdfPii';
import { redactPdfBytes, scanPdfPiiBytes } from '../pdfRedaction';
import { pdfResources } from '../../platform/pdfResources';

describe('pdfPii and permanent pdfRedaction', () => {
  it('validates RRN dates, Luhn cards, bizno checksums, phones, emails, and custom spaced terms', () => {
    const spans = [
      { str: 'RRN 900101-1234567 bad 901332-1234567', x: 0.1, y: 0.1, w: 0.5, h: 0.03 },
      { str: 'Tel 010-1234-5678 Mail user@example.com', x: 0.1, y: 0.2, w: 0.5, h: 0.03 },
      { str: 'Card 4532-0151-1283-0366 Bad 4532-0151-1283-0367', x: 0.1, y: 0.3, w: 0.6, h: 0.03 },
      { str: 'Biz 220-81-62517 Bad 220-81-62518', x: 0.1, y: 0.4, w: 0.4, h: 0.03 },
      { str: '비 밀 프로젝트 코드', x: 0.1, y: 0.5, w: 0.3, h: 0.03 },
    ];
    const boxes = detectPdfPiiOnPage(spans, 0, {
      categories: ['rrn', 'phone', 'email', 'card', 'bizno', 'custom'],
      customTerms: ['비밀프로젝트'],
    });
    const matched = boxes.map((b) => b.matchedText);
    expect(matched).toContain('900101-1234567');
    expect(matched).not.toContain('901332-1234567');
    expect(matched).toContain('010-1234-5678');
    expect(matched).toContain('user@example.com');
    expect(matched).toContain('4532-0151-1283-0366');
    expect(matched).not.toContain('4532-0151-1283-0367');
    expect(matched).toContain('220-81-62517');
    expect(matched).not.toContain('220-81-62518');
    expect(matched.some((m) => m?.replace(/\s+/g, '') === '비밀프로젝트')).toBe(true);
  });

  it('permanently removes redacted PII from PDF content streams and verifies upon reopen', async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const page1 = doc.addPage([595, 842]);
    page1.drawText('Public Header 2026', { x: 60, y: 760, size: 16, font });
    page1.drawText('RRN: 900101-1234567', { x: 60, y: 700, size: 14, font });
    page1.drawText('Phone: 010-9876-5432', { x: 60, y: 660, size: 14, font });
    page1.drawText('Email: alice@example.org', { x: 60, y: 620, size: 14, font });
    const page2 = doc.addPage([595, 842]);
    page2.drawText('Untouched Second Page Text', { x: 60, y: 760, size: 14, font });
    doc.setTitle('Confidential 900101-1234567');
    const sourceBytes = await doc.save();

    const found = await scanPdfPiiBytes(sourceBytes);
    expect(found.length).toBeGreaterThanOrEqual(3);

    const result = await redactPdfBytes(sourceBytes, found, { keepSearchableText: true });
    expect(result.redactedPages).toEqual([1]);
    expect(result.verified).toBe(true);
    expect(result.remainingLeaks).toEqual([]);

    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const { createRequire: reqFn } = await import('node:module');
    const req = reqFn ?? createRequire;
    const root = req(import.meta.url).resolve('pdfjs-dist/package.json').replace(/package\.json$/, '');
    const reopened = await pdfjs.getDocument({
      data: Uint8Array.from(result.bytes),
      ...pdfResources(root),
      verbosity: 0,
    }).promise;
    try {
      const p1 = await reopened.getPage(1);
      const t1 = (await p1.getTextContent()).items.map((i) => ('str' in i ? i.str : '')).join(' ');
      p1.cleanup();
      expect(t1).not.toContain('900101');
      expect(t1).not.toContain('010-9876-5432');
      expect(t1).not.toContain('alice@example.org');
      expect(t1).toContain('Public Header 2026');

      const p2 = await reopened.getPage(2);
      const t2 = (await p2.getTextContent()).items.map((i) => ('str' in i ? i.str : '')).join(' ');
      p2.cleanup();
      expect(t2).toContain('Untouched Second Page Text');

      const reloaded = await PDFDocument.load(result.bytes);
      expect(reloaded.getTitle() ?? '').toBe('');
    } finally {
      await reopened.destroy();
    }
  }, 20_000);
});
