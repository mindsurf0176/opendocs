import { describe, expect, it } from 'vitest';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { serializeDocx } from '../../formats/docx';
import { packageBatchResultsAsZip, runBatchOperation, type BatchInputItem } from '../batchProcessor';
import JSZip from 'jszip';

async function makeSamplePdf(label: string): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  doc.addPage([595, 842]).drawText(label, { x: 50, y: 760, size: 16, font });
  return doc.save();
}

describe('sequential batchProcessor', () => {
  it('converts mixed formats sequentially to PDF and isolates failing items', async () => {
    const mdBytes = new TextEncoder().encode('# Report\n\nBatch content');
    const docxBytes = await serializeDocx('<p>Word Paragraph</p>');
    const badBytes = new Uint8Array([0, 1, 2, 3]);
    const pdfBytes = await makeSamplePdf('Already PDF');

    const progressNames: string[] = [];
    const items: BatchInputItem[] = [
      { id: '1', name: 'notes.md', bytes: mdBytes },
      { id: '2', name: 'memo.docx', bytes: docxBytes },
      { id: '3', name: 'broken.docx', bytes: badBytes },
      { id: '4', name: 'scan.pdf', bytes: pdfBytes },
    ];

    const res = await runBatchOperation(items, {
      operation: 'convert-pdf',
      onProgress: (p) => progressNames.push(p.fileName),
    });

    expect(progressNames).toEqual(['notes.md', 'memo.docx', 'broken.docx', 'scan.pdf']);
    expect(res.successCount).toBe(3);
    expect(res.failCount).toBe(1);
    expect(res.items[2].ok).toBe(false);

    const zipBytes = await packageBatchResultsAsZip(res);
    const zip = await JSZip.loadAsync(zipBytes);
    expect(Object.keys(zip.files).sort()).toEqual(['memo.pdf', 'notes.pdf', 'scan.pdf']);
  });

  it('merges mixed documents sequentially into one multi-page PDF and supports cancellation', async () => {
    const mdBytes = new TextEncoder().encode('# Intro');
    const pdfBytes = await makeSamplePdf('Tail PDF');

    const mergeRes = await runBatchOperation(
      [
        { id: 'a', name: 'intro.md', bytes: mdBytes },
        { id: 'b', name: 'tail.pdf', bytes: pdfBytes },
      ],
      { operation: 'merge-pdf', mergedFileName: 'combined.pdf' },
    );

    expect(mergeRes.successCount).toBe(2);
    expect(mergeRes.mergedBytes).toBeDefined();
    const mergedPdf = await PDFDocument.load(mergeRes.mergedBytes!);
    expect(mergedPdf.getPageCount()).toBe(2);

    const controller = new AbortController();
    controller.abort();
    const cancelledRes = await runBatchOperation(
      [{ id: 'a', name: 'intro.md', bytes: mdBytes }],
      { operation: 'convert-pdf', signal: controller.signal },
    );
    expect(cancelledRes.cancelled).toBe(true);
    expect(cancelledRes.items).toHaveLength(0);
  });
});
