import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type { PdfModel } from '../types/document';
import { serializePdf } from '../formats/pdf';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

/**
 * Extracts text from all pages of a PDF in browser / Tauri WebView runtime.
 */
export async function extractPdfPagesTextBrowser(
  bytes: Uint8Array,
): Promise<Array<{ page: number; text: string }>> {
  const loading = pdfjsLib.getDocument({ data: new Uint8Array(bytes) });
  const pdfDoc = await loading.promise;
  const pages: Array<{ page: number; text: string }> = [];
  try {
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const content = await page.getTextContent();
      const text = content.items
        .map((item) => ('str' in item ? item.str : ''))
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      pages.push({ page: p, text });
    }
  } finally {
    await pdfDoc.destroy();
  }
  return pages;
}

/**
 * Renders every page (including rotations, blank/merged pages, and burned annotations)
 * of a PdfModel to PNG data URLs for print preview and printing.
 */
export async function renderPdfPagesToDataUrls(
  model: PdfModel,
  scale = 2.0,
): Promise<Array<{ dataUrl: string; widthPt: number; heightPt: number }>> {
  const bakedBytes = await serializePdf(model);
  const loading = pdfjsLib.getDocument({ data: new Uint8Array(bakedBytes) });
  const pdfDoc = await loading.promise;
  const out: Array<{ dataUrl: string; widthPt: number; heightPt: number }> = [];
  try {
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const baseViewport = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.floor(viewport.width));
      canvas.height = Math.max(1, Math.floor(viewport.height));
      const ctx = canvas.getContext('2d');
      if (!ctx) continue;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      out.push({
        dataUrl: canvas.toDataURL('image/png'),
        widthPt: baseViewport.width,
        heightPt: baseViewport.height,
      });
    }
  } finally {
    await pdfDoc.destroy();
  }
  return out;
}
