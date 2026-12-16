import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type { OfficeLayout, PrintTextRun } from './officeLayout';
import { pdfResources } from './pdfResources';
import { selectPrintPageIndices } from './printPageRange';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

/**
 * Extracts text from all pages of a PDF in browser / Tauri WebView runtime.
 */
export async function extractPdfPagesTextBrowser(
  bytes: Uint8Array,
): Promise<Array<{ page: number; text: string }>> {
  const loading = pdfjsLib.getDocument({ data: new Uint8Array(bytes), ...pdfResources() });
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

/** Load authored PDF page geometry, including crop boxes and rotation. */
export async function loadPdfPrintLayout(bytes: Uint8Array, signal?: AbortSignal, pageRange?: string): Promise<OfficeLayout> {
  signal?.throwIfAborted();
  const loading = pdfjsLib.getDocument({ data: new Uint8Array(bytes), ...pdfResources() });
  const abort = () => { void loading.destroy().catch(() => {}); };
  signal?.addEventListener('abort', abort, { once: true });
  const destroy = () => {
    signal?.removeEventListener('abort', abort);
    abort();
  };
  try {
    const pdf = await loading.promise;
    const sizes = new Map<number, { widthPt: number; heightPt: number }>();
    for (const index of selectPrintPageIndices(pageRange, pdf.numPages)) {
      signal?.throwIfAborted();
      const page = await pdf.getPage(index + 1);
      const viewport = page.getViewport({ scale: 1 });
      if (![viewport.width, viewport.height].every(n => Number.isFinite(n) && n > 0))
        throw Error('PDF의 용지 크기를 확인할 수 없습니다.');
      sizes.set(index, { widthPt: viewport.width, heightPt: viewport.height });
    }
    return {
      count: pdf.numPages,
      pageSize: (index) => sizes.get(index)!,
      aspectRatio: (index) => sizes.get(index)!.widthPt / sizes.get(index)!.heightPt,
      async textRuns(index) {
        const page = await pdf.getPage(index + 1);
        const viewport = page.getViewport({ scale: 1 });
        const { items } = await page.getTextContent();
        const runs: PrintTextRun[] = [];
        for (const item of items) {
          if (!('str' in item)) continue;
          const [a, b, , , x, y] = pdfjsLib.Util.transform(viewport.transform, item.transform);
          const height = item.height * viewport.scale;
          const angle = Math.atan2(b, a);
          runs.push({ text: item.str, x: x + Math.sin(angle) * height, y: y - Math.cos(angle) * height,
            width: item.width * viewport.scale, height, angle });
        }
        return runs;
      },
      async render(canvas, index, width, dpr) {
        signal?.throwIfAborted();
        const page = await pdf.getPage(index + 1);
        const viewport = page.getViewport({ scale: width * dpr / sizes.get(index)!.widthPt });
        canvas.width = Math.max(1, Math.round(viewport.width));
        canvas.height = Math.max(1, Math.round(viewport.height));
        const canvasContext = canvas.getContext('2d');
        if (!canvasContext) throw new Error('PDF print canvas unavailable');
        await page.render({ canvasContext, viewport, intent: 'print', background: '#ffffff' }).promise;
        page.cleanup();
      },
      destroy,
    };
  } catch (error) {
    destroy();
    throw error;
  }
}
