import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type { OfficeLayout, PrintTextRun } from './officeLayout';
import { pdfResources } from './pdfResources';
import { uniquePdfText } from '../formats/pdfText';
import { selectPrintPageIndices } from './printPageRange';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

/**
 * Extracts text from all pages of a PDF in browser / Tauri WebView runtime.
 */
export async function extractPdfPagesTextBrowser(
  bytes: Uint8Array,
): Promise<Array<{ page: number; text: string }>> {
  const loading = pdfjsLib.getDocument({ data: new Uint8Array(bytes), ...pdfResources() });

  const pages: Array<{ page: number; text: string }> = [];
  try {
    const pdfDoc = await loading.promise;
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      try {
        const content = await page.getTextContent();
        const text = uniquePdfText(content.items)
          .map(item => item.str)
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim();
        pages.push({ page: p, text });
      } finally {
        page.cleanup();
      }
    }
  } finally {
    await loading.destroy();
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
      try {
        const viewport = page.getViewport({ scale: 1 });
        if (![viewport.width, viewport.height].every(n => Number.isFinite(n) && n > 0))
          throw Error('PDF의 용지 크기를 확인할 수 없습니다.');
        sizes.set(index, { widthPt: viewport.width, heightPt: viewport.height });
      } finally {
        page.cleanup();
      }
    }
    return {
      count: pdf.numPages,
      pageSize: (index) => sizes.get(index)!,
      aspectRatio: (index) => sizes.get(index)!.widthPt / sizes.get(index)!.heightPt,
      async textRuns(index) {
        const page = await pdf.getPage(index + 1);
        try {
          const viewport = page.getViewport({ scale: 1 });
          const userScale = (page.userUnit || 1) * viewport.scale;
          const { items, styles } = await page.getTextContent();
          const runs: PrintTextRun[] = [];
          for (const item of uniquePdfText(items)) {
            const [a, b, , , x, y] = pdfjsLib.Util.transform(viewport.transform, item.transform);
            const style = styles?.[item.fontName] as { fontFamily?: string; ascent?: number; vertical?: boolean } | undefined;
            const vertical = Boolean(style?.vertical || item.dir === 'ttb');
            const rawHeight = item.height * userScale;
            const rawWidth = item.width * userScale;
            const height = vertical ? rawWidth : rawHeight;
            const width = vertical ? rawHeight : rawWidth;
            const angle = Math.atan2(b, a) + (vertical ? Math.PI / 2 : 0);
            const ascent = typeof style?.ascent === 'number' && style.ascent > 0 && style.ascent <= 1.2 ? style.ascent : 1;
            runs.push({
              text: item.str,
              x: x + Math.sin(angle) * height * ascent,
              y: y - Math.cos(angle) * height * ascent,
              width,
              height,
              angle,
              fontFamily: style?.fontFamily,
            });
          }
          return runs;
        } finally {
          page.cleanup();
        }
      },
      async render(canvas, index, width, dpr) {
        signal?.throwIfAborted();
        const page = await pdf.getPage(index + 1);
        try {
          const viewport = page.getViewport({ scale: width * dpr / sizes.get(index)!.widthPt });
          canvas.width = Math.max(1, Math.round(viewport.width));
          canvas.height = Math.max(1, Math.round(viewport.height));
          const canvasContext = canvas.getContext('2d');
          if (!canvasContext) throw new Error('PDF print canvas unavailable');
          await page.render({ canvasContext, viewport, intent: 'print', background: '#ffffff' }).promise;
        } finally {
          page.cleanup();
        }
      },
      destroy,
    };
  } catch (error) {
    destroy();
    throw error;
  }
}
