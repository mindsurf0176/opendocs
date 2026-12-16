import { pdfResources } from './pdfResources';
import type { PdfBox } from '../formats/pdfOriginal';
import type { PDFDocumentProxy } from 'pdfjs-dist';

async function render(doc: PDFDocumentProxy, pageNumber: number) {
  const page = await doc.getPage(pageNumber);
  const base = page.getViewport({ scale: 1 });
  const scale = Math.min(1.5, 2400 / Math.max(base.width, base.height));
  const viewport = page.getViewport({ scale });
  const width = Math.ceil(viewport.width),
    height = Math.ceil(viewport.height);
  type Surface = { context: CanvasRenderingContext2D };
  const factory = doc.canvasFactory as {
    create(w: number, h: number): Surface;
    destroy(surface: Surface): void;
  };
  const surface = factory.create(width, height);
  try {
    await page.render({ canvasContext: surface.context, viewport, background: 'white' }).promise;
    const data = surface.context.getImageData(0, 0, width, height).data;
    return {
      width,
      height,
      viewport,
      pixels: new Uint32Array(data.buffer, data.byteOffset, width * height),
    };
  } finally {
    factory.destroy(surface);
    page.cleanup();
  }
}

export async function verifyPdfLayout(before: Uint8Array, after: Uint8Array, boxes: PdfBox[]) {
  const node = import.meta.env.SSR || import.meta.env.MODE === 'test';
  const pdfjs = node ? await import('pdfjs-dist/legacy/build/pdf.mjs') : await import('pdfjs-dist');
  let pdfRoot: string | undefined;
  if (import.meta.env.SSR || import.meta.env.MODE === 'test') {
    const { createRequire } = await import('node:module');
    pdfRoot = createRequire(import.meta.url)
      .resolve('pdfjs-dist/package.json')
      .replace(/package\.json$/, '');
  }
  const open = (bytes: Uint8Array) =>
    pdfjs.getDocument({
      data: Uint8Array.from(bytes),
      useSystemFonts: !node,
      ...pdfResources(pdfRoot),
    });
  const a = open(before),
    b = open(after);
  try {
    const [oldDoc, newDoc] = await Promise.all([a.promise, b.promise]);
    if (oldDoc.numPages !== newDoc.numPages) throw Error('PDF 쪽 수가 달라졌습니다.');
    for (let i = 1; i <= oldDoc.numPages; i++) {
      const old = await render(oldDoc, i),
        current = await render(newDoc, i);
      if (
        old.width !== current.width ||
        old.height !== current.height ||
        old.viewport.rotation !== current.viewport.rotation
      )
        throw Error('PDF 용지나 회전이 변경되었습니다.');
      const regions = boxes
        .filter((box) => box.page === i)
        .map(({ x, y, w, h }) => {
          const [x1, y1, x2, y2] = old.viewport.convertToViewportRectangle([x, y, x + w, y + h]);
          return {
            left: Math.min(x1, x2) - 2,
            top: Math.min(y1, y2) - 2,
            right: Math.max(x1, x2) + 2,
            bottom: Math.max(y1, y2) + 2,
          };
        });
      for (let k = 0; k < old.pixels.length; k++) {
        if (old.pixels[k] === current.pixels[k]) continue;
        const x = k % old.width,
          y = Math.floor(k / old.width);
        if (!regions.some((r) => r.left <= x && r.right >= x && r.top <= y && r.bottom >= y)) {
          throw Error(i + '쪽에서 지정한 PDF 편집 영역 밖의 내용이 달라졌습니다.');
        }
      }
    }
  } finally {
    await Promise.allSettled([a.destroy(), b.destroy()]);
  }
}
