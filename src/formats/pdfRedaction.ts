import { PDFDocument, PDFName, StandardFonts, TextRenderingMode, concatTransformationMatrix, beginText, endText, popGraphicsState, pushGraphicsState, rgb, setTextRenderingMode } from 'pdf-lib';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import { beginAnnotationLayer } from './pdf';
import { inspectPdfOriginal } from './pdfOriginal';
import { compactText, uniquePdfText } from './pdfText';
import { embedUnicode } from './pdfUnicode';
import { detectPdfPiiOnPage, type NormalizedSpanBox, type PiiScanOptions, type RedactionBox } from './pdfPii';
import { pdfResources } from '../platform/pdfResources';
import { t } from '../i18n';

export interface RedactionOptions {
  keepSearchableText?: boolean;
  dpi?: number;
  unicodeFontBytes?: Uint8Array;
  verifyTerms?: ReadonlyArray<string>;
}

export interface RedactionResult {
  bytes: Uint8Array;
  redactedPages: number[];
  removedMatches: number;
  verified: boolean;
  remainingLeaks: Array<{ page: number; text: string }>;
}

async function loadPdfJs(bytes: Uint8Array): Promise<PDFDocumentProxy> {
  const isNode = import.meta.env.SSR || import.meta.env.MODE === 'test';
  if (isNode) {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const { createRequire } = await import('node:module');
    const root = createRequire(import.meta.url).resolve('pdfjs-dist/package.json').replace(/package\.json$/, '');
    const task = pdfjs.getDocument({
      data: Uint8Array.from(bytes),
      useSystemFonts: true,
      ...pdfResources(root),
      disableFontFace: true,
      verbosity: 0,
    });
    return task.promise as unknown as PDFDocumentProxy;
  }
  const pdfjs = await import('pdfjs-dist');
  const task = pdfjs.getDocument({ data: Uint8Array.from(bytes), ...pdfResources() });
  return task.promise;
}

async function createRasterCanvas(width: number, height: number): Promise<{
  canvas: HTMLCanvasElement;
  ctx: CanvasRenderingContext2D;
  encodePng: () => Promise<Uint8Array>;
  encodeJpeg: (quality: number) => Promise<Uint8Array>;
  dispose: () => void;
}> {
  if (typeof document !== 'undefined' && typeof HTMLCanvasElement !== 'undefined') {
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      return {
        canvas,
        ctx,
        encodePng: async () => {
          const url = canvas.toDataURL('image/png');
          const bin = atob(url.split(',')[1] ?? '');
          const out = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
          return out;
        },
        encodeJpeg: async (quality: number) => {
          const url = canvas.toDataURL('image/jpeg', quality);
          const bin = atob(url.split(',')[1] ?? '');
          const out = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
          return out;
        },
        dispose: () => { canvas.width = canvas.height = 0; },
      };
    }
  }
  const { loadNodeCanvas } = await import('../platform/formLayout');
  const factory = await loadNodeCanvas();
  const nodeCanvas = factory.createCanvas(width, height) as unknown as HTMLCanvasElement & {
    toBuffer?: (mime: string, opts?: { quality?: number }) => Buffer;
    toDataURL?: (type?: string, quality?: number) => string;
  };
  const ctx = nodeCanvas.getContext('2d');
  if (!ctx) throw Error(t('PDF 가리기 캔버스를 사용할 수 없습니다.', 'Canvas unavailable for PDF redaction.'));
  return {
    canvas: nodeCanvas,
    ctx,
    encodePng: async () => {
      if (typeof nodeCanvas.toBuffer === 'function') return new Uint8Array(nodeCanvas.toBuffer('image/png'));
      const url = nodeCanvas.toDataURL!('image/png');
      return new Uint8Array(Buffer.from(url.split(',')[1] ?? '', 'base64'));
    },
    encodeJpeg: async (quality: number) => {
      if (typeof nodeCanvas.toBuffer === 'function') return new Uint8Array(nodeCanvas.toBuffer('image/jpeg', { quality }));
      const url = nodeCanvas.toDataURL!('image/jpeg', quality);
      return new Uint8Array(Buffer.from(url.split(',')[1] ?? '', 'base64'));
    },
    dispose: () => { nodeCanvas.width = nodeCanvas.height = 0; },
  };
}

async function pageSpansNormalized(page: Awaited<ReturnType<PDFDocumentProxy['getPage']>>): Promise<NormalizedSpanBox[]> {
  const viewport = page.getViewport({ scale: 1 });
  const userScale = (page.userUnit || 1) * viewport.scale;
  const content = await page.getTextContent();
  const spans: NormalizedSpanBox[] = [];
  for (const item of uniquePdfText(content.items)) {
    if (!item.str) continue;
    const tx = [
      viewport.transform[0] * item.transform[0] + viewport.transform[2] * item.transform[1],
      viewport.transform[1] * item.transform[0] + viewport.transform[3] * item.transform[1],
      viewport.transform[0] * item.transform[2] + viewport.transform[2] * item.transform[3],
      viewport.transform[1] * item.transform[2] + viewport.transform[3] * item.transform[3],
      viewport.transform[0] * item.transform[4] + viewport.transform[2] * item.transform[5] + viewport.transform[4],
      viewport.transform[1] * item.transform[4] + viewport.transform[3] * item.transform[5] + viewport.transform[5],
    ];
    const angle = Math.atan2(tx[1], tx[0]);
    const h = Math.max(1, (Math.hypot(tx[2], tx[3]) || item.height * userScale || 10));
    const w = Math.max(1, item.width * userScale);
    const left = tx[4] + Math.sin(angle) * h * 0.85;
    const top = tx[5] - Math.cos(angle) * h * 0.85;
    spans.push({
      str: item.str,
      x: Math.max(0, left / viewport.width),
      y: Math.max(0, top / viewport.height),
      w: Math.max(0.002, w / viewport.width),
      h: Math.max(0.004, h / viewport.height),
    });
  }
  return spans;
}

export async function scanPdfPiiBytes(sourceBytes: Uint8Array, options: PiiScanOptions = {}): Promise<RedactionBox[]> {
  const pdf = await loadPdfJs(sourceBytes);
  const allBoxes: RedactionBox[] = [];
  try {
    for (let i = 0; i < pdf.numPages; i++) {
      const page = await pdf.getPage(i + 1);
      try {
        const spans = await pageSpansNormalized(page);
        allBoxes.push(...detectPdfPiiOnPage(spans, i, options));
      } finally {
        page.cleanup();
      }
    }
  } finally {
    await pdf.destroy();
  }
  return allBoxes;
}

function rectsOverlap(a: { x: number; y: number; w: number; h: number }, b: { x: number; y: number; w: number; h: number }): boolean {
  return a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
}

function sanitizePdfMetadata(doc: PDFDocument, verifyTerms: ReadonlyArray<string>) {
  doc.catalog.delete(PDFName.of('StructTreeRoot'));
  doc.catalog.delete(PDFName.of('AcroForm'));
  doc.catalog.delete(PDFName.of('Metadata'));
  doc.catalog.delete(PDFName.of('PieceInfo'));
  doc.catalog.delete(PDFName.of('Outlines'));

  const needles = verifyTerms.map(s => compactText(s).toLowerCase()).filter(s => s.length >= 2);
  const cleanField = (val: string | undefined) => {
    if (!val) return false;
    const compact = compactText(val).toLowerCase();
    return needles.some(n => compact.includes(n));
  };
  if (cleanField(doc.getTitle())) doc.setTitle('');
  if (cleanField(doc.getAuthor())) doc.setAuthor('');
  if (cleanField(doc.getSubject())) doc.setSubject('');
  if (cleanField(doc.getCreator())) doc.setCreator('');
  if (cleanField(doc.getProducer())) doc.setProducer('');
}

export async function redactPdfBytes(
  sourceBytes: Uint8Array,
  boxes: ReadonlyArray<RedactionBox>,
  options: RedactionOptions = {},
): Promise<RedactionResult> {
  if (!boxes.length) {
    return { bytes: Uint8Array.from(sourceBytes), redactedPages: [], removedMatches: 0, verified: true, remainingLeaks: [] };
  }

  const srcDoc = await PDFDocument.load(sourceBytes, { ignoreEncryption: true, updateMetadata: false });
  const original = inspectPdfOriginal(srcDoc, sourceBytes);
  if (original.restricted) {
    throw Error(t('암호화 또는 서명된 PDF에서는 영구 가리기를 실행할 수 없습니다.', 'Cannot permanently redact encrypted or signed PDFs.'));
  }

  const boxesByPage = new Map<number, RedactionBox[]>();
  for (const box of boxes) {
    if (box.pageIndex < 0 || box.pageIndex >= srcDoc.getPageCount()) continue;
    const arr = boxesByPage.get(box.pageIndex);
    if (arr) arr.push(box);
    else boxesByPage.set(box.pageIndex, [box]);
  }
  if (!boxesByPage.size) {
    return { bytes: Uint8Array.from(sourceBytes), redactedPages: [], removedMatches: 0, verified: true, remainingLeaks: [] };
  }

  const pdfjsDoc = await loadPdfJs(sourceBytes);
  const outDoc = await PDFDocument.create();
  const dpi = Math.max(120, Math.min(300, options.dpi ?? 200));
  const keepText = options.keepSearchableText !== false;

  const untouchedIndices: number[] = [];
  for (let i = 0; i < srcDoc.getPageCount(); i++) {
    if (!boxesByPage.has(i)) untouchedIndices.push(i);
  }
  const copiedPages = untouchedIndices.length ? await outDoc.copyPages(srcDoc, untouchedIndices) : [];
  let copiedCursor = 0;

  let asciiFont: Awaited<ReturnType<PDFDocument['embedFont']>> | undefined;
  let unicodeFont: Awaited<ReturnType<typeof embedUnicode>> | undefined;
  const redactedPages: number[] = [];

  try {
    for (let pageIndex = 0; pageIndex < srcDoc.getPageCount(); pageIndex++) {
      const pageBoxes = boxesByPage.get(pageIndex);
      if (!pageBoxes?.length) {
        const copied = copiedPages[copiedCursor++];
        if (copied) outDoc.addPage(copied);
        continue;
      }

      redactedPages.push(pageIndex + 1);
      const pdfPage = await pdfjsDoc.getPage(pageIndex + 1);
      try {
        const baseViewport = pdfPage.getViewport({ scale: 1 });
        const maxPixelScale = Math.sqrt(8_000_000 / Math.max(1, baseViewport.width * baseViewport.height));
        const renderScale = Math.min(dpi / 72, maxPixelScale);
        const viewport = pdfPage.getViewport({ scale: renderScale });
        const pxW = Math.max(1, Math.round(viewport.width));
        const pxH = Math.max(1, Math.round(viewport.height));

        const raster = await createRasterCanvas(pxW, pxH);
        try {
          raster.ctx.fillStyle = '#ffffff';
          raster.ctx.fillRect(0, 0, pxW, pxH);
          await pdfPage.render({ canvasContext: raster.ctx, viewport, intent: 'print', background: '#ffffff' }).promise;

          // Paint solid black directly into raster pixels to irreversibly destroy glyphs/outlines/pixels
          raster.ctx.fillStyle = '#000000';
          const pad = Math.max(2, Math.round(renderScale * 1.5));
          for (const box of pageBoxes) {
            const rx = Math.max(0, Math.floor(box.x * pxW) - pad);
            const ry = Math.max(0, Math.floor(box.y * pxH) - pad);
            const rw = Math.min(pxW - rx, Math.ceil(box.w * pxW) + pad * 2);
            const rh = Math.min(pxH - ry, Math.ceil(box.h * pxH) + pad * 2);
            if (rw > 0 && rh > 0) raster.ctx.fillRect(rx, ry, rw, rh);
          }

          const jpgBytes = await raster.encodeJpeg(0.92);
          const embeddedImg = await outDoc.embedJpg(jpgBytes);
          const outPage = outDoc.addPage([baseViewport.width, baseViewport.height]);
          outPage.drawImage(embeddedImg, {
            x: 0,
            y: 0,
            width: baseViewport.width,
            height: baseViewport.height,
          });

          if (keepText) {
            const spans = await pageSpansNormalized(pdfPage);
            const safeSpans = spans.filter((span) => {
              if (!span.str.trim()) return false;
              if (pageBoxes.some(b => rectsOverlap(span, b))) return false;
              // Also drop spans whose text contains any explicitly redacted matched string
              const spanCompact = compactText(span.str).toLowerCase();
              return !pageBoxes.some(b => {
                const needle = b.matchedText ? compactText(b.matchedText).toLowerCase() : '';
                return needle.length >= 3 && spanCompact.includes(needle);
              });
            });

            if (safeSpans.length) {
              const { width, height } = beginAnnotationLayer(outPage);
              if (!asciiFont) asciiFont = await outDoc.embedFont(StandardFonts.Helvetica);
              if (!unicodeFont && safeSpans.some(s => /[^ -~]/.test(s.str))) {
                unicodeFont = await embedUnicode(outDoc, options.unicodeFontBytes).catch(() => undefined);
              }
              for (const span of safeSpans) {
                const font = /^[ -~]+$/.test(span.str) ? asciiFont : unicodeFont?.(span.str);
                if (!font) continue;
                const x = span.x * width;
                const h = Math.max(4, span.h * height);
                const w = Math.max(2, span.w * width);
                const y = (1 - span.y - span.h) * height;
                const size = Math.max(4, h / font.heightAtSize(1));
                const textWidth = font.widthOfTextAtSize(span.str, size);
                const scaleX = textWidth > 0 ? w / textWidth : 1;
                if (!Number.isFinite(scaleX) || scaleX <= 0) continue;
                const baseline = y + h - font.heightAtSize(size, { descender: false });
                outPage.pushOperators(
                  pushGraphicsState(),
                  concatTransformationMatrix(scaleX, 0, 0, 1, x, baseline),
                  beginText(),
                  setTextRenderingMode(TextRenderingMode.Invisible),
                  endText(),
                );
                outPage.drawText(span.str, { font, size, x: 0, y: 0, color: rgb(0, 0, 0) });
                outPage.pushOperators(popGraphicsState());
              }
              outPage.pushOperators(popGraphicsState());
            }
          }
        } finally {
          raster.dispose();
        }
      } finally {
        pdfPage.cleanup();
      }
    }
  } finally {
    await pdfjsDoc.destroy();
  }

  const verifyTerms = [
    ...new Set([
      ...boxes.map(b => b.matchedText ?? '').filter(s => compactText(s).length >= 3),
      ...(options.verifyTerms ?? []).filter(s => compactText(s).length >= 2),
    ]),
  ];
  sanitizePdfMetadata(outDoc, verifyTerms);
  const outBytes = await outDoc.save({ useObjectStreams: true });

  // Mandatory verification: reopen serialized PDF and confirm zero leaked PII strings on redacted pages
  const remainingLeaks: Array<{ page: number; text: string }> = [];
  if (verifyTerms.length) {
    const verifyDoc = await loadPdfJs(outBytes);
    try {
      const needles = verifyTerms.map(s => ({ raw: s, norm: compactText(s).toLowerCase() }));
      for (const pageNum of redactedPages) {
        const page = await verifyDoc.getPage(pageNum);
        try {
          const content = await page.getTextContent();
          const pageText = compactText(content.items.map(it => ('str' in it ? it.str : '')).join('')).toLowerCase();
          for (const needle of needles) {
            if (pageText.includes(needle.norm)) {
              remainingLeaks.push({ page: pageNum, text: needle.raw });
            }
          }
        } finally {
          page.cleanup();
        }
      }
    } finally {
      await verifyDoc.destroy();
    }
  }

  return {
    bytes: outBytes,
    redactedPages,
    removedMatches: boxes.length,
    verified: remainingLeaks.length === 0,
    remainingLeaks,
  };
}
