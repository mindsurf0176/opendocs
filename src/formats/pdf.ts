import { PDFDocument, PDFName, PDFNumber, StandardFonts, concatTransformationMatrix, degrees,
  popGraphicsState, pushGraphicsState, rgb, type PDFPage } from 'pdf-lib';
import {inspectPdfOriginal,originalPdfBytes} from './pdfOriginal';
import { embedUnicode } from './pdfUnicode';
import type { PdfAnnotation, PdfModel, PdfPageItem } from '../types/document';

export async function parsePdf(bytes: Uint8Array): Promise<PdfModel> {
  const pdfDoc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const count = pdfDoc.getPageCount();
  const pages: PdfPageItem[] = Array.from({ length: count }, (_, idx) => ({
    id: `pdf-page-${idx + 1}-${Math.random().toString(36).slice(2, 7)}`,
    sourceIndex: idx,
    rotation: 0,
  }));

  return {
    sourceBytes: new Uint8Array(bytes),
    original: inspectPdfOriginal(pdfDoc,bytes),
    pages,
    annotations: [],
  };
}

function hexToRgbTuple(hex: string): [number, number, number] {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return [0.1, 0.1, 0.1];
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  return [r, g, b];
}

function isWinAnsiSafe(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code > 0xff) return false;
  }
  return true;
}

function decodeDataUrlImage(dataUrl: string): { bytes: Uint8Array; isJpeg: boolean } | null {
  const m = dataUrl.match(/^data:image\/(png|jpe?g);base64,([A-Za-z0-9+/=]+)$/i);
  if (!m) return null;
  const isJpeg = m[1].toLowerCase().startsWith('jp');
  const binary = atob(m[2]);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return { bytes, isJpeg };
}

/**
 * Browser fallback: renders non-WinAnsi text (e.g. Korean/CJK) onto a HiDPI canvas as PNG
 * when a TTF/OTF Unicode font binary is not passed into serializePdf.
 */
async function renderUnicodeTextPng(
  text: string,
  fontSize: number,
  color: string,
  isNote: boolean,
): Promise<{ pngBytes: Uint8Array; widthPt: number; heightPt: number } | null> {
  if (typeof document === 'undefined') return null;
  const scale = 3;
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  const fontSpec = `${isNote ? '500' : '600'} ${fontSize * scale}px -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif`;
  ctx.font = fontSpec;

  const lines = text.split('\n');
  const padX = (isNote ? 10 : 4) * scale;
  const padY = (isNote ? 8 : 4) * scale;
  const lineH = fontSize * 1.35 * scale;
  const maxTextW = Math.max(...lines.map((l) => ctx.measureText(l).width), 24 * scale);

  canvas.width = Math.ceil(maxTextW + padX * 2);
  canvas.height = Math.ceil(lines.length * lineH + padY * 2);

  if (isNote) {
    ctx.fillStyle = '#fef9c3';
    ctx.strokeStyle = '#ca8a04';
    ctx.lineWidth = 1.5 * scale;
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.strokeRect(0, 0, canvas.width, canvas.height);
  }

  ctx.font = fontSpec;
  ctx.fillStyle = isNote ? '#713f12' : color;
  ctx.textBaseline = 'top';
  lines.forEach((line, i) => {
    ctx.fillText(line, padX, padY + i * lineH);
  });

  const dataUrl = canvas.toDataURL('image/png');
  const b64 = dataUrl.split(',')[1];
  const binary = atob(b64);
  const pngBytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) pngBytes[i] = binary.charCodeAt(i);

  return {
    pngBytes,
    widthPt: canvas.width / scale,
    heightPt: canvas.height / scale,
  };
}

// The UI stores normalized coordinates on the *visible*, rotated page. Draw
// in that coordinate system, leaving existing streams and page boxes intact.
export function beginAnnotationLayer(page: PDFPage) {
  const crop = page.getCropBox(), media = page.getMediaBox();
  const x = Math.max(crop.x, media.x), y = Math.max(crop.y, media.y);
  const right = Math.min(crop.x + crop.width, media.x + media.width);
  const top = Math.min(crop.y + crop.height, media.y + media.height);
  const rotation = (page.getRotation().angle % 360 + 360) % 360;
  const unit = page.node.lookupMaybe(PDFName.of('UserUnit'), PDFNumber)?.asNumber() ?? 1;
  if (!(right > x && top > y && unit > 0 && Number.isFinite(unit)) || rotation % 90)
    throw Error('주석을 넣을 PDF의 표시 영역 또는 회전을 확인할 수 없습니다.');
  const s = 1 / unit;
  const matrix = rotation === 90 ? concatTransformationMatrix(0, s, -s, 0, right, y)
    : rotation === 180 ? concatTransformationMatrix(-s, 0, 0, -s, right, top)
    : rotation === 270 ? concatTransformationMatrix(0, -s, s, 0, x, top)
    : concatTransformationMatrix(s, 0, 0, s, x, y);
  page.pushOperators(pushGraphicsState(), matrix);
  const [w, h] = [(right - x) * unit, (top - y) * unit];
  return rotation % 180 ? { width: h, height: w } : { width: w, height: h };
}

export async function serializePdf(
  model: PdfModel,
  options?: { unicodeFontBytes?: Uint8Array },
): Promise<Uint8Array> {
  const original = await originalPdfBytes(model, options?.unicodeFontBytes);
  const baseSrc = await PDFDocument.load(original, { ignoreEncryption: true, updateMetadata:false });
  const samePages=model.pages.length===baseSrc.getPageCount() &&
    model.pages.every((p,i)=>p.sourceIndex===i&&!p.externalPdfBytes&&!p.rotation);
  if (samePages && !model.annotations.length) return original;
  if (model.original?.restricted) throw Error('암호화 또는 서명된 PDF의 원본 저장을 지원하지 않습니다.');
  if (model.layoutLocked && !samePages) throw Error('원본 고정 중에는 PDF 쪽 수와 순서, 회전을 바꿀 수 없습니다.');
  const outDoc = samePages ? baseSrc : await PDFDocument.create();
  const asciiFont = await outDoc.embedFont(StandardFonts.Helvetica);

  const needsUnicode = model.annotations.some(
    (a) => a.text && !isWinAnsiSafe(a.text),
  );
  const unicodeFont = needsUnicode ? await embedUnicode(outDoc, options?.unicodeFontBytes) : undefined;

  const externalCache = new Map<Uint8Array, PDFDocument>();

  // Batch-copy all pages referencing baseSrc in a single copyPages() call so pdf-lib
  // deduplicates shared fonts & images across large multi-hundred-page PDFs.
  const baseIndices = model.pages
    .filter((p) => p.sourceIndex !== -1 && !p.externalPdfBytes)
    .map((p) => p.sourceIndex);
  const batchedBasePages =
    !samePages && baseIndices.length > 0 ? await outDoc.copyPages(baseSrc, baseIndices) : [];
  let baseCursor = 0;

  for (const pageItem of model.pages) {
    let page;
    if (samePages) {
      page=outDoc.getPage(pageItem.sourceIndex);
    } else if (pageItem.sourceIndex === -1) {
      page = outDoc.addPage([595.28, 841.89]);
    } else if (pageItem.externalPdfBytes) {
      let extDoc = externalCache.get(pageItem.externalPdfBytes);
      if (!extDoc) {
        extDoc = await PDFDocument.load(pageItem.externalPdfBytes, { ignoreEncryption: true });
        externalCache.set(pageItem.externalPdfBytes, extDoc);
      }
      const [copied] = await outDoc.copyPages(extDoc, [pageItem.sourceIndex]);
      page = outDoc.addPage(copied);
    } else {
      page = outDoc.addPage(batchedBasePages[baseCursor++]);
    }

    if (pageItem.rotation % 360 !== 0) {
      const existing = page.getRotation().angle;
      page.setRotation(degrees((existing + pageItem.rotation) % 360));
    }

    const pageAnnots: PdfAnnotation[] = model.annotations.filter((a) => a.pageId === pageItem.id);
    if (!pageAnnots.length) continue;
    const { width, height } = beginAnnotationLayer(page);

    for (const annot of pageAnnots) {
      const [r, g, b] = hexToRgbTuple(annot.color);

      if (annot.type === 'whiteout') {
        const w = (annot.w ?? 0.25) * width;
        const h = (annot.h ?? 0.04) * height;
        const x = annot.x * width;
        const y = height - annot.y * height - h;
        page.drawRectangle({
          x,
          y,
          width: w,
          height: h,
          color: rgb(1, 1, 1),
          opacity: 1,
        });
        if (annot.text?.trim()) {
          const fontSize = annot.fontSize ?? 12;
          const activeFont = isWinAnsiSafe(annot.text) ? asciiFont : unicodeFont?.(annot.text);
          if (activeFont) {
            page.drawText(annot.text, {
              x: x + 3,
              y: y + Math.max(2, (h - fontSize) / 2),
              size: fontSize,
              font: activeFont,
              color: rgb(r, g, b),
            });
          } else {
            const rendered = await renderUnicodeTextPng(annot.text, fontSize, annot.color, false);
            if (!rendered) throw Error('PDF 덧쓰기 글꼴이 없어 저장할 수 없습니다.');
            const pngImage = await outDoc.embedPng(rendered.pngBytes);
            page.drawImage(pngImage, {
              x: x + 2,
              y: y + Math.max(0, h - rendered.heightPt),
              width: Math.min(w, rendered.widthPt),
              height: Math.min(h, rendered.heightPt),
            });
          }
        }
      } else if (annot.type === 'highlight') {
        const w = (annot.w ?? 0.25) * width;
        const h = (annot.h ?? 0.03) * height;
        const x = annot.x * width;
        const y = height - annot.y * height - h;
        page.drawRectangle({
          x,
          y,
          width: w,
          height: h,
          color: rgb(r, g, b),
          opacity: 0.32,
        });
      } else if (annot.type === 'draw' && annot.points && annot.points.length >= 2) {
        for (let i = 1; i < annot.points.length; i++) {
          const p0 = annot.points[i - 1];
          const p1 = annot.points[i];
          page.drawLine({
            start: { x: p0.x * width, y: height - p0.y * height },
            end: { x: p1.x * width, y: height - p1.y * height },
            thickness: annot.strokeWidth ?? 2,
            color: rgb(r, g, b),
          });
        }
      } else if (annot.type === 'signature' && annot.imageDataUrl) {
        const decoded = decodeDataUrlImage(annot.imageDataUrl);
        if (decoded) {
          const img = decoded.isJpeg
            ? await outDoc.embedJpg(decoded.bytes)
            : await outDoc.embedPng(decoded.bytes);
          const w = (annot.w ?? 0.24) * width;
          const h = (annot.h ?? 0.1) * height;
          const x = annot.x * width;
          const y = height - annot.y * height - h;
          page.drawImage(img, { x, y, width: w, height: h });
        }
      } else if ((annot.type === 'text' || annot.type === 'note') && annot.text?.trim()) {
        const fontSize = annot.fontSize ?? (annot.type === 'note' ? 11 : 14);
        const x = annot.x * width;
        const topY = height - annot.y * height;
        const activeFont = isWinAnsiSafe(annot.text) ? asciiFont : unicodeFont?.(annot.text);

        if (activeFont) {
          if (annot.type === 'note') {
            const estWidth = activeFont.widthOfTextAtSize(annot.text, fontSize);
            const boxW = Math.max(120, estWidth + 16);
            const boxH = fontSize * 2.2;
            page.drawRectangle({
              x,
              y: topY - boxH,
              width: boxW,
              height: boxH,
              color: rgb(0.996, 0.976, 0.765),
              borderColor: rgb(0.79, 0.54, 0.02),
              borderWidth: 1,
            });
            page.drawText(annot.text, {
              x: x + 8,
              y: topY - fontSize - 6,
              size: fontSize,
              font: activeFont,
              color: rgb(0.44, 0.25, 0.07),
            });
          } else {
            page.drawText(annot.text, {
              x,
              y: topY - fontSize,
              size: fontSize,
              font: activeFont,
              color: rgb(r, g, b),
            });
          }
        } else {
          const rendered = await renderUnicodeTextPng(
            annot.text,
            fontSize,
            annot.color,
            annot.type === 'note',
          );
          if (!rendered) throw Error('PDF 주석 글꼴이 없어 저장할 수 없습니다.');
          const pngImage = await outDoc.embedPng(rendered.pngBytes);
          page.drawImage(pngImage, {
            x,
            y: topY - rendered.heightPt,
            width: rendered.widthPt,
            height: rendered.heightPt,
          });
        }
      }
    }
    page.pushOperators(popGraphicsState());
  }

  return outDoc.save({ updateFieldAppearances:false });
}

export async function mergePdfBytes(pdfByteList: Uint8Array[]): Promise<Uint8Array> {
  if (pdfByteList.length === 0) {
    throw new Error('병합할 PDF 파일이 최소 1개 이상 필요합니다.');
  }
  const merged = await PDFDocument.create();
  for (const bytes of pdfByteList) {
    const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    for (const p of copied) merged.addPage(p);
  }
  return merged.save();
}

export async function splitPdfBytes(
  bytes: Uint8Array,
  pageNumbers1Based: number[],
): Promise<Uint8Array> {
  const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const total = src.getPageCount();
  const validIndices = pageNumbers1Based
    .map((n) => Math.floor(n) - 1)
    .filter((i) => i >= 0 && i < total);
  if (validIndices.length === 0) {
    throw new Error(`유효한 페이지 번호가 없습니다 (전체 ${total}쪽).`);
  }
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, validIndices);
  for (const p of copied) out.addPage(p);
  return out.save();
}

export async function createBlankPdfBytes(title = 'OpenDocs PDF Document'): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  const page = pdfDoc.addPage([595.28, 841.89]);
  const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const bodyFont = await pdfDoc.embedFont(StandardFonts.Helvetica);

  page.drawText(title, {
    x: 56,
    y: 760,
    size: 22,
    font,
    color: rgb(0.09, 0.09, 0.11),
  });
  page.drawText('Editable PDF workspace — add text, highlights, freehand drawings, or merge pages.', {
    x: 56,
    y: 726,
    size: 11,
    font: bodyFont,
    color: rgb(0.32, 0.32, 0.36),
  });
  page.drawLine({
    start: { x: 56, y: 710 },
    end: { x: 539, y: 710 },
    thickness: 0.75,
    color: rgb(0.85, 0.85, 0.88),
  });
  page.drawText('Page 1 — Generated locally by OpenDocs (pdf-lib)', {
    x: 56,
    y: 682,
    size: 11,
    font: bodyFont,
    color: rgb(0.24, 0.24, 0.27),
  });

  const page2 = pdfDoc.addPage([595.28, 841.89]);
  page2.drawText('Page 2 — Notes & Page Operations', {
    x: 56,
    y: 760,
    size: 18,
    font,
    color: rgb(0.09, 0.09, 0.11),
  });
  page2.drawText('Try rotating, reordering, inserting blank pages, or annotating right on this page.', {
    x: 56,
    y: 728,
    size: 11,
    font: bodyFont,
    color: rgb(0.32, 0.32, 0.36),
  });

  return pdfDoc.save();
}
