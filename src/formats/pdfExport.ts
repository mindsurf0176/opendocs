import { PDFDocument, StandardFonts, rgb, type PDFFont, type PDFPage } from 'pdf-lib';
import { pdfFontkit } from './pdfFontkit';
import type { SlideElement } from '../types/document';

export interface StructuredPdfTable {
  title?: string;
  headers: string[];
  rows: string[][];
}

export interface StructuredPdfBlock {
  tag: string;
  text: string;
  table?: StructuredPdfTable;
}

export interface StructuredPdfSlide {
  number: number;
  background: string;
  title?: string;
  texts: string[];
  notes?: string;
  aspectRatio: '16:9' | '4:3';
  elements?: SlideElement[];
}

export interface StructuredPdfContent {
  title: string;
  kind: 'blocks' | 'table' | 'slides';
  blocks?: StructuredPdfBlock[];
  tables?: StructuredPdfTable[];
  slides?: StructuredPdfSlide[];
  headerText?: string;
  footerText?: string;
}

const A4_PORTRAIT: [number, number] = [595.28, 841.89];
const A4_LANDSCAPE: [number, number] = [841.89, 595.28];

function toWinAnsiSafe(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0x20 && code <= 0xff && code !== 0x7f) {
      out += text[i];
    } else if (code === 0x09 || code === 0x0a || code === 0x0d) {
      out += ' ';
    } else {
      out += '?';
    }
  }
  return out;
}

function hexToRgb(hex?: string): [number, number, number] {
  const clean = (hex ?? '').replace('#', '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return [1, 1, 1];
  return [
    parseInt(clean.slice(0, 2), 16) / 255,
    parseInt(clean.slice(2, 4), 16) / 255,
    parseInt(clean.slice(4, 6), 16) / 255,
  ];
}

function decodeImageDataUrl(dataUrl: string): { bytes: Uint8Array; isJpeg: boolean } | null {
  const m = dataUrl.match(/^data:image\/(png|jpe?g);base64,([A-Za-z0-9+/=]+)$/i);
  if (!m) return null;
  const isJpeg = m[1].toLowerCase().startsWith('jp');
  const bin = atob(m[2]);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return { bytes, isJpeg };
}

function loadBrowserImage(src: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

function wrapTextByMeasure(
  text: string,
  maxWidth: number,
  measure: (s: string) => number,
): string[] {
  const normalized = text.replace(/\r\n/g, '\n');
  const paragraphs = normalized.split('\n');
  const lines: string[] = [];

  for (const para of paragraphs) {
    if (!para) {
      lines.push('');
      continue;
    }
    let current = '';
    for (const ch of para) {
      const candidate = current + ch;
      if (current && measure(candidate) > maxWidth) {
        lines.push(current);
        current = ch === ' ' ? '' : ch;
      } else {
        current = candidate;
      }
    }
    if (current || lines.length === 0) lines.push(current);
  }
  return lines;
}

function fitSingleLine(
  text: string,
  maxWidth: number,
  measure: (s: string) => number,
): string {
  const clean = text.replace(/\s+/g, ' ').trim();
  if (measure(clean) <= maxWidth) return clean;
  let out = '';
  for (const ch of clean) {
    if (measure(`${out}${ch}…`) > maxWidth) break;
    out += ch;
  }
  return out ? `${out}…` : '';
}

function drawVectorTable(
  outDoc: PDFDocument,
  state: { page: PDFPage; y: number; pageW: number; pageH: number; margin: number },
  table: StructuredPdfTable,
  font: PDFFont,
  isWinAnsiOnly: boolean,
): void {
  const safe = (s: string) => (isWinAnsiOnly ? toWinAnsiSafe(s) : s);
  const measure = (s: string) => font.widthOfTextAtSize(safe(s), 9.5);
  const availW = state.pageW - state.margin * 2;

  const ensureSpace = (needed: number) => {
    if (state.y - needed < state.margin) {
      state.page = outDoc.addPage([state.pageW, state.pageH]);
      state.y = state.pageH - state.margin;
    }
  };

  if (table.title) {
    ensureSpace(26);
    state.page.drawText(safe(table.title), {
      x: state.margin,
      y: state.y - 14,
      size: 13,
      font,
      color: rgb(0.09, 0.09, 0.11),
    });
    state.y -= 24;
  }

  const colCount = Math.max(
    1,
    table.headers.length,
    ...table.rows.map((r) => r.length),
  );
  const colW = availW / colCount;
  const rowH = 20;

  const drawRow = (cells: string[], isHeader: boolean) => {
    ensureSpace(rowH + 2);
    const yBottom = state.y - rowH;
    for (let c = 0; c < colCount; c++) {
      const x = state.margin + c * colW;
      state.page.drawRectangle({
        x,
        y: yBottom,
        width: colW,
        height: rowH,
        color: isHeader ? rgb(0.945, 0.96, 0.976) : rgb(1, 1, 1),
        borderColor: rgb(0.8, 0.84, 0.88),
        borderWidth: 0.6,
      });
      const txt = fitSingleLine(cells[c] ?? '', colW - 8, measure);
      if (txt) {
        state.page.drawText(safe(txt), {
          x: x + 4,
          y: yBottom + 6,
          size: 9.5,
          font,
          color: rgb(0.09, 0.09, 0.11),
        });
      }
    }
    state.y -= rowH;
  };

  if (table.headers.length > 0 && table.headers.some((h) => h.trim() !== '')) {
    drawRow(table.headers, true);
  }
  for (const r of table.rows) {
    drawRow(r, false);
  }
  state.y -= 10;
}

async function renderViaPdfLibFont(
  content: StructuredPdfContent,
  fontBytes?: Uint8Array,
): Promise<Uint8Array> {
  const outDoc = await PDFDocument.create();
  let font: PDFFont;
  let isWinAnsiOnly = false;
  if (fontBytes) {
    outDoc.registerFontkit(pdfFontkit);
    font = await outDoc.embedFont(fontBytes, { subset: true });
  } else {
    font = await outDoc.embedFont(StandardFonts.Helvetica);
    isWinAnsiOnly = true;
  }

  const safe = (s: string) => (isWinAnsiOnly ? toWinAnsiSafe(s) : s);

  if (content.kind === 'slides') {
    const [pageW, pageH] = A4_LANDSCAPE;
    const margin = 42;
    const slides = content.slides ?? [];
    for (const slide of slides.length > 0
      ? slides
      : [{ number: 1, background: '#FFFFFF', title: content.title, texts: [], aspectRatio: '16:9' as const }]) {
      const page = outDoc.addPage([pageW, pageH]);
      const [br, bg, bb] = hexToRgb(slide.background);
      const slideBoxH = slide.notes ? pageH - margin * 2 - 90 : pageH - margin * 2;
      const slideBoxW = slide.aspectRatio === '4:3' ? Math.min(pageW - margin * 2, (slideBoxH * 4) / 3) : pageW - margin * 2;
      const slideBoxX = (pageW - slideBoxW) / 2;
      const slideBoxY = pageH - margin - slideBoxH;

      page.drawRectangle({
        x: slideBoxX,
        y: slideBoxY,
        width: slideBoxW,
        height: slideBoxH,
        color: rgb(br, bg, bb),
        borderColor: rgb(0.8, 0.84, 0.88),
        borderWidth: 0.9,
      });

      const darkBg = br * 0.299 + bg * 0.587 + bb * 0.114 < 0.45;
      const textColor = darkBg ? rgb(0.97, 0.98, 0.99) : rgb(0.09, 0.09, 0.11);

      if (slide.elements && slide.elements.length > 0) {
        const scaleRatio = Math.max(0.55, Math.min(0.9, slideBoxW / 920));
        for (const el of slide.elements) {
          const ex = slideBoxX + (el.x / 100) * slideBoxW;
          const ew = Math.max(12, (el.w / 100) * slideBoxW);
          const eh = Math.max(10, (el.h / 100) * slideBoxH);
          const eyTop = slideBoxY + slideBoxH - (el.y / 100) * slideBoxH;
          const eyBottom = eyTop - eh;

          if (el.type === 'shape') {
            const [fr, fg, fb] = hexToRgb(el.fill ?? '#DBEAFE');
            const [lr, lg, lb] = el.borderColor ? hexToRgb(el.borderColor) : [fr, fg, fb];
            if (el.shapeKind === 'ellipse') {
              page.drawEllipse({
                x: ex + ew / 2,
                y: eyBottom + eh / 2,
                xScale: ew / 2,
                yScale: eh / 2,
                color: rgb(fr, fg, fb),
                borderColor: el.borderColor ? rgb(lr, lg, lb) : undefined,
                borderWidth: el.borderColor ? 1 : 0,
              });
            } else {
              page.drawRectangle({
                x: ex,
                y: eyBottom,
                width: ew,
                height: eh,
                color: rgb(fr, fg, fb),
                borderColor: el.borderColor ? rgb(lr, lg, lb) : undefined,
                borderWidth: el.borderColor ? 1 : 0,
              });
            }
            if (el.text?.trim()) {
              const size = Math.max(8, Math.round((el.fontSize ?? 16) * scaleRatio));
              const [tr, tg, tb] = hexToRgb(el.color ?? '#0F172A');
              const lines = wrapTextByMeasure(el.text, Math.max(24, ew - 12), (s) =>
                font.widthOfTextAtSize(safe(s), size),
              );
              const lineH = size * 1.3;
              const blockH = lines.length * lineH;
              let ly = eyBottom + eh / 2 + blockH / 2 - size;
              for (const line of lines) {
                if (ly < eyBottom + 2) break;
                const tw = font.widthOfTextAtSize(safe(line), size);
                const lx =
                  el.align === 'right'
                    ? ex + ew - tw - 6
                    : el.align === 'left'
                      ? ex + 6
                      : ex + Math.max(4, (ew - tw) / 2);
                page.drawText(safe(line), {
                  x: lx,
                  y: ly,
                  size,
                  font,
                  color: rgb(tr, tg, tb),
                });
                ly -= lineH;
              }
            }
          } else if (el.type === 'text') {
            if (el.fill) {
              const [fr, fg, fb] = hexToRgb(el.fill);
              page.drawRectangle({
                x: ex,
                y: eyBottom,
                width: ew,
                height: eh,
                color: rgb(fr, fg, fb),
              });
            }
            if (el.text?.trim()) {
              const size = Math.max(8, Math.round((el.fontSize ?? 18) * scaleRatio));
              const [tr, tg, tb] = el.color ? hexToRgb(el.color) : [0.06, 0.09, 0.16];
              const lines = wrapTextByMeasure(el.text, Math.max(24, ew - 8), (s) =>
                font.widthOfTextAtSize(safe(s), size),
              );
              const lineH = size * 1.32;
              let ly = eyTop - size - 4;
              for (const line of lines) {
                if (ly < eyBottom + 2) break;
                const tw = font.widthOfTextAtSize(safe(line), size);
                const lx =
                  el.align === 'center'
                    ? ex + Math.max(4, (ew - tw) / 2)
                    : el.align === 'right'
                      ? ex + Math.max(4, ew - tw - 4)
                      : ex + 4;
                page.drawText(safe(line), {
                  x: lx,
                  y: ly,
                  size,
                  font,
                  color: rgb(tr, tg, tb),
                });
                ly -= lineH;
              }
            }
          } else if (el.type === 'table' && el.tableRows && el.tableRows.length > 0) {
            const rows = el.tableRows;
            const colCount = Math.max(1, ...rows.map((r) => r.length));
            const cellW = ew / colCount;
            const cellH = Math.max(14, eh / rows.length);
            const tMeasure = (s: string) => font.widthOfTextAtSize(safe(s), 8.5);
            rows.forEach((row, rIdx) => {
              const cyBottom = eyTop - (rIdx + 1) * cellH;
              if (cyBottom < eyBottom - 4) return;
              for (let c = 0; c < colCount; c++) {
                const cx = ex + c * cellW;
                page.drawRectangle({
                  x: cx,
                  y: cyBottom,
                  width: cellW,
                  height: cellH,
                  color: rIdx === 0 ? rgb(0.945, 0.96, 0.976) : rgb(1, 1, 1),
                  borderColor: rgb(0.8, 0.84, 0.88),
                  borderWidth: 0.6,
                });
                const fitted = fitSingleLine(row[c] ?? '', Math.max(10, cellW - 6), tMeasure);
                if (fitted) {
                  page.drawText(safe(fitted), {
                    x: cx + 3,
                    y: cyBottom + Math.max(3, (cellH - 8.5) / 2),
                    size: 8.5,
                    font,
                    color: rgb(0.09, 0.09, 0.11),
                  });
                }
              }
            });
          } else if (el.type === 'image' && el.imageDataUrl) {
            const decoded = decodeImageDataUrl(el.imageDataUrl);
            if (decoded) {
              try {
                const img = decoded.isJpeg
                  ? await outDoc.embedJpg(decoded.bytes)
                  : await outDoc.embedPng(decoded.bytes);
                const imgRatio = img.width / Math.max(1, img.height);
                const boxRatio = ew / Math.max(1, eh);
                let dw = ew;
                let dh = eh;
                if (imgRatio > boxRatio) {
                  dh = ew / imgRatio;
                } else {
                  dw = eh * imgRatio;
                }
                page.drawImage(img, {
                  x: ex + (ew - dw) / 2,
                  y: eyBottom + (eh - dh) / 2,
                  width: dw,
                  height: dh,
                });
              } catch {
                // Skip invalid embedded slide image
              }
            }
          }
        }
      } else {
        let curY = slideBoxY + slideBoxH - 36;

        if (slide.title) {
          const lines = wrapTextByMeasure(slide.title, slideBoxW - 56, (s) =>
            font.widthOfTextAtSize(safe(s), 20),
          );
          for (const line of lines) {
            if (curY < slideBoxY + 24) break;
            page.drawText(safe(line), { x: slideBoxX + 28, y: curY, size: 20, font, color: textColor });
            curY -= 28;
          }
          curY -= 6;
        }

        for (const txt of slide.texts) {
          const lines = wrapTextByMeasure(txt, slideBoxW - 56, (s) =>
            font.widthOfTextAtSize(safe(s), 13),
          );
          for (const line of lines) {
            if (curY < slideBoxY + 22) break;
            page.drawText(safe(line), { x: slideBoxX + 28, y: curY, size: 13, font, color: textColor });
            curY -= 19;
          }
          curY -= 6;
        }
      }

      page.drawText(safe(`Slide ${slide.number}`), {
        x: slideBoxX + slideBoxW - 60,
        y: slideBoxY + 10,
        size: 9.5,
        font,
        color: darkBg ? rgb(0.8, 0.84, 0.9) : rgb(0.42, 0.45, 0.5),
      });

      if (slide.notes?.trim()) {
        const noteLines = wrapTextByMeasure(`Notes: ${slide.notes}`, pageW - margin * 2, (s) =>
          font.widthOfTextAtSize(safe(s), 10),
        );
        let ny = slideBoxY - 18;
        for (const nl of noteLines.slice(0, 4)) {
          page.drawText(safe(nl), {
            x: margin,
            y: ny,
            size: 10,
            font,
            color: rgb(0.32, 0.35, 0.4),
          });
          ny -= 14;
        }
      }
    }
    return outDoc.save();
  }

  if (content.kind === 'table') {
    const tables = content.tables ?? [];
    const maxCols = Math.max(1, ...tables.map((t) => Math.max(t.headers.length, ...(t.rows.map((r) => r.length)))));
    const [pageW, pageH] = maxCols > 6 ? A4_LANDSCAPE : A4_PORTRAIT;
    const margin = 42;
    const state = {
      page: outDoc.addPage([pageW, pageH]),
      y: pageH - margin,
      pageW,
      pageH,
      margin,
    };
    for (const tbl of tables) {
      drawVectorTable(outDoc, state, tbl, font, isWinAnsiOnly);
    }
    return outDoc.save();
  }

  // Blocks
  const [pageW, pageH] = A4_PORTRAIT;
  const margin = 52;
  const availW = pageW - margin * 2;
  const state = {
    page: outDoc.addPage([pageW, pageH]),
    y: pageH - margin,
    pageW,
    pageH,
    margin,
  };

  if (content.headerText) {
    state.page.drawText(safe(content.headerText), {
      x: margin,
      y: pageH - 30,
      size: 9,
      font,
      color: rgb(0.45, 0.48, 0.52),
    });
  }

  const ensureLineSpace = (lineH: number) => {
    if (state.y - lineH < margin) {
      state.page = outDoc.addPage([pageW, pageH]);
      state.y = pageH - margin;
    }
  };

  for (const block of content.blocks ?? []) {
    if (block.table) {
      drawVectorTable(outDoc, state, block.table, font, isWinAnsiOnly);
      continue;
    }
    if (block.tag === 'hr') {
      ensureLineSpace(16);
      state.page.drawLine({
        start: { x: margin, y: state.y - 6 },
        end: { x: pageW - margin, y: state.y - 6 },
        thickness: 0.7,
        color: rgb(0.82, 0.84, 0.88),
      });
      state.y -= 16;
      continue;
    }
    const size =
      block.tag === 'h1' ? 18 : block.tag === 'h2' ? 14.5 : block.tag === 'h3' ? 12.5 : 10.5;
    const lineH = size * 1.45;
    const indent = block.tag === 'li' ? 14 : block.tag === 'blockquote' ? 16 : 0;
    const prefix = block.tag === 'li' ? '• ' : block.tag === 'blockquote' ? '│ ' : '';
    const text = `${prefix}${block.text}`;
    const lines = wrapTextByMeasure(text, availW - indent, (s) =>
      font.widthOfTextAtSize(safe(s), size),
    );
    for (const line of lines) {
      ensureLineSpace(lineH);
      state.page.drawText(safe(line), {
        x: margin + indent,
        y: state.y - size,
        size,
        font,
        color: block.tag === 'blockquote' ? rgb(0.32, 0.35, 0.4) : rgb(0.09, 0.09, 0.11),
      });
      state.y -= lineH;
    }
    state.y -= block.tag.startsWith('h') ? 6 : 4;
  }

  return outDoc.save();
}

function canUseBrowserCanvas(): boolean {
  if (typeof document === 'undefined') return false;
  if (typeof navigator !== 'undefined' && /jsdom/i.test(navigator.userAgent)) return false;
  try {
    const c = document.createElement('canvas');
    c.width = 4;
    c.height = 4;
    const ctx = c.getContext('2d');
    if (!ctx || typeof ctx.fillText !== 'function') return false;
    return c.toDataURL('image/png').startsWith('data:image/png');
  } catch {
    return false;
  }
}

function dataUrlToUint8Array(dataUrl: string): Uint8Array {
  const b64 = dataUrl.split(',')[1] ?? '';
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

async function renderViaBrowserCanvas(content: StructuredPdfContent): Promise<Uint8Array> {
  const outDoc = await PDFDocument.create();
  const scale = 2;
  const fontFamily = '-apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif';

  const makePageCanvas = (wPt: number, hPt: number) => {
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(wPt * scale);
    canvas.height = Math.round(hPt * scale);
    const ctx = canvas.getContext('2d')!;
    ctx.scale(scale, scale);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, wPt, hPt);
    ctx.textBaseline = 'top';
    return { canvas, ctx, wPt, hPt };
  };

  const commitPage = async (canvas: HTMLCanvasElement, wPt: number, hPt: number) => {
    const pngBytes = dataUrlToUint8Array(canvas.toDataURL('image/png'));
    const img = await outDoc.embedPng(pngBytes);
    const page = outDoc.addPage([wPt, hPt]);
    page.drawImage(img, { x: 0, y: 0, width: wPt, height: hPt });
  };

  if (content.kind === 'slides') {
    const [wPt, hPt] = A4_LANDSCAPE;
    const margin = 42;
    const slides = content.slides ?? [];
    for (const slide of slides.length > 0
      ? slides
      : [{ number: 1, background: '#FFFFFF', title: content.title, texts: [], aspectRatio: '16:9' as const }]) {
      const { canvas, ctx } = makePageCanvas(wPt, hPt);
      const boxH = slide.notes ? hPt - margin * 2 - 90 : hPt - margin * 2;
      const boxW = slide.aspectRatio === '4:3' ? Math.min(wPt - margin * 2, (boxH * 4) / 3) : wPt - margin * 2;
      const boxX = (wPt - boxW) / 2;
      const boxY = margin;

      ctx.fillStyle = slide.background || '#ffffff';
      ctx.fillRect(boxX, boxY, boxW, boxH);
      ctx.strokeStyle = '#cbd5e1';
      ctx.lineWidth = 1;
      ctx.strokeRect(boxX, boxY, boxW, boxH);

      const [r, g, b] = hexToRgb(slide.background);
      const darkBg = r * 0.299 + g * 0.587 + b * 0.114 < 0.45;

      if (slide.elements && slide.elements.length > 0) {
        const scaleRatio = Math.max(0.55, Math.min(0.9, boxW / 920));
        for (const el of slide.elements) {
          const ex = boxX + (el.x / 100) * boxW;
          const ey = boxY + (el.y / 100) * boxH;
          const ew = Math.max(12, (el.w / 100) * boxW);
          const eh = Math.max(10, (el.h / 100) * boxH);

          if (el.type === 'shape') {
            ctx.fillStyle = el.fill ?? '#DBEAFE';
            ctx.beginPath();
            if (el.shapeKind === 'ellipse') {
              ctx.ellipse(ex + ew / 2, ey + eh / 2, ew / 2, eh / 2, 0, 0, Math.PI * 2);
            } else if (el.shapeKind === 'roundRect' && typeof ctx.roundRect === 'function') {
              ctx.roundRect(ex, ey, ew, eh, 8);
            } else {
              ctx.rect(ex, ey, ew, eh);
            }
            ctx.fill();
            if (el.borderColor) {
              ctx.strokeStyle = el.borderColor;
              ctx.lineWidth = 1;
              ctx.stroke();
            }
            if (el.text?.trim()) {
              const size = Math.max(8, Math.round((el.fontSize ?? 16) * scaleRatio));
              ctx.font = `${el.bold ? '700' : '400'} ${size}px ${fontFamily}`;
              ctx.fillStyle = el.color ?? '#0F172A';
              const lines = wrapTextByMeasure(el.text, Math.max(24, ew - 12), (s) =>
                ctx.measureText(s).width,
              );
              const lineH = size * 1.3;
              let ly = ey + Math.max(4, (eh - lines.length * lineH) / 2);
              for (const line of lines) {
                const tw = ctx.measureText(line).width;
                const lx =
                  el.align === 'right'
                    ? ex + ew - tw - 6
                    : el.align === 'left'
                      ? ex + 6
                      : ex + Math.max(4, (ew - tw) / 2);
                ctx.fillText(line, lx, ly);
                ly += lineH;
              }
            }
          } else if (el.type === 'text') {
            if (el.fill) {
              ctx.fillStyle = el.fill;
              ctx.fillRect(ex, ey, ew, eh);
            }
            if (el.text?.trim()) {
              const size = Math.max(8, Math.round((el.fontSize ?? 18) * scaleRatio));
              ctx.font = `${el.bold ? '700' : '400'} ${size}px ${fontFamily}`;
              ctx.fillStyle = el.color ?? '#0F172A';
              const lines = wrapTextByMeasure(el.text, Math.max(24, ew - 8), (s) =>
                ctx.measureText(s).width,
              );
              const lineH = size * 1.32;
              let ly = ey + 4;
              for (const line of lines) {
                if (ly + size > ey + eh) break;
                const tw = ctx.measureText(line).width;
                const lx =
                  el.align === 'center'
                    ? ex + Math.max(4, (ew - tw) / 2)
                    : el.align === 'right'
                      ? ex + Math.max(4, ew - tw - 4)
                      : ex + 4;
                ctx.fillText(line, lx, ly);
                ly += lineH;
              }
            }
          } else if (el.type === 'table' && el.tableRows && el.tableRows.length > 0) {
            const rows = el.tableRows;
            const colCount = Math.max(1, ...rows.map((row) => row.length));
            const cellW = ew / colCount;
            const cellH = Math.max(14, eh / rows.length);
            rows.forEach((row, rIdx) => {
              const cy = ey + rIdx * cellH;
              for (let c = 0; c < colCount; c++) {
                const cx = ex + c * cellW;
                ctx.fillStyle = rIdx === 0 ? '#F1F5F9' : '#FFFFFF';
                ctx.fillRect(cx, cy, cellW, cellH);
                ctx.strokeStyle = '#CBD5E1';
                ctx.lineWidth = 0.7;
                ctx.strokeRect(cx, cy, cellW, cellH);
                ctx.fillStyle = '#0F172A';
                ctx.font = `${rIdx === 0 ? '600' : '400'} 8.5px ${fontFamily}`;
                const fitted = fitSingleLine(
                  row[c] ?? '',
                  Math.max(10, cellW - 6),
                  (s) => ctx.measureText(s).width,
                );
                if (fitted) ctx.fillText(fitted, cx + 3, cy + Math.max(3, (cellH - 9) / 2));
              }
            });
          } else if (el.type === 'image' && el.imageDataUrl) {
            const img = await loadBrowserImage(el.imageDataUrl);
            if (img && img.naturalWidth > 0 && img.naturalHeight > 0) {
              const imgRatio = img.naturalWidth / img.naturalHeight;
              const boxRatio = ew / Math.max(1, eh);
              let dw = ew;
              let dh = eh;
              if (imgRatio > boxRatio) dh = ew / imgRatio;
              else dw = eh * imgRatio;
              ctx.drawImage(img, ex + (ew - dw) / 2, ey + (eh - dh) / 2, dw, dh);
            }
          }
        }
      } else {
        ctx.fillStyle = darkBg ? '#f8fafc' : '#0f172a';
        let curY = boxY + 26;

        if (slide.title) {
          ctx.font = `700 20px ${fontFamily}`;
          for (const line of wrapTextByMeasure(slide.title, boxW - 52, (s) => ctx.measureText(s).width)) {
            ctx.fillText(line, boxX + 26, curY);
            curY += 28;
          }
          curY += 8;
        }

        ctx.font = `400 13px ${fontFamily}`;
        for (const txt of slide.texts) {
          for (const line of wrapTextByMeasure(txt, boxW - 52, (s) => ctx.measureText(s).width)) {
            if (curY > boxY + boxH - 26) break;
            ctx.fillText(line, boxX + 26, curY);
            curY += 19;
          }
          curY += 6;
        }
      }

      if (slide.notes?.trim()) {
        ctx.fillStyle = '#475569';
        ctx.font = `400 10px ${fontFamily}`;
        let ny = boxY + boxH + 14;
        for (const nl of wrapTextByMeasure(`발표자 노트: ${slide.notes}`, wPt - margin * 2, (s) =>
          ctx.measureText(s).width,
        ).slice(0, 4)) {
          ctx.fillText(nl, margin, ny);
          ny += 14;
        }
      }

      await commitPage(canvas, wPt, hPt);
    }
    return outDoc.save();
  }

  const maxCols =
    content.kind === 'table'
      ? Math.max(1, ...(content.tables ?? []).map((t) => Math.max(t.headers.length, ...(t.rows.map((r) => r.length)))))
      : 1;
  const [wPt, hPt] = content.kind === 'table' && maxCols > 6 ? A4_LANDSCAPE : A4_PORTRAIT;
  const margin = content.kind === 'table' ? 40 : 52;
  const availW = wPt - margin * 2;
  let cur = makePageCanvas(wPt, hPt);
  let curY = margin;

  const newPage = async () => {
    await commitPage(cur.canvas, wPt, hPt);
    cur = makePageCanvas(wPt, hPt);
    curY = margin;
  };

  const renderTable = async (table: StructuredPdfTable) => {
    if (table.title) {
      if (curY + 26 > hPt - margin) await newPage();
      cur.ctx.fillStyle = '#0f172a';
      cur.ctx.font = `700 13px ${fontFamily}`;
      cur.ctx.fillText(table.title, margin, curY);
      curY += 22;
    }
    const colCount = Math.max(1, table.headers.length, ...table.rows.map((r) => r.length));
    const colW = availW / colCount;
    const rowH = 20;
    const drawRow = async (cells: string[], isHeader: boolean) => {
      if (curY + rowH > hPt - margin) await newPage();
      for (let c = 0; c < colCount; c++) {
        const x = margin + c * colW;
        cur.ctx.fillStyle = isHeader ? '#f1f5f9' : '#ffffff';
        cur.ctx.fillRect(x, curY, colW, rowH);
        cur.ctx.strokeStyle = '#cbd5e1';
        cur.ctx.lineWidth = 0.7;
        cur.ctx.strokeRect(x, curY, colW, rowH);
        cur.ctx.fillStyle = '#0f172a';
        cur.ctx.font = `${isHeader ? '600' : '400'} 9.5px ${fontFamily}`;
        const fitted = fitSingleLine(cells[c] ?? '', colW - 8, (s) => cur.ctx.measureText(s).width);
        if (fitted) cur.ctx.fillText(fitted, x + 4, curY + 5);
      }
      curY += rowH;
    };
    if (table.headers.some((h) => h.trim() !== '')) await drawRow(table.headers, true);
    for (const r of table.rows) await drawRow(r, false);
    curY += 10;
  };

  if (content.kind === 'table') {
    for (const tbl of content.tables ?? []) {
      await renderTable(tbl);
    }
    await commitPage(cur.canvas, wPt, hPt);
    return outDoc.save();
  }

  for (const block of content.blocks ?? []) {
    if (block.table) {
      await renderTable(block.table);
      continue;
    }
    if (block.tag === 'hr') {
      if (curY + 14 > hPt - margin) await newPage();
      cur.ctx.strokeStyle = '#d4d4d8';
      cur.ctx.beginPath();
      cur.ctx.moveTo(margin, curY + 6);
      cur.ctx.lineTo(wPt - margin, curY + 6);
      cur.ctx.stroke();
      curY += 14;
      continue;
    }
    const size =
      block.tag === 'h1' ? 18 : block.tag === 'h2' ? 14.5 : block.tag === 'h3' ? 12.5 : 10.5;
    const weight = block.tag.startsWith('h') ? '700' : '400';
    const lineH = size * 1.45;
    const indent = block.tag === 'li' ? 14 : block.tag === 'blockquote' ? 16 : 0;
    const prefix = block.tag === 'li' ? '• ' : block.tag === 'blockquote' ? '│ ' : '';
    cur.ctx.font = `${weight} ${size}px ${fontFamily}`;
    cur.ctx.fillStyle = block.tag === 'blockquote' ? '#475569' : '#0f172a';
    const lines = wrapTextByMeasure(`${prefix}${block.text}`, availW - indent, (s) =>
      cur.ctx.measureText(s).width,
    );
    for (const line of lines) {
      if (curY + lineH > hPt - margin) {
        await newPage();
        cur.ctx.font = `${weight} ${size}px ${fontFamily}`;
        cur.ctx.fillStyle = block.tag === 'blockquote' ? '#475569' : '#0f172a';
      }
      cur.ctx.fillText(line, margin + indent, curY);
      curY += lineH;
    }
    curY += block.tag.startsWith('h') ? 6 : 4;
  }

  await commitPage(cur.canvas, wPt, hPt);
  return outDoc.save();
}

export async function renderStructuredToPdfBytes(
  content: StructuredPdfContent,
  options?: { unicodeFontBytes?: Uint8Array },
): Promise<Uint8Array> {
  if (options?.unicodeFontBytes) {
    return renderViaPdfLibFont(content, options.unicodeFontBytes);
  }
  if (canUseBrowserCanvas()) {
    return renderViaBrowserCanvas(content);
  }
  return renderViaPdfLibFont(content);
}
