import { marked } from 'marked';
import type { OpenDocument, SheetData, WorkbookModel } from '../types/document';
import { cellKey, evaluateCellValue, formatCellDisplay } from '../formats/spreadsheet';
import { renderPdfPagesToDataUrls } from './pdfBrowser';

export interface PrintSettings {
  paperSize: 'A4' | 'Letter' | 'B5';
  orientation: 'portrait' | 'landscape';
  marginMm: 10 | 18 | 25;
  scalePercent: number;
  showHeaderFooter: boolean;
  showPageNumbers: boolean;
  spreadsheetScope: 'active' | 'all';
  showGridlines: boolean;
  includeSlideNotes: boolean;
}

export function getDefaultPrintSettings(doc: OpenDocument): PrintSettings {
  const isPres = doc.payload.kind === 'presentation';
  return {
    paperSize: 'A4',
    orientation: isPres ? 'landscape' : 'portrait',
    marginMm: 18,
    scalePercent: 100,
    showHeaderFooter: true,
    showPageNumbers: true,
    spreadsheetScope: 'active',
    showGridlines: true,
    includeSlideNotes: false,
  };
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function renderSpreadsheetTable(
  sheet: SheetData,
  showGridlines: boolean,
  workbook?: WorkbookModel,
): string {
  let maxR = -1;
  let maxC = -1;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell.raw && !cell.style?.bg) continue;
    const [r, c] = k.split(':').map(Number);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  if (maxR < 0 || maxC < 0) {
    return `<h2>${escapeHtml(sheet.name)}</h2><p class="muted">(빈 시트)</p>`;
  }

  const origins = new Map<string, { colspan: number; rowspan: number }>();
  const covered = new Set<string>();
  for (const m of sheet.merges ?? []) {
    origins.set(cellKey(m.sRow, m.sCol), {
      colspan: m.eCol - m.sCol + 1,
      rowspan: m.eRow - m.sRow + 1,
    });
    for (let r = m.sRow; r <= m.eRow; r++) {
      for (let c = m.sCol; c <= m.eCol; c++) {
        if (r !== m.sRow || c !== m.sCol) covered.add(cellKey(r, c));
      }
    }
  }

  const colgroup = Array.from({ length: maxC + 1 }, (_, c) => {
    const w = sheet.colWidths?.[c];
    return `<col${w ? ` style="width:${w}px"` : ''} />`;
  }).join('');

  const rows: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const tds: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const k = cellKey(r, c);
      if (covered.has(k)) continue;
      const merge = origins.get(k);
      const cell = sheet.cells[k];
      const val = formatCellDisplay(
        evaluateCellValue(sheet, r, c, new Set(), workbook),
        cell?.style?.numFmt,
      );
      const styleParts: string[] = [];
      if (cell?.style?.bold) styleParts.push('font-weight:700');
      if (cell?.style?.italic) styleParts.push('font-style:italic');
      if (cell?.style?.color) styleParts.push(`color:${cell.style.color}`);
      if (cell?.style?.bg) styleParts.push(`background:${cell.style.bg}`);
      if (cell?.style?.align) styleParts.push(`text-align:${cell.style.align}`);
      const spanAttrs = [
        merge && merge.colspan > 1 ? `colspan="${merge.colspan}"` : '',
        merge && merge.rowspan > 1 ? `rowspan="${merge.rowspan}"` : '',
      ]
        .filter(Boolean)
        .join(' ');
      const s = styleParts.length ? ` style="${styleParts.join(';')}"` : '';
      tds.push(`<td${spanAttrs ? ` ${spanAttrs}` : ''}${s}>${escapeHtml(val)}</td>`);
    }
    rows.push(`<tr>${tds.join('')}</tr>`);
  }
  return `<h2>${escapeHtml(sheet.name)}</h2><table class="${showGridlines ? 'grid-on' : 'grid-off'}"><colgroup>${colgroup}</colgroup><tbody>${rows.join('')}</tbody></table>`;
}

function wrapHtmlDocument(
  title: string,
  body: string,
  s: PrintSettings,
  options?: { pdfFullBleed?: boolean; docHeader?: string; docFooter?: string },
): string {
  const pageSizeSpec = `${s.paperSize} ${s.orientation}`;
  const scaleFactor = Math.max(50, Math.min(150, s.scalePercent)) / 100;
  const widthPct = `${Math.round((100 / scaleFactor) * 100) / 100}%`;
  const pageMargin = options?.pdfFullBleed ? '6mm' : `${s.marginMm}mm`;

  const topHeader =
    s.showHeaderFooter && !options?.pdfFullBleed && options?.docHeader
      ? `<div class="hdr">${escapeHtml(options.docHeader)}</div>`
      : '';
  const bottomFooter =
    s.showHeaderFooter && !options?.pdfFullBleed && (options?.docFooter || s.showPageNumbers)
      ? `<div class="ftr">${options?.docFooter ? `<span>${escapeHtml(options.docFooter)}</span>` : ''}${s.showPageNumbers ? `<span class="page-hint">${escapeHtml(title)}</span>` : ''}</div>`
      : '';

  return `<!doctype html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  <title>${escapeHtml(title)}</title>
  <style>
    @page {
      size: ${pageSizeSpec};
      margin: ${pageMargin};
      ${
        s.showPageNumbers
          ? '@bottom-center { content: counter(page) " / " counter(pages); font-size: 10px; color: #64748b; }'
          : ''
      }
    }
    * { box-sizing: border-box; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif;
      color: #18181b;
      line-height: 1.65;
      margin: 0;
      padding: 0;
    }
    .print-scale-root {
      transform: scale(${scaleFactor});
      transform-origin: top left;
      width: ${widthPct};
    }
    .hdr { text-align: right; font-size: 11px; color: #64748b; border-bottom: 1px solid #e4e4e7; padding-bottom: 6px; margin-bottom: 16px; }
    .ftr { display: flex; justify-content: space-between; font-size: 11px; color: #64748b; border-top: 1px solid #e4e4e7; padding-top: 6px; margin-top: 20px; }
    .muted { color: #64748b; font-size: 12px; }
    table { border-collapse: collapse; width: 100%; margin: 12px 0; font-size: 12.5px; }
    table.grid-on th, table.grid-on td { border: 1px solid #cbd5e1; padding: 6px 8px; }
    table.grid-off th, table.grid-off td { border: none; padding: 6px 8px; border-bottom: 1px solid #f1f5f9; }
    th, td { border: 1px solid #cbd5e1; padding: 6px 8px; }
    th { background: #f1f5f9; font-weight: 600; text-align: left; }
    pre { white-space: pre-wrap; font-family: ui-monospace, Menlo, monospace; font-size: 12px; background: #f8fafc; padding: 12px; border-radius: 6px; border: 1px solid #e2e8f0; }
    img { max-width: 100%; height: auto; }
    .sheet-section { page-break-after: always; }
    .sheet-section:last-child { page-break-after: auto; }
    .slide-block { page-break-after: always; margin-bottom: 18px; }
    .slide-block:last-child { page-break-after: auto; }
    .slide { position: relative; width: 100%; border: 1px solid #cbd5e1; overflow: hidden; }
    .slide-num { position: absolute; right: 10px; bottom: 8px; font-size: 11px; color: #64748b; }
    .slide-notes { margin-top: 8px; padding: 8px 12px; border-left: 3px solid #94a3b8; background: #f8fafc; font-size: 12px; color: #334155; white-space: pre-wrap; }
    .pdf-page { page-break-after: always; text-align: center; margin-bottom: 12px; }
    .pdf-page:last-child { page-break-after: auto; }
    .pdf-page img { width: 100%; height: auto; border: 1px solid #e4e4e7; }
    @media print {
      .pdf-page img { border: none; }
    }
  </style>
</head>
<body>
  <div class="print-scale-root">
    ${topHeader}
    ${body}
    ${bottomFooter}
  </div>
</body>
</html>`;
}

/**
 * Synchronously builds printable HTML for non-PDF documents (also used by unit tests).
 */
export function buildPrintableHtml(
  doc: OpenDocument,
  partialSettings?: Partial<PrintSettings>,
): string {
  const s: PrintSettings = { ...getDefaultPrintSettings(doc), ...partialSettings };
  let body = '';
  let docHeader: string | undefined;
  let docFooter: string | undefined;

  if (doc.payload.kind === 'rich') {
    docHeader = doc.payload.data.headerText;
    docFooter = doc.payload.data.footerText;
    body = `<main>${doc.payload.data.html}</main>`;
  } else if (doc.payload.kind === 'text') {
    if (doc.format === 'markdown') {
      body = `<main>${marked.parse(doc.payload.data.content, { async: false }) as string}</main>`;
    } else {
      body = `<pre>${escapeHtml(doc.payload.data.content)}</pre>`;
    }
  } else if (doc.payload.kind === 'spreadsheet') {
    const wb = doc.payload.data;
    const sheets =
      s.spreadsheetScope === 'all'
        ? wb.sheets
        : [wb.sheets[wb.activeSheetIndex] ?? wb.sheets[0]].filter(Boolean);
    body = sheets
      .map(
        (sheet) =>
          `<section class="sheet-section">${renderSpreadsheetTable(sheet, s.showGridlines, wb)}</section>`,
      )
      .join('\n');
  } else if (doc.payload.kind === 'presentation') {
    const ratioCss = doc.payload.data.aspectRatio === '4:3' ? '4 / 3' : '16 / 9';
    body = doc.payload.data.slides
      .map((slide, idx) => {
        const els = slide.elements
          .map((el) => {
            const box = `position:absolute;left:${el.x}%;top:${el.y}%;width:${el.w}%;height:${el.h}%;`;
            if (el.type === 'shape') {
              const rad =
                el.shapeKind === 'ellipse' ? '9999px' : el.shapeKind === 'roundRect' ? '10px' : '0';
              const border = el.borderColor ? `border:1.5px solid ${el.borderColor};` : '';
              const innerText = el.text
                ? `<div style="width:100%;height:100%;display:flex;align-items:center;justify-content:center;padding:6px;text-align:${el.align ?? 'center'};font-size:${el.fontSize ?? 15}px;font-weight:${el.bold ? 700 : 400};color:${el.color ?? '#0f172a'};white-space:pre-wrap;">${escapeHtml(el.text)}</div>`
                : '';
              return `<div style="${box}background:${el.fill ?? '#dbeafe'};border-radius:${rad};${border}">${innerText}</div>`;
            }
            if (el.type === 'image' && el.imageDataUrl) {
              return `<img src="${el.imageDataUrl}" style="${box}object-fit:contain;" />`;
            }
            if (el.type === 'table' && el.tableRows) {
              const trs = el.tableRows
                .map((r) => `<tr>${r.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`)
                .join('');
              return `<div style="${box}"><table style="width:100%;height:100%;font-size:11px;margin:0;">${trs}</table></div>`;
            }
            return `<div style="${box}font-size:${el.fontSize ?? 16}px;font-weight:${el.bold ? 700 : 400};font-style:${el.italic ? 'italic' : 'normal'};color:${el.color ?? '#0f172a'};text-align:${el.align ?? 'left'};white-space:pre-wrap;">${escapeHtml(el.text ?? '')}</div>`;
          })
          .join('');
        const notesHtml =
          s.includeSlideNotes && slide.notes?.trim()
            ? `<div class="slide-notes"><strong>발표자 노트:</strong> ${escapeHtml(slide.notes.trim())}</div>`
            : '';
        return `<div class="slide-block"><section class="slide" style="aspect-ratio:${ratioCss};background:${slide.background}">${els}<span class="slide-num">${idx + 1}</span></section>${notesHtml}</div>`;
      })
      .join('');
  } else {
    body = `<p>${escapeHtml(doc.name)} — PDF 페이지를 렌더링 중입니다.</p>`;
  }

  return wrapHtmlDocument(doc.name, body, s, { docHeader, docFooter });
}

/**
 * Builds printable HTML asynchronously, including full PDF page+annotation rasterization.
 */
export async function buildPrintableHtmlAsync(
  doc: OpenDocument,
  partialSettings?: Partial<PrintSettings>,
): Promise<string> {
  if (doc.payload.kind !== 'pdf') {
    return buildPrintableHtml(doc, partialSettings);
  }
  const s: PrintSettings = { ...getDefaultPrintSettings(doc), ...partialSettings };
  const pages = await renderPdfPagesToDataUrls(doc.payload.data, 2.0);
  const body = pages
    .map(
      (p, idx) =>
        `<section class="pdf-page"><img src="${p.dataUrl}" alt="${escapeHtml(doc.name)} page ${idx + 1}" /></section>`,
    )
    .join('\n');
  return wrapHtmlDocument(doc.name, body || '<p>(빈 PDF)</p>', s, { pdfFullBleed: true });
}

/**
 * Prints HTML in a hidden iframe.
 */
export function printHtmlViaIframe(html: string): void {
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  const frameDoc = iframe.contentWindow?.document;
  if (!frameDoc || !iframe.contentWindow) {
    document.body.removeChild(iframe);
    return;
  }

  frameDoc.open();
  frameDoc.write(html);
  frameDoc.close();

  setTimeout(() => {
    iframe.contentWindow?.focus();
    iframe.contentWindow?.print();
    setTimeout(() => {
      if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
    }, 1000);
  }, 150);
}

/**
 * Opens an isolated print iframe to print or save any OpenDocs document as PDF.
 */
export async function printDocument(
  doc: OpenDocument,
  partialSettings?: Partial<PrintSettings>,
): Promise<void> {
  const html = await buildPrintableHtmlAsync(doc, partialSettings);
  printHtmlViaIframe(html);
}
