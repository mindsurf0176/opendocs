import { marked } from 'marked';
import type { OpenDocument, SheetData, WorkbookModel } from '../types/document';
import { cellKey, evaluateCellValue, formatCellDisplay } from '../formats/spreadsheet';
import { getExtension } from '../formats/registry';
import type { OfficeLayout, OfficeLayoutFormat, PrintTextRun } from './officeLayout';
import { PrintPageRangeError, selectPrintPageIndices } from './printPageRange';
import { selectPdfPages, type OfficePrintPage } from './printPdf';

export interface PrintSettings {
  officeSource?: 'original' | 'editor' | 'layout';
  paperSize: 'A4' | 'Letter' | 'B5';
  orientation: 'portrait' | 'landscape';
  marginMm: 10 | 18 | 25;
  scalePercent: number;
  showHeaderFooter: boolean;
  showPageNumbers: boolean;
  spreadsheetScope: 'active' | 'all';
  showGridlines: boolean;
  includeSlideNotes: boolean;
  /** 1-based physical pages; undefined prints the whole source. */
  pageRange?: string;
}

// The same standalone HTML is used by the iframe and the isolated Mac print renderer.
const printCsp = (withFonts = false) => `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; ${withFonts ? 'font-src data:; ' : ''}img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'" />`;

export type FixedPrintSource = { format: OfficeLayoutFormat | 'hwp' | 'hwpx' | 'pdf'; bytes: Uint8Array }
  | { format: 'xlsx' | 'ods'; bytes: Uint8Array; activeSheet?: string };

export function getOriginalPrintSource(doc: OpenDocument): FixedPrintSource | undefined {
  if (doc.payload.kind === 'rich') {
    const { originalFormat, originalBytes } = doc.payload.data;
    if (doc.format === originalFormat && originalBytes) return { format: originalFormat, bytes: originalBytes };
  }
  if (doc.format === 'pptx' && doc.payload.kind === 'presentation' && doc.payload.data.originalBytes) {
    return { format: 'pptx', bytes: doc.payload.data.originalBytes };
  }
  if (doc.payload.kind === 'spreadsheet' && doc.payload.data.originalBytes) {
    const format = doc.format === 'xls' && getExtension(doc.name) === 'ods' ? 'ods' : doc.format;
    if (format === 'xlsx' || format === 'ods') {
      const { originalBytes, sheets, activeSheetIndex } = doc.payload.data;
      return { format, bytes: originalBytes, activeSheet: sheets[activeSheetIndex]?.name };
    }
  }
  if (doc.payload.kind === 'pdf') return { format: 'pdf', bytes: doc.payload.data.savedPrintBytes ?? doc.payload.data.sourceBytes };
}

/** The same bytes as a normal save. Comparison and print never opt into a lossy rebuild. */
export async function currentPrintSource(doc: OpenDocument): Promise<FixedPrintSource> {
  const source = getOriginalPrintSource(doc);
  if (!source || source.format === 'ods' || source.format !== doc.format) throw Error('원본 양식을 찾을 수 없습니다.');
  if (!doc.dirty) return source;
  const { serializeDocumentToBytes } = await import('../formats');
  const { bytes, actualFormat } = await serializeDocumentToBytes(doc, source.format, { allowRebuild: false });
  if (actualFormat !== source.format) throw Error('원래 형식으로 저장할 수 없습니다.');
  return { ...source, bytes };
}

export function canPrintOriginal(doc: OpenDocument): boolean {
  return Boolean(getOriginalPrintSource(doc));
}

export function getDefaultPrintSettings(doc: OpenDocument): PrintSettings {
  const isPres = doc.payload.kind === 'presentation';
  return {
    officeSource: canPrintOriginal(doc) && !doc.dirty ? 'original' :
      canPrintOriginal(doc) && doc.payload.kind !== 'text' &&
        (doc.payload.kind === 'pdf' || doc.payload.data.layoutLocked || (doc.payload.kind === 'rich' && doc.payload.data.formMode)) ? 'layout' : 'editor',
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

// A print document only needs passive markup. Templates parse without loading its resources.
function passivePrintContent(html: string): string {
  if (typeof document === 'undefined') return html;
  const template = document.createElement('template');
  template.innerHTML = html;
  const omitted = 'script,style,iframe,object,embed,link,meta,base,form,input,button,textarea,select,template,video,audio,source,foreignObject,svg,math';
  template.content.querySelectorAll(omitted).forEach((el) => el.remove());
  for (const el of template.content.querySelectorAll('*')) {
    for (const attr of Array.from(el.attributes)) {
      if (/^(?:on|src|href)|^(?:is|action|formaction|ping|background|poster|data|xlink:href)$/i.test(attr.name)) {
        if (el.localName === 'img' && attr.name === 'src' && /^data:image\//i.test(attr.value)) continue;
        el.removeAttributeNode(attr);
      }
    }
  }
  return template.innerHTML;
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
  options?: { docHeader?: string; docFooter?: string },
): string {
  const { widthPt, heightPt } = fittedPageSize(s);
  const pageSizeSpec = s.paperSize === 'B5' ? `${widthPt}pt ${heightPt}pt` : `${s.paperSize} ${s.orientation}`;
  const scaleFactor = Math.max(50, Math.min(150, s.scalePercent)) / 100;
  const pageMargin = `${s.marginMm}mm`;

  const topHeader =
    s.showHeaderFooter && options?.docHeader
      ? `<div class="hdr">${escapeHtml(options.docHeader)}</div>`
      : '';
  const bottomFooter =
    s.showHeaderFooter && (options?.docFooter || s.showPageNumbers)
      ? `<div class="ftr">${options?.docFooter ? `<span>${escapeHtml(options.docFooter)}</span>` : ''}${s.showPageNumbers ? `<span class="page-hint">${escapeHtml(title)}</span>` : ''}</div>`
      : '';

  return `<!doctype html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  ${printCsp()}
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
    .print-scale-root { zoom: ${scaleFactor}; }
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
    pre, td, th { overflow-wrap: anywhere; }
    @media print { pre { background: transparent; } }
  </style>
</head>
<body>
  <div class="print-scale-root">
    ${topHeader}
    ${passivePrintContent(body)}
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

export interface PrintPreview {
  html: string;
  /** Source page indices in the rendered preview, even when some are excluded. */
  pageIndices?: number[];
  pageCount?: number;
  officePages?: OfficePrintPage[];
  pdfBytes?: Uint8Array;
  originalOfficeFallback?: boolean;
}

const MAX_OFFICE_PRINT_PIXELS = 4_000_000;
const MAX_OFFICE_PRINT_DATA_CHARS = 96 * 1024 * 1024;

function fittedPageSize(fit: Pick<PrintSettings, 'paperSize' | 'orientation'>) {
  const widths = { A4: [595.28, 841.89], Letter: [612, 792], B5: [498.90, 708.66] };
  const [w, h] = widths[fit.paperSize];
  return fit.orientation === 'landscape' ? { widthPt: h, heightPt: w } : { widthPt: w, heightPt: h };
}

// Preview and comparison must render the exact same bytes with the same page geometry.
export async function openPrintLayout(
  name: string, source: FixedPrintSource, allSheets: boolean, signal?: AbortSignal, pageRange?: string,
  currentDate = Date.now(),
): Promise<OfficeLayout> {
  signal?.throwIfAborted();
  const { format, bytes } = source;
  if (format === 'xlsx' || format === 'ods') {
    const { loadSpreadsheetPrintLayout } = await import('./xlsxPrintLayout');
    return loadSpreadsheetPrintLayout(format, bytes, source.activeSheet, allSheets, signal, name, new Date(currentDate));
  }
  if (format === 'pdf') return (await import('./pdfBrowser')).loadPdfPrintLayout(bytes, signal, pageRange);
  if (format === 'hwp' || format === 'hwpx') return (await import('./rhwpRenderer')).loadHangulPrintLayout(bytes, signal);
  return (await import('./officeLayout')).loadOfficeLayout(format, bytes, currentDate);
}

async function buildOriginalOfficePrintPreview(
  name: string,
  source: FixedPrintSource,
  allSheets: boolean,
  signal?: AbortSignal,
  fit?: Pick<PrintSettings, 'paperSize' | 'orientation' | 'marginMm' | 'scalePercent'>,
  pageRange?: string,
): Promise<PrintPreview> {
  signal?.throwIfAborted();
  const { format, bytes } = source;
  const layout = await openPrintLayout(name, source, allSheets, signal, pageRange);
  let printFonts = '';
  const pageLabel = layout.pageLabel ?? ((index: number) => format === 'pptx' ? `슬라이드 ${index + 1}` : `문서 ${index + 1}쪽`);
  const canvas = document.createElement('canvas');
  const pageRules: string[] = [];
  const pageStyles: string[] = [];
  const pageClasses = new Map<string, string>();
  const pages: string[] = [];
  const officePages: OfficePrintPage[] = [];
  let dataChars = 0;
  let pageIndices: number[];
  const renderLabel = (index: number) => escapeHtml(pageLabel(index));
  try {
    pageIndices = selectPrintPageIndices(pageRange, layout.count);
    for (const [position, index] of pageIndices.entries()) {
      signal?.throwIfAborted();
      const authored = layout.pageSize(index);
      const { widthPt, heightPt } = fit ? fittedPageSize(fit) : authored;
      const ratio = authored.widthPt / authored.heightPt;
      const imageWidth = Math.floor(Math.min(authored.widthPt * (200 / 72), 3000, 3000 * ratio, Math.sqrt(MAX_OFFICE_PRINT_PIXELS * ratio)));
      if (!Number.isFinite(imageWidth) || imageWidth < 1 || !Number.isFinite(ratio) || ratio <= 0) {
        throw new Error('Invalid print page size');
      }
      const margin = fit ? fit.marginMm * 72 / 25.4 : 0;
      const contentWidth = fit
        ? Math.min(widthPt - margin * 2, (heightPt - margin * 2) * ratio) * Math.min(100, fit.scalePercent) / 100
        : widthPt;
      const contentHeight = contentWidth / ratio;
      let markup = layout.svg?.(index);
      let dataUrl: string | undefined;
      let textRuns: PrintTextRun[] | undefined;
      // Hangul uses vector text in the browser and a positioned text layer in the fixed PDF.
      if (!markup || '__TAURI_INTERNALS__' in window || format === 'hwp' || format === 'hwpx') {
        await layout.render(canvas, index, imageWidth, 1);
        signal?.throwIfAborted();
        if (layout.hasMissingParts?.()) throw Error('표시되지 않은 요소가 있어 원본 양식을 인쇄할 수 없습니다.');
        dataUrl = canvas.toDataURL('image/png');
        if (!dataUrl.startsWith('data:image/png;')) throw new Error('Invalid print image');
        if (layout.textRuns && (format !== 'pdf' || fit)) {
          const factor = contentWidth / authored.widthPt;
          const left = (widthPt - contentWidth) / 2;
          const top = (heightPt - contentHeight) / 2;
          textRuns = (await layout.textRuns(index)).map(({ text, x, y, width, height, angle }) => ({
            text, x: left + x * factor, y: top + y * factor, width: width * factor, height: height * factor, angle,
          }));
          dataChars += textRuns.reduce((total, run) => total + run.text.length + 80, 0);
        }
      }
      dataChars += (markup?.length ?? 0) + (dataUrl?.length ?? 0);
      if (dataChars > MAX_OFFICE_PRINT_DATA_CHARS) throw new Error('Print image limit exceeded');
      markup ??= `<img src="${dataUrl}" alt="${renderLabel(index)}" />`;
      const size = `${widthPt}pt ${heightPt}pt`;
      let pageClass = pageClasses.get(size);
      if (!pageClass) {
        pageClass = `office-size-${pageClasses.size + 1}`;
        pageClasses.set(size, pageClass);
        pageRules.push(`@page ${pageClass} { size: ${size}; margin: 0; }`);
        pageStyles.push(`.${pageClass} { page: ${pageClass}; width: ${widthPt}pt; aspect-ratio: ${widthPt} / ${heightPt}; }`);
      }
      if (dataUrl) officePages.push({ dataUrl, widthPt, heightPt, imageWidthPt: contentWidth, imageHeightPt: contentHeight, textRuns });
      const formatClass = layout.svg ? 'hangul-print-page' : `${format}-print-page`;
      const style = fit ? ` style="width:${100 * contentWidth / widthPt}%;height:${100 * contentHeight / heightPt}%"` : '';
      const content = layout.svg || fit ? `<div class="fixed-print-content"${style}>${markup}</div>` : markup;
      pages.push(`<section class="office-print-page ${formatClass} ${pageClass}" data-page-number="${index + 1}" aria-label="${renderLabel(index)}">${content}</section>`);
      // Let the modal close or switch sources between rendered pages.
      if (position + 1 < pageIndices.length) await new Promise<void>((resolve) => setTimeout(resolve, 0));
    }
    if (!pages.length) throw new Error('No Office pages to print');
    if (layout.printFontCss) printFonts = await layout.printFontCss();
  } finally {
    layout.destroy();
    canvas.width = canvas.height = 0;
  }

  const html = `<!doctype html>
<html lang="ko"><head><meta charset="UTF-8" />${printCsp(Boolean(printFonts))}<title>${escapeHtml(name)}</title><style>
  ${printFonts}
  @page { size: ${pageClasses.keys().next().value}; margin: 0; }
  ${pageRules.join('\n  ')}
  ${pageStyles.join('\n  ')}
  body { margin: 0; }
  .office-print-page { margin: 0 auto; display: grid; place-items: center; overflow: hidden; }
  .fixed-print-content { width: 100%; height: 100%; min-width: 0; min-height: 0; }
  .office-print-page img, .fixed-print-content > svg { display: block; width: 100%; height: 100%; }
  @media screen {
    body { padding: 12px; background: #e4e4e7; }
    .office-print-page { max-width: 100%; margin-bottom: 12px; background: white; }
  }
  @media print {
    .office-print-page { break-inside: avoid; break-after: page; print-color-adjust: exact; }
    .office-print-page:last-child { break-after: auto; }
  }
</style></head><body>${pages.join('\n')}</body></html>`;
  const pdfBytes = format === 'pdf' && !fit
    ? pageIndices.length === layout.count ? bytes : await selectPdfPages(bytes, pageIndices)
    : undefined;
  return { html, officePages, pdfBytes, pageIndices, pageCount: layout.count };
}

/** Builds the same payload for the preview iframe and the system print dialog. */
export async function buildPrintPreview(
  doc: OpenDocument,
  partialSettings?: Partial<PrintSettings>,
  signal?: AbortSignal,
): Promise<PrintPreview> {
  signal?.throwIfAborted();
  const settings = { ...getDefaultPrintSettings(doc), ...partialSettings };
  const original = settings.officeSource === 'original' ? getOriginalPrintSource(doc) : undefined;
  if (settings.officeSource === 'layout') {
    const source = getOriginalPrintSource(doc);
    if (!source || source.format === 'ods') throw Error('원본 레이아웃이 없습니다.');
    const current = await currentPrintSource(doc);
    return buildOriginalOfficePrintPreview(doc.name, current, settings.spreadsheetScope === 'all', signal, undefined, settings.pageRange);
  }
  if (doc.payload.kind === 'pdf' && typeof window !== 'undefined') {
    const { serializePdf } = await import('../formats/pdf');
    const data = doc.payload.data;
    const bytes = original?.bytes ?? (doc.dirty ? await serializePdf(data) : data.savedPrintBytes ?? data.sourceBytes);
    return buildOriginalOfficePrintPreview(doc.name, { format: 'pdf', bytes }, false, signal, original ? undefined : settings, settings.pageRange);
  }
  if (original && typeof window !== 'undefined') {
    try {
      return await buildOriginalOfficePrintPreview(doc.name, original, settings.spreadsheetScope === 'all', signal, undefined, settings.pageRange);
    } catch (error) {
      signal?.throwIfAborted();
      if (error instanceof PrintPageRangeError) throw error;
      return { ...await buildEditorPrintPreview(doc, settings, signal), originalOfficeFallback: true };
    }
  }
  return buildEditorPrintPreview(doc, settings, signal);
}

export async function buildPdfPrintPreview(
  name: string, bytes: Uint8Array, pageRange: string | undefined, signal?: AbortSignal,
): Promise<PrintPreview> {
  return buildOriginalOfficePrintPreview(name, { format: 'pdf', bytes }, false, signal, undefined, pageRange);
}

let macPrintQueue = Promise.resolve();

export function paginateMacPrintHtml(html: string, settings: PrintSettings, signal?: AbortSignal): Promise<Uint8Array> {
  const next = macPrintQueue.then(async () => {
    signal?.throwIfAborted();
    const { invoke } = await import('@tauri-apps/api/core');
    signal?.throwIfAborted();
    // AppKit's implicit Korean fallback can embed a private CFF without a usable
    // Unicode map for PDF.js. Select the system's public TrueType Korean face.
    const nativeHtml = html.replace('</head>', `<style>
      body { font-family: Arial, AppleGothic, sans-serif; }
      pre, code { font-family: Menlo, AppleGothic, monospace; }
    </style></head>`);
    const bytes = await invoke<ArrayBuffer>('render_print_html_pdf', {
      html: nativeHtml, ...fittedPageSize(settings), marginPt: settings.marginMm * 72 / 25.4,
    });
    return new Uint8Array(bytes);
  });
  // A settings change cancels queued jobs; it does not interrupt an active AppKit operation.
  macPrintQueue = next.then(() => {}, () => {});
  return next;
}

export async function buildPrintableHtmlAsync(
  doc: OpenDocument,
  partialSettings?: Partial<PrintSettings>,
): Promise<string> {
  return (await buildPrintPreview(doc, partialSettings)).html;
}

async function buildEditorPrintPreview(doc: OpenDocument, settings: PrintSettings, signal?: AbortSignal): Promise<PrintPreview> {
  signal?.throwIfAborted();
  if (doc.payload.kind === 'rich' && (doc.format === 'hwpx' || doc.format === 'hwp') && typeof window !== 'undefined') {
    try {
      const data = doc.payload.data;
      const { prepareOriginal } = await import('../formats/richInPlaceDiff');
      const result = await prepareOriginal(data);
      if (!result) throw Error('원본 형식으로 편집 내용을 준비할 수 없습니다.');
      const {bytes} = result;
      return await buildOriginalOfficePrintPreview(doc.name, { format: doc.format, bytes }, false, signal, settings, settings.pageRange);
    } catch (error) {
      signal?.throwIfAborted();
      if (error instanceof PrintPageRangeError) throw error;
    }
  }
  return { html: buildPrintableHtml(doc, settings) };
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
  iframe.addEventListener('load', () => {
    const content = iframe.contentWindow;
    if (!content) { iframe.remove(); return; }
    content.addEventListener('afterprint', () => iframe.remove(), { once: true });
    void content.document.fonts.ready.then(() => {
      if (!iframe.isConnected) return;
      content.focus();
      content.print();
    });
  }, { once: true });
  iframe.srcdoc = html;
  document.body.appendChild(iframe);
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
