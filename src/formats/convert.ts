import { marked } from 'marked';
import type { OpenDocument, SheetData, WorkbookModel } from '../types/document';
import { serializeDocx } from './docx';
import { serializeHwpx } from './hwpx';
import { prepareOriginal } from './richInPlaceDiff';
import { serializePptx } from './pptx';
import { serializePdf } from './pdf';
import { serializeTextDocument } from './text';
import {
  cellKey,
  colIndexToLetter,
  evaluateCellValue,
  formatCellDisplay,
  serializeCsv,
  serializeXlsx,
} from './spreadsheet';
import { renderStructuredToPdfBytes, type StructuredPdfBlock, type StructuredPdfTable } from './pdfExport';

export type ConversionTarget =
  | 'docx'
  | 'hwpx'
  | 'xlsx'
  | 'csv'
  | 'pptx'
  | 'pdf'
  | 'markdown'
  | 'html'
  | 'json'
  | 'text';

export interface ConversionTargetMeta {
  target: ConversionTarget;
  label: string;
  extension: string;
  mimeType: string;
  description: string;
}

const TARGET_CATALOG: Record<ConversionTarget, ConversionTargetMeta> = {
  docx: {
    target: 'docx',
    label: 'Word (.docx)',
    extension: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    description: '표·제목·문단을 유지하는 OOXML Word 문서',
  },
  hwpx: {
    target: 'hwpx',
    label: '한글 (.hwpx)',
    extension: 'hwpx',
    mimeType: 'application/hwp+zip',
    description: 'KS X 6101 표준 OWPML 한글 문서',
  },
  xlsx: {
    target: 'xlsx',
    label: 'Excel (.xlsx)',
    extension: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    description: '다중 시트·수식 포함 스프레드시트',
  },
  csv: {
    target: 'csv',
    label: 'CSV (.csv)',
    extension: 'csv',
    mimeType: 'text/csv',
    description: '쉼표 구분 표 텍스트 파일',
  },
  pptx: {
    target: 'pptx',
    label: 'PowerPoint (.pptx)',
    extension: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    description: '슬라이드 프레젠테이션 파일',
  },
  pdf: {
    target: 'pdf',
    label: 'PDF (.pdf)',
    extension: 'pdf',
    mimeType: 'application/pdf',
    description: '인쇄·공유용 고정 레이아웃 PDF',
  },
  markdown: {
    target: 'markdown',
    label: 'Markdown (.md)',
    extension: 'md',
    mimeType: 'text/markdown',
    description: '제목·목록·표 구조를 보존한 마크다운',
  },
  html: {
    target: 'html',
    label: 'HTML (.html)',
    extension: 'html',
    mimeType: 'text/html',
    description: '브라우저에서 바로 여는 독립 웹 문서',
  },
  json: {
    target: 'json',
    label: 'JSON (.json)',
    extension: 'json',
    mimeType: 'application/json',
    description: '구조화된 시트·셀 데이터 JSON',
  },
  text: {
    target: 'text',
    label: '텍스트 (.txt)',
    extension: 'txt',
    mimeType: 'text/plain',
    description: '서식 없는 순수 UTF-8 텍스트',
  },
};

export function detectConversionTargetByExtension(filename: string): ConversionTarget | null {
  const ext = filename.toLowerCase().split('.').pop() ?? '';
  switch (ext) {
    case 'docx':
      return 'docx';
    case 'hwpx':
      return 'hwpx';
    case 'xlsx':
      return 'xlsx';
    case 'csv':
    case 'tsv':
      return 'csv';
    case 'pptx':
      return 'pptx';
    case 'pdf':
      return 'pdf';
    case 'md':
    case 'markdown':
      return 'markdown';
    case 'html':
    case 'htm':
      return 'html';
    case 'json':
      return 'json';
    case 'txt':
      return 'text';
    default:
      return null;
  }
}

export function richHtmlToMarkdown(html: string): string {
  const dom = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const lines: string[] = [];

  for (const el of Array.from(dom.body.children)) {
    const tag = el.tagName.toLowerCase();
    const txt = (el.textContent ?? '').trim();
    if (tag === 'h1') lines.push(`# ${txt}`);
    else if (tag === 'h2') lines.push(`## ${txt}`);
    else if (tag === 'h3') lines.push(`### ${txt}`);
    else if (tag === 'h4') lines.push(`#### ${txt}`);
    else if (tag === 'blockquote') lines.push(`> ${txt}`);
    else if (tag === 'pre') lines.push(`\`\`\`\n${txt}\n\`\`\``);
    else if (tag === 'hr') lines.push('---');
    else if (tag === 'ul') {
      for (const li of Array.from(el.children)) {
        lines.push(`- ${(li.textContent ?? '').trim()}`);
      }
    } else if (tag === 'ol') {
      Array.from(el.children).forEach((li, i) => {
        lines.push(`${i + 1}. ${(li.textContent ?? '').trim()}`);
      });
    } else if (tag === 'table') {
      const rows = Array.from(el.querySelectorAll('tr')).map((tr) =>
        Array.from(tr.children)
          .filter((c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th')
          .map((c) => (c.textContent ?? '').replace(/\s+/g, ' ').trim()),
      );
      if (rows.length > 0) {
        lines.push(`| ${rows[0].join(' | ')} |`);
        lines.push(`| ${rows[0].map(() => '---').join(' | ')} |`);
        for (let r = 1; r < rows.length; r++) {
          lines.push(`| ${rows[r].join(' | ')} |`);
        }
      }
    } else if (txt) {
      lines.push(txt);
    }
  }
  return lines.join('\n\n');
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function wrapStandaloneHtml(title: string, bodyHtml: string): string {
  return `<!doctype html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${escapeHtml(title)}</title>
  <style>
    body { max-width: 860px; margin: 40px auto; padding: 0 24px; font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; color: #18181b; line-height: 1.7; }
    table { border-collapse: collapse; width: 100%; margin: 16px 0; font-size: 14px; }
    th, td { border: 1px solid #cbd5e1; padding: 6px 10px; text-align: left; }
    th { background: #f1f5f9; font-weight: 600; }
    blockquote { border-left: 3px solid #94a3b8; margin: 12px 0; padding: 4px 12px; color: #475569; }
    pre { background: #f4f4f5; padding: 12px; border-radius: 6px; overflow-x: auto; font-size: 13px; }
    .slide-card { border: 1px solid #cbd5e1; border-radius: 8px; padding: 20px; margin: 18px 0; }
    .slide-notes { margin-top: 12px; padding-top: 8px; border-top: 1px dashed #cbd5e1; color: #475569; font-size: 13px; }
  </style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

function isJsonArrayOfObjects(content: string): boolean {
  try {
    const parsed = JSON.parse(content);
    return (
      Array.isArray(parsed) &&
      parsed.length > 0 &&
      parsed.every((item) => item && typeof item === 'object' && !Array.isArray(item))
    );
  } catch {
    return false;
  }
}

function jsonContentToWorkbook(content: string, sheetName = 'Data'): WorkbookModel {
  let parsed: unknown;
  try {
    parsed = JSON.parse(content);
  } catch (err) {
    throw new Error(`유효한 JSON 배열이 아니어서 표 포맷으로 변환할 수 없습니다: ${(err as Error).message}`);
  }
  if (
    !Array.isArray(parsed) ||
    parsed.length === 0 ||
    !parsed.every((item) => item && typeof item === 'object' && !Array.isArray(item))
  ) {
    throw new Error('JSON을 XLSX/CSV로 변환하려면 객체 배열([{"열1":"값"}]) 형식이어야 합니다.');
  }

  const keys: string[] = [];
  for (const row of parsed as Array<Record<string, unknown>>) {
    for (const k of Object.keys(row)) {
      if (!keys.includes(k)) keys.push(k);
    }
  }

  const cells: WorkbookModel['sheets'][0]['cells'] = {};
  keys.forEach((k, c) => {
    cells[cellKey(0, c)] = { raw: k, style: { bold: true, bg: '#F1F5F9' } };
  });

  (parsed as Array<Record<string, unknown>>).forEach((row, rIdx) => {
    keys.forEach((k, cIdx) => {
      const val = row[k];
      if (val !== undefined && val !== null) {
        cells[cellKey(rIdx + 1, cIdx)] = {
          raw: typeof val === 'object' ? JSON.stringify(val) : String(val),
        };
      }
    });
  });

  return {
    activeSheetIndex: 0,
    sheets: [
      {
        id: 'sheet-1',
        name: sheetName,
        cells,
        rowCount: Math.max(30, parsed.length + 5),
        colCount: Math.max(12, keys.length + 2),
        merges: [],
      },
    ],
  };
}

function getSheetBounds(sheet: SheetData): { maxRow: number; maxCol: number } {
  let maxRow = -1;
  let maxCol = -1;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell.raw && !cell.style?.bg) continue;
    const [r, c] = k.split(':').map(Number);
    if (r > maxRow) maxRow = r;
    if (c > maxCol) maxCol = c;
  }
  return { maxRow, maxCol };
}

function workbookToHtml(wb: WorkbookModel, title: string): string {
  const sections = wb.sheets.map((sheet) => {
    const { maxRow, maxCol } = getSheetBounds(sheet);
    if (maxRow < 0 || maxCol < 0) {
      return `<h2>${escapeHtml(sheet.name)}</h2><p>(빈 시트)</p>`;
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

    const trs: string[] = [];
    for (let r = 0; r <= maxRow; r++) {
      const tds: string[] = [];
      for (let c = 0; c <= maxCol; c++) {
        const k = cellKey(r, c);
        if (covered.has(k)) continue;
        const merge = origins.get(k);
        const spanAttrs = [
          merge && merge.colspan > 1 ? `colspan="${merge.colspan}"` : '',
          merge && merge.rowspan > 1 ? `rowspan="${merge.rowspan}"` : '',
        ]
          .filter(Boolean)
          .join(' ');
        const cell = sheet.cells[k];
        const display = formatCellDisplay(
          evaluateCellValue(sheet, r, c, new Set(), wb),
          cell?.style?.numFmt,
        );
        const styles: string[] = [];
        if (cell?.style?.bold) styles.push('font-weight:700');
        if (cell?.style?.italic) styles.push('font-style:italic');
        if (cell?.style?.color) styles.push(`color:${cell.style.color}`);
        if (cell?.style?.bg) styles.push(`background:${cell.style.bg}`);
        if (cell?.style?.align) styles.push(`text-align:${cell.style.align}`);
        const tag = r === 0 ? 'th' : 'td';
        const styleAttr = styles.length > 0 ? ` style="${styles.join(';')}"` : '';
        tds.push(`<${tag}${spanAttrs ? ` ${spanAttrs}` : ''}${styleAttr}>${escapeHtml(display)}</${tag}>`);
      }
      trs.push(`<tr>${tds.join('')}</tr>`);
    }
    return `<h2>${escapeHtml(sheet.name)}</h2><table><tbody>${trs.join('')}</tbody></table>`;
  });
  return wrapStandaloneHtml(title, sections.join('\n'));
}

function workbookToMarkdown(wb: WorkbookModel): string {
  return wb.sheets
    .map((sheet) => {
      const { maxRow, maxCol } = getSheetBounds(sheet);
      if (maxRow < 0 || maxCol < 0) return `## ${sheet.name}\n\n(빈 시트)`;
      const cols = Array.from({ length: maxCol + 1 }, (_, c) => colIndexToLetter(c));
      const lines = [
        `## ${sheet.name}`,
        '',
        `| Row | ${cols.join(' | ')} |`,
        `| --- | ${cols.map(() => '---').join(' | ')} |`,
      ];
      for (let r = 0; r <= maxRow; r++) {
        const vals = cols.map((_, c) => {
          const cell = sheet.cells[cellKey(r, c)];
          return formatCellDisplay(
            evaluateCellValue(sheet, r, c, new Set(), wb),
            cell?.style?.numFmt,
          ).replace(/\|/g, '\\|');
        });
        lines.push(`| ${r + 1} | ${vals.join(' | ')} |`);
      }
      return lines.join('\n');
    })
    .join('\n\n');
}

function htmlToPdfBlocks(html: string): StructuredPdfBlock[] {
  const dom = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const blocks: StructuredPdfBlock[] = [];
  for (const el of Array.from(dom.body.children)) {
    const tag = el.tagName.toLowerCase();
    if (tag === 'hr') {
      blocks.push({ tag: 'hr', text: '' });
    } else if (tag === 'ul' || tag === 'ol') {
      Array.from(el.children).forEach((li, idx) => {
        const txt = (li.textContent ?? '').trim();
        if (txt) {
          blocks.push({
            tag: tag === 'ul' ? 'li' : 'p',
            text: tag === 'ol' ? `${idx + 1}. ${txt}` : txt,
          });
        }
      });
    } else if (tag === 'table') {
      const trs = Array.from(el.querySelectorAll('tr')).map((tr) =>
        Array.from(tr.children)
          .filter((c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th')
          .map((c) => (c.textContent ?? '').replace(/\s+/g, ' ').trim()),
      );
      if (trs.length > 0) {
        const table: StructuredPdfTable = {
          headers: trs[0],
          rows: trs.slice(1),
        };
        blocks.push({ tag: 'table', text: '', table });
      }
    } else {
      const text = (el.textContent ?? '').trim();
      if (text) blocks.push({ tag, text });
    }
  }
  return blocks;
}

export function getConversionTargets(doc: OpenDocument): ConversionTargetMeta[] {
  const pick = (targets: ConversionTarget[]) => targets.map((t) => TARGET_CATALOG[t]);

  if (doc.payload.kind === 'rich') {
    const base: ConversionTarget[] = ['docx', 'hwpx', 'pdf', 'markdown', 'html', 'text'];
    return pick(base.filter((t) => t !== doc.format));
  }

  if (doc.payload.kind === 'text') {
    const isJsonTable =
      doc.format === 'json' || isJsonArrayOfObjects(doc.payload.data.content);
    const list: ConversionTarget[] = [
      'docx',
      'hwpx',
      'pdf',
      'html',
      ...(doc.format !== 'markdown' ? (['markdown'] as ConversionTarget[]) : []),
      ...(doc.format !== 'text' ? (['text'] as ConversionTarget[]) : []),
      ...(isJsonTable ? (['xlsx', 'csv'] as ConversionTarget[]) : []),
    ];
    return pick(list);
  }

  if (doc.payload.kind === 'spreadsheet') {
    const list: ConversionTarget[] = ['xlsx', 'csv', 'pdf', 'markdown', 'html', 'json', 'docx', 'hwpx'];
    return pick(list.filter((t) => t !== doc.format));
  }

  if (doc.payload.kind === 'presentation') {
    return pick(['pdf', 'markdown', 'html', 'docx', 'hwpx']);
  }

  // PDF
  return pick(['markdown', 'text', 'docx', 'hwpx']);
}

export async function convertDocumentToTarget(
  doc: OpenDocument,
  target: ConversionTarget,
  options?: {
    unicodeFontBytes?: Uint8Array;
    pdfExtractedPages?: Array<{ page: number; text: string }>;
  },
): Promise<{
  bytes: Uint8Array;
  extension: string;
  mimeType: string;
  target: ConversionTarget;
}> {
  const meta = TARGET_CATALOG[target];
  const enc = new TextEncoder();

  // --- RICH DOC (DOCX / HWPX / HWP) ---
  if (doc.payload.kind === 'rich') {
    const data = doc.payload.data;
    const canPreserveOriginal =
      (target === 'hwpx' && data.originalFormat === 'hwpx') ||
      (target === 'docx' && data.originalFormat === 'docx');
    if (target === 'hwpx' && data.originalFormat === 'hwp') {
      const edited = await prepareOriginal(data);
      if (!edited) throw Error('원본 편집을 확인할 수 없어 HWPX 변환을 중단했습니다.');
      const { convertHwpToHwpxViaRhwp } = await import('../platform/rhwpRenderer');
      const converted = await convertHwpToHwpxViaRhwp(edited.bytes);
      if (!converted) throw Error('이 HWP 문서를 HWPX로 내보내지 못했습니다.');
      return { bytes: converted, extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (canPreserveOriginal) {
      const result = await prepareOriginal(data);
      if (result) return { bytes: result.bytes, extension: meta.extension, mimeType: meta.mimeType, target };
      if (data.formMode) throw Error('원본 양식 보존을 확인할 수 없습니다.');
    }
    const hfOpts = {
      headerText: data.headerText,
      footerText: data.footerText,
      originalBytes: canPreserveOriginal ? data.originalBytes : undefined,
    };
    if (target === 'docx') {
      return { bytes: await serializeDocx(data.html, hfOpts), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'hwpx') {
      return { bytes: await serializeHwpx(data.html, hfOpts), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'markdown') {
      return { bytes: enc.encode(richHtmlToMarkdown(data.html)), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'html') {
      const hdr = data.headerText ? `<header style="color:#64748b;font-size:12px;text-align:right">${escapeHtml(data.headerText)}</header>` : '';
      const ftr = data.footerText ? `<footer style="color:#64748b;font-size:12px;text-align:center;margin-top:24px">${escapeHtml(data.footerText)}</footer>` : '';
      return {
        bytes: enc.encode(wrapStandaloneHtml(doc.name, `${hdr}${data.html}${ftr}`)),
        extension: meta.extension,
        mimeType: meta.mimeType,
        target,
      };
    }
    if (target === 'text') {
      const dom = new DOMParser().parseFromString(`<body>${data.html}</body>`, 'text/html');
      const lines = Array.from(dom.body.children)
        .map((el) => (el.textContent ?? '').trim())
        .filter(Boolean);
      return { bytes: enc.encode(lines.join('\n\n')), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'pdf') {
      const blocks = htmlToPdfBlocks(data.html);
      const bytes = await renderStructuredToPdfBytes(
        {
          title: doc.name,
          kind: 'blocks',
          blocks: blocks.length > 0 ? blocks : [{ tag: 'p', text: doc.name }],
          headerText: data.headerText,
          footerText: data.footerText,
        },
        { unicodeFontBytes: options?.unicodeFontBytes },
      );
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
  }

  // --- TEXT / MARKDOWN / JSON / YAML / CODE ---
  if (doc.payload.kind === 'text') {
    const { content, language } = doc.payload.data;
    const isMd = doc.format === 'markdown' || language === 'markdown';
    const isHtml = language === 'html';

    const toHtmlFragment = () => {
      if (isMd) return (marked.parse(content, { async: false }) as string).trim();
      if (isHtml) return content;
      const lines = content.split('\n');
      if (language === 'text') {
        return lines.map((l) => `<p>${escapeHtml(l)}</p>`).join('\n');
      }
      return `<pre><code>${escapeHtml(content)}</code></pre>`;
    };

    if (target === 'docx') {
      return { bytes: await serializeDocx(toHtmlFragment()), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'hwpx') {
      return { bytes: await serializeHwpx(toHtmlFragment()), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'html') {
      return {
        bytes: enc.encode(isHtml ? content : wrapStandaloneHtml(doc.name, toHtmlFragment())),
        extension: meta.extension,
        mimeType: meta.mimeType,
        target,
      };
    }
    if (target === 'markdown' || target === 'text' || target === 'json') {
      return { bytes: serializeTextDocument(doc.payload.data), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'xlsx') {
      const wb = jsonContentToWorkbook(content, doc.name.replace(/\.[^.]+$/, '') || 'Data');
      return { bytes: await serializeXlsx(wb), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'csv') {
      const wb = jsonContentToWorkbook(content, 'Data');
      return { bytes: serializeCsv(wb), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'pdf') {
      const blocks = isMd
        ? htmlToPdfBlocks(toHtmlFragment())
        : content.split('\n').map((l) => ({ tag: 'p', text: l }));
      const bytes = await renderStructuredToPdfBytes(
        { title: doc.name, kind: 'blocks', blocks },
        { unicodeFontBytes: options?.unicodeFontBytes },
      );
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
  }

  // --- SPREADSHEET (XLSX / ODS / CSV) ---
  if (doc.payload.kind === 'spreadsheet') {
    const wb = doc.payload.data;
    if (target === 'xlsx') {
      return { bytes: await serializeXlsx(wb), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'csv') {
      return { bytes: serializeCsv(wb), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'markdown') {
      return { bytes: enc.encode(workbookToMarkdown(wb)), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'html') {
      return { bytes: enc.encode(workbookToHtml(wb, doc.name)), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'json') {
      const out = {
        sheets: wb.sheets.map((sheet) => {
          const { maxRow, maxCol } = getSheetBounds(sheet);
          const rows: Array<Record<string, string>> = [];
          for (let r = 0; r <= maxRow; r++) {
            const rowObj: Record<string, string> = {};
            for (let c = 0; c <= maxCol; c++) {
              const cell = sheet.cells[cellKey(r, c)];
              if (cell?.raw) {
                rowObj[`${colIndexToLetter(c)}${r + 1}`] = evaluateCellValue(sheet, r, c, new Set(), wb);
              }
            }
            if (Object.keys(rowObj).length > 0) rows.push(rowObj);
          }
          return { name: sheet.name, rows };
        }),
      };
      return { bytes: enc.encode(JSON.stringify(out, null, 2)), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'docx' || target === 'hwpx') {
      const html = workbookToHtml(wb, doc.name);
      const bodyMatch = html.match(/<body>([\s\S]*?)<\/body>/);
      const fragment = bodyMatch ? bodyMatch[1] : html;
      const bytes = target === 'hwpx' ? await serializeHwpx(fragment) : await serializeDocx(fragment);
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'pdf') {
      const tables: StructuredPdfTable[] = wb.sheets.map((sheet) => {
        const { maxRow, maxCol } = getSheetBounds(sheet);
        if (maxRow < 0 || maxCol < 0) {
          return { title: sheet.name, headers: ['(빈 시트)'], rows: [] };
        }
        const rows: string[][] = [];
        for (let r = 0; r <= maxRow; r++) {
          const row: string[] = [];
          for (let c = 0; c <= maxCol; c++) {
            const cell = sheet.cells[cellKey(r, c)];
            row.push(
              formatCellDisplay(
                evaluateCellValue(sheet, r, c, new Set(), wb),
                cell?.style?.numFmt,
              ),
            );
          }
          rows.push(row);
        }
        return {
          title: sheet.name,
          headers: rows[0] ?? [],
          rows: rows.slice(1),
        };
      });
      const bytes = await renderStructuredToPdfBytes(
        { title: doc.name, kind: 'table', tables },
        { unicodeFontBytes: options?.unicodeFontBytes },
      );
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
  }

  // --- PRESENTATION (PPTX) ---
  if (doc.payload.kind === 'presentation') {
    const pres = doc.payload.data;
    if (target === 'pptx') {
      return { bytes: await serializePptx(pres), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'markdown') {
      const md = pres.slides
        .map((s, idx) => {
          const els = s.elements
            .map((el) => {
              if (el.type === 'table' && el.tableRows?.length) {
                return [
                  `| ${el.tableRows[0].join(' | ')} |`,
                  `| ${el.tableRows[0].map(() => '---').join(' | ')} |`,
                  ...el.tableRows.slice(1).map((r) => `| ${r.join(' | ')} |`),
                ].join('\n');
              }
              return el.text?.trim() ?? '';
            })
            .filter(Boolean)
            .join('\n\n');
          return `## Slide ${idx + 1}\n\n${els}${s.notes?.trim() ? `\n\n> Notes: ${s.notes.trim()}` : ''}`;
        })
        .join('\n\n---\n\n');
      return { bytes: enc.encode(md), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    const buildPresHtmlFragment = () =>
      pres.slides
        .map((s, idx) => {
          const parts = s.elements
            .map((el) => {
              if (el.type === 'table' && el.tableRows?.length) {
                const trs = el.tableRows
                  .map((r, rIdx) => `<tr>${r.map((c) => `<${rIdx === 0 ? 'th' : 'td'}>${escapeHtml(c)}</${rIdx === 0 ? 'th' : 'td'}>`).join('')}</tr>`)
                  .join('');
                return `<table><tbody>${trs}</tbody></table>`;
              }
              if (el.text?.trim()) {
                return `<p>${escapeHtml(el.text.trim())}</p>`;
              }
              return '';
            })
            .filter(Boolean)
            .join('\n');
          const notes = s.notes?.trim()
            ? `<div class="slide-notes"><strong>발표자 노트:</strong> ${escapeHtml(s.notes.trim())}</div>`
            : '';
          return `<section class="slide-card"><h2>Slide ${idx + 1}</h2>${parts}${notes}</section>`;
        })
        .join('\n');

    if (target === 'html') {
      return {
        bytes: enc.encode(wrapStandaloneHtml(doc.name, buildPresHtmlFragment())),
        extension: meta.extension,
        mimeType: meta.mimeType,
        target,
      };
    }
    if (target === 'docx' || target === 'hwpx') {
      const frag = buildPresHtmlFragment();
      const bytes = target === 'hwpx' ? await serializeHwpx(frag) : await serializeDocx(frag);
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'pdf') {
      const slides = pres.slides.map((s, idx) => {
        const texts: string[] = [];
        let title: string | undefined;
        for (const el of s.elements) {
          if (el.type === 'table' && el.tableRows?.length) {
            for (const row of el.tableRows) texts.push(row.join(' | '));
          } else if (el.text?.trim()) {
            if (!title && (el.bold || (el.fontSize ?? 0) >= 24)) title = el.text.trim();
            else texts.push(el.text.trim());
          }
        }
        return {
          number: idx + 1,
          background: s.background,
          title,
          texts,
          notes: s.notes,
          aspectRatio: pres.aspectRatio,
          elements: s.elements,
        };
      });
      const bytes = await renderStructuredToPdfBytes(
        { title: doc.name, kind: 'slides', slides },
        { unicodeFontBytes: options?.unicodeFontBytes },
      );
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
  }

  // --- PDF ---
  if (doc.payload.kind === 'pdf') {
    if (target === 'pdf') {
      return {
        bytes: await serializePdf(doc.payload.data, { unicodeFontBytes: options?.unicodeFontBytes }),
        extension: meta.extension,
        mimeType: meta.mimeType,
        target,
      };
    }
    const pages = options?.pdfExtractedPages;
    if (!pages) {
      throw new Error('PDF 변환을 위해 본문 텍스트 추출 결과(pdfExtractedPages)가 필요합니다.');
    }
    if (target === 'text') {
      const txt = pages.map((p) => `[Page ${p.page}]\n${p.text}`).join('\n\n');
      return { bytes: enc.encode(txt), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'markdown') {
      const md = pages.map((p) => `## Page ${p.page}\n\n${p.text}`).join('\n\n');
      return { bytes: enc.encode(md), extension: meta.extension, mimeType: meta.mimeType, target };
    }
    if (target === 'docx' || target === 'hwpx') {
      const html = pdfExtractedPagesToHtml(pages);
      const bytes = target === 'hwpx' ? await serializeHwpx(html) : await serializeDocx(html);
      return { bytes, extension: meta.extension, mimeType: meta.mimeType, target };
    }
  }

  throw new Error(`지원하지 않는 변환 대상입니다: ${doc.format} -> ${target}`);
}

/**
 * Heuristically structures extracted PDF page text into headings, lists,
 * tab/space-aligned tables, and merged prose paragraphs for DOCX/HWPX conversion.
 */
export function pdfExtractedPagesToHtml(
  pages: Array<{ page: number; text: string }>,
): string {
  const splitTableCols = (line: string): string[] | null => {
    if (line.includes('\t')) {
      const cols = line.split(/\t+/).map((c) => c.trim()).filter(Boolean);
      return cols.length >= 2 ? cols : null;
    }
    if (/\s{3,}/.test(line.trim())) {
      const cols = line.trim().split(/\s{3,}/).map((c) => c.trim()).filter(Boolean);
      return cols.length >= 2 ? cols : null;
    }
    return null;
  };

  const endsLikeSentence = (text: string): boolean =>
    /(?:[.?!]|(?:니다|세요|해요|한다|된다|있다|없다|이다|졌다|었다|았다)[.?!]?)$/.test(text);

  const looksLikeHeading = (line: string, prevBlank: boolean, nextLine: string | undefined): boolean => {
    const t = line.trim();
    if (t.length < 2 || t.length > 60) return false;
    if (/^[•●▪◦\-*]\s+/.test(t) || /^\d+[.)]\s+/.test(t)) return false;
    if (/^제?\d+[장절조항.]\s+\S/.test(t)) return true;
    if (!prevBlank) return false;
    if (endsLikeSentence(t)) return false;
    if (nextLine === undefined || nextLine.trim() === '' || nextLine.trim().length > t.length) {
      return true;
    }
    return false;
  };

  const parts: string[] = [];
  for (const p of pages) {
    if (pages.length > 1) {
      parts.push(`<h2>Page ${p.page}</h2>`);
    }
    const lines = p.text.replace(/\r\n/g, '\n').split('\n');
    let i = 0;
    let prevBlank = true;

    while (i < lines.length) {
      const raw = lines[i];
      const trimmed = raw.trim();
      if (!trimmed) {
        prevBlank = true;
        i++;
        continue;
      }

      // 1. Consecutive table rows (tab or 3+ spaces aligned with matching column count)
      const firstCols = splitTableCols(raw);
      if (firstCols) {
        const tblRows: string[][] = [firstCols];
        let j = i + 1;
        while (j < lines.length) {
          const nextCols = splitTableCols(lines[j]);
          if (!nextCols || Math.abs(nextCols.length - firstCols.length) > 1) break;
          tblRows.push(nextCols);
          j++;
        }
        if (tblRows.length >= 2) {
          const colCount = Math.max(...tblRows.map((r) => r.length));
          const trs = tblRows
            .map((r, rIdx) => {
              const cells = Array.from({ length: colCount }, (_, cIdx) => r[cIdx] ?? '');
              const cellTag = rIdx === 0 ? 'th' : 'td';
              return `<tr>${cells.map((c) => `<${cellTag}>${escapeHtml(c)}</${cellTag}>`).join('')}</tr>`;
            })
            .join('');
          parts.push(`<table><tbody>${trs}</tbody></table>`);
          prevBlank = false;
          i = j;
          continue;
        }
      }

      // 2. Unordered bullet list
      if (/^[•●▪◦\-*]\s+(.+)/.test(trimmed)) {
        const items: string[] = [];
        while (i < lines.length) {
          const m = lines[i].trim().match(/^[•●▪◦\-*]\s+(.+)/);
          if (!m) break;
          items.push(`<li>${escapeHtml(m[1].trim())}</li>`);
          i++;
        }
        parts.push(`<ul>${items.join('')}</ul>`);
        prevBlank = false;
        continue;
      }

      // 3. Ordered list vs single numbered section heading
      if (/^\d+[.)]\s+(.+)/.test(trimmed)) {
        const nextTrimmed = (lines[i + 1] ?? '').trim();
        const isSingleHeadingCandidate =
          !/^\d+[.)]\s+(.+)/.test(nextTrimmed) &&
          prevBlank &&
          trimmed.length <= 60 &&
          !endsLikeSentence(trimmed) &&
          (nextTrimmed === '' || nextTrimmed.length > trimmed.length);
        if (isSingleHeadingCandidate) {
          parts.push(`<h3>${escapeHtml(trimmed)}</h3>`);
          prevBlank = false;
          i++;
          continue;
        }
        const items: string[] = [];
        while (i < lines.length) {
          const m = lines[i].trim().match(/^\d+[.)]\s+(.+)/);
          if (!m) break;
          items.push(`<li>${escapeHtml(m[1].trim())}</li>`);
          i++;
        }
        parts.push(`<ol>${items.join('')}</ol>`);
        prevBlank = false;
        continue;
      }

      // 4. Short standalone heading
      if (looksLikeHeading(trimmed, prevBlank, lines[i + 1])) {
        parts.push(`<h3>${escapeHtml(trimmed)}</h3>`);
        prevBlank = false;
        i++;
        continue;
      }

      // 5. Merge consecutive prose lines into one paragraph
      const paraLines: string[] = [trimmed];
      let j = i + 1;
      while (j < lines.length) {
        const nt = lines[j].trim();
        if (
          !nt ||
          /^[•●▪◦\-*]\s+/.test(nt) ||
          /^\d+[.)]\s+/.test(nt) ||
          Boolean(splitTableCols(lines[j])) ||
          /^제?\d+[장절조항.]\s+\S/.test(nt)
        ) {
          break;
        }
        paraLines.push(nt);
        j++;
      }
      parts.push(`<p>${escapeHtml(paraLines.join(' '))}</p>`);
      prevBlank = false;
      i = j;
    }
  }

  return parts.join('\n') || '<p></p>';
}
