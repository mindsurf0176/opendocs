import JSZip from 'jszip';
import { marked } from 'marked';
import { PDFDocument } from 'pdf-lib';
import type {
  DocumentFormat,
  OpenDocument,
  PdfAnnotation,
  PresentationModel,
  RichDocumentModel,
  SheetCellStyle,
  SlideData,
  WorkbookModel,
} from '../types/document';
import { getFormatMeta } from '../formats/registry';
import {editPdfOriginal,type PdfOriginalEdit} from '../formats/pdfOriginal';
import type { NativeCommand } from '../formats/nativeRich';
import { applyRange, applyNamedEdit } from '../formats/nativeProjection';
import { recordSlideText, resolveSlideElement } from '../formats/pptxAnchors';
import {
  cellKey,
  colIndexToLetter,
  editSheetCell,
  evaluateCellValue,
  parseCellRef,
  parseRangeRef,
} from '../formats/spreadsheet';
import { serializeDocumentToBytes } from '../formats';
import { richHtmlToMarkdown } from '../formats/convert';

export { richHtmlToMarkdown };

// ============================================================================
// Declarative Patch Operations (Agent-Friendly, Format-Aware)
// ============================================================================

export type AgentPatchOp =
  | NativeCommand
  // Rich docs (DOCX / HWPX / HWP) + Text + PPTX
  | { op: 'replace_text'; find: string; replace: string; all?: boolean; slide?: number }
  // Rich docs (DOCX / HWPX / HWP)
  | { op: 'set_block'; blockIndex: number; html?: string; markdown?: string }
  | { op: 'insert_block'; afterIndex: number; html?: string; markdown?: string }
  | { op: 'delete_block'; blockIndex: number }
  | { op: 'set_table_cell'; tableIndex: number; row: number; col: number; text: string }
  | { op: 'add_table_row'; tableIndex: number; cells: string[] }
  | { op: 'set_header'; text: string }
  | { op: 'set_footer'; text: string }
  // Spreadsheets (XLSX / CSV / XLS)
  | {
      op: 'set_cell';
      sheet?: string | number;
      cell: string;
      value: string;
      expectedValue?: string;
      style?: SheetCellStyle;
    }
  | { op: 'set_range'; sheet?: string | number; start: string; values: string[][] }
  | { op: 'merge_cells'; sheet?: string | number; range: string }
  | { op: 'add_sheet'; name: string }
  // Presentations (PPTX)
  | {
      op: 'set_slide_element';
      slide: number; // 1-based
      elementId?: string;
      elementIndex?: number;
      shapeId?: string;
      range?: { start: number; end: number };
      expectedText?: string;
      text?: string;
      x?: number;
      y?: number;
      w?: number;
      h?: number;
      fontSize?: number;
      color?: string;
    }
  | { op: 'add_slide'; title: string; body?: string; notes?: string; background?: string }
  | { op: 'set_slide_notes'; slide: number; notes: string }
  | { op: 'set_slide_table_cell'; slide: number; elementIndex?: number; shapeId?: string;
      row: number; col: number; text: string; expectedText?: string; range?: { start: number; end: number } }
  | { op: 'delete_slide'; slide: number }
  // PDF
  | PdfOriginalEdit
  | { op: 'pdf_add_text'; page: number; x: number; y: number; text: string; fontSize?: number; color?: string }
  | { op: 'pdf_add_whiteout'; page: number; x: number; y: number; w: number; h: number; text?: string; color?: string }
  | { op: 'pdf_add_highlight'; page: number; x: number; y: number; w: number; h: number; color?: string }
  | { op: 'pdf_add_note'; page: number; x: number; y: number; text: string }
  | { op: 'pdf_rotate_page'; page: number; degrees: number }
  | { op: 'pdf_insert_blank_page'; afterPage: number }
  | { op: 'pdf_delete_page'; page: number }
  // Text / JSON / Code
  | { op: 'set_json_path'; path: string; value: unknown }
  | { op: 'append_text'; text: string }
  | { op: 'set_content'; content: string };

export interface RichBlockSummary {
  index: number;
  id: string;
  tag: string;
  text: string;
  tableIndex?: number;
  rows?: number;
  cols?: number;
}

export interface DocumentInspection {
  name: string;
  format: DocumentFormat;
  editorKind: string;
  fileSize: number;
  summary: Record<string, unknown>;
  outline: unknown[];
  warnings?: string[];
}

export interface SearchHit {
  location: string;
  snippet: string;
}

export interface PatchApplyResult {
  document: OpenDocument;
  appliedCount: number;
  log: string[];
}

export interface ValidationReport {
  valid: boolean;
  format: DocumentFormat;
  errors: string[];
  warnings: string[];
  metrics: Record<string, number | string>;
}

export interface DocumentDiffResult {
  formatA: DocumentFormat;
  formatB: DocumentFormat;
  changed: boolean;
  changes: Array<{ location: string; before: string; after: string }>;
}

// ============================================================================
// Rich HTML helpers
// ============================================================================

function parseRichBody(html: string): Document {
  return new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
}

function renderMarkdownOrHtml(spec: { html?: string; markdown?: string }): string {
  if (spec.html !== undefined) return spec.html;
  if (spec.markdown !== undefined) {
    return (marked.parse(spec.markdown, { async: false }) as string).trim();
  }
  return '<p></p>';
}

export function extractRichBlocks(html: string): RichBlockSummary[] {
  const dom = parseRichBody(html);
  const blocks: RichBlockSummary[] = [];
  let tableIdx = 0;

  Array.from(dom.body.children).forEach((el, idx) => {
    const tag = el.tagName.toLowerCase();
    if (tag === 'table') {
      const trs = Array.from(el.querySelectorAll('tr'));
      const cols = Math.max(
        0,
        ...trs.map(
          (tr) =>
            Array.from(tr.children).filter(
              (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th',
            ).length,
        ),
      );
      blocks.push({
        index: idx,
        id: `tbl:${tableIdx}`,
        tag: 'table',
        text: (el.textContent ?? '').replace(/\s+/g, ' ').trim().slice(0, 120),
        tableIndex: tableIdx,
        rows: trs.length,
        cols,
      });
      tableIdx++;
    } else {
      blocks.push({
        index: idx,
        id: `b:${idx}`,
        tag,
        text: (el.textContent ?? '').replace(/\s+/g, ' ').trim(),
      });
    }
  });
  return blocks;
}

function resolveSheetIndex(wb: WorkbookModel, selector?: string | number): number {
  if (selector === undefined) return wb.activeSheetIndex;
  if (typeof selector === 'number') {
    if (!Number.isInteger(selector) || selector < 0 || selector >= wb.sheets.length) {
      throw new Error(`시트 인덱스 범위 초과: ${selector}`);
    }
    return selector;
  }
  const idx = wb.sheets.findIndex((s) => s.name === selector);
  if (idx === -1) throw new Error(`시트를 찾을 수 없습니다: ${selector}`);
  return idx;
}

// ============================================================================
// 1. INSPECT (Compact addressable structure — token-efficient for agents)
// ============================================================================

export function inspectDocument(doc: OpenDocument): DocumentInspection {
  const meta = getFormatMeta(doc.format);

  if (doc.payload.kind === 'text') {
    const content = doc.payload.data.content;
    const lines = content.split('\n');
    const headings = lines
      .map((line, i) => ({ line: i + 1, text: line }))
      .filter((x) => /^#{1,4}\s+/.test(x.text));
    return {
      name: doc.name,
      format: doc.format,
      editorKind: meta.editorKind,
      fileSize: doc.fileSize,
      summary: {
        language: doc.payload.data.language,
        lineCount: lines.length,
        charCount: content.length,
      },
      outline: headings.length > 0 ? headings : lines.slice(0, 12).map((t, i) => ({ line: i + 1, text: t.slice(0, 100) })),
    };
  }

  if (doc.payload.kind === 'rich') {
    const blocks = extractRichBlocks(doc.payload.data.html);
    const {native,html} = doc.payload.data;
    const connected = native && !native.unsupported && native.projection === html;
    return {
      name: doc.name,
      format: doc.format,
      editorKind: meta.editorKind,
      fileSize: doc.fileSize,
      summary: {
        blockCount: blocks.length,
        tableCount: blocks.filter((b) => b.tag === 'table').length,
        headerText: doc.payload.data.headerText ?? null,
        footerText: doc.payload.data.footerText ?? null,
        layoutLocked:doc.payload.data.layoutLocked,
        sourcePreservingReady: Boolean(connected),
        revision: connected ? native.revision : undefined,
        anchors: connected ? native.paragraphs.map(p => ({
          target:p.id, preview:p.text.slice(0,80), length:p.text.length, cell:p.cell, locked:p.locked,
        })) : undefined,
        preservedFeatures: doc.payload.data.preservedFeatures ?? [],
      },
      outline: blocks,
      warnings: doc.payload.data.warnings,
    };
  }

  if (doc.payload.kind === 'spreadsheet') {
    const wb = doc.payload.data;
    const sheetSummaries = wb.sheets.map((s, idx) => {
      const keys = Object.keys(s.cells);
      let maxRow = 0;
      let maxCol = 0;
      for (const k of keys) {
        const [r, c] = k.split(':').map(Number);
        if (r > maxRow) maxRow = r;
        if (c > maxCol) maxCol = c;
      }
      const headers = Array.from({ length: Math.min(maxCol + 1, 20) }, (_, c) => ({
        col: colIndexToLetter(c),
        value: evaluateCellValue(s, 0, c, new Set(), wb),
      })).filter((h) => h.value !== '');
      return {
        index: idx,
        name: s.name,
        nonEmptyCells: keys.length,
        usedRange: keys.length > 0 ? `A1:${colIndexToLetter(maxCol)}${maxRow + 1}` : 'empty',
        mergeCount: (s.merges ?? []).length,
        headers,
      };
    });
    return {
      name: doc.name,
      format: doc.format,
      editorKind: meta.editorKind,
      fileSize: doc.fileSize,
      summary: {
        sheetCount: wb.sheets.length,
        activeSheetIndex: wb.activeSheetIndex,
        layoutLocked:wb.layoutLocked,
        sourcePreservingReady: Boolean(wb.originalBytes),
        preservedFeatures: wb.preservedFeatures ?? [],
      },
      outline: sheetSummaries,
    };
  }

  if (doc.payload.kind === 'presentation') {
    const pres = doc.payload.data;
    return {
      name: doc.name,
      format: doc.format,
      editorKind: meta.editorKind,
      fileSize: doc.fileSize,
      summary: {
        aspectRatio: pres.aspectRatio,
        slideCount: pres.slides.length,
        layoutLocked:pres.layoutLocked,
        sourcePreservingReady: Boolean(pres.originalBytes),
        preservedFeatures: pres.preservedFeatures ?? [],
      },
      outline: pres.slides.map((s, idx) => ({
        slide: idx + 1,
        sourcePath: s.sourcePath,
        background: s.background,
        notes: s.notes,
        elements: s.elements.map((el, eIdx) => ({
          index: eIdx,
          id: el.id,
          shapeId: el.shapeId,
          type: el.type,
          text: el.text?.slice(0, 120),
          rows: el.tableRows?.length,
          bounds: { x: Math.round(el.x), y: Math.round(el.y), w: Math.round(el.w), h: Math.round(el.h) },
        })),
      })),
    };
  }

  // PDF
  const pdf = doc.payload.data;
  return {
    name: doc.name,
    format: doc.format,
    editorKind: meta.editorKind,
    fileSize: doc.fileSize,
    summary: {
      pageCount: pdf.pages.length,
      revision:pdf.original?.revision,layoutLocked:pdf.layoutLocked,
      editable:pdf.original?.items.map(i=>({...i,value:pdf.replacements?.[i.target]??i.value})),
      annotationCount: pdf.annotations.length,
    },
    outline: pdf.pages.map((p, idx) => ({
      page: idx + 1,
      id: p.id,
      rotation: p.rotation,
      blank: p.sourceIndex === -1,
      annotations: pdf.annotations.filter((a) => a.pageId === p.id).length,
    })),
  };
}

// ============================================================================
// 2. READ (Token-efficient targeted slice reader)
// ============================================================================

export function readDocumentSlice(
  doc: OpenDocument,
  options?: {
    format?: 'markdown' | 'json' | 'text';
    sheet?: string | number;
    slide?: number; // 1-based
    blockIndex?: number;
  },
): string {
  const outFmt = options?.format ?? 'markdown';

  if (doc.payload.kind === 'text') {
    if (outFmt === 'json') return JSON.stringify(doc.payload.data, null, 2);
    return doc.payload.data.content;
  }

  if (doc.payload.kind === 'rich') {
    const blocks = extractRichBlocks(doc.payload.data.html);
    if (options?.blockIndex !== undefined) {
      const target = blocks[options.blockIndex];
      if (!target) throw new Error(`블록 인덱스 범위 초과: ${options.blockIndex}`);
      return outFmt === 'json' ? JSON.stringify(target, null, 2) : target.text;
    }
    if (outFmt === 'json') {
      return JSON.stringify(
        {
          headerText: doc.payload.data.headerText ?? null,
          footerText: doc.payload.data.footerText ?? null,
          blocks,
        },
        null,
        2,
      );
    }
    const md = richHtmlToMarkdown(doc.payload.data.html);
    const parts: string[] = [];
    if (doc.payload.data.headerText) parts.push(`<!-- header: ${doc.payload.data.headerText} -->`);
    parts.push(md);
    if (doc.payload.data.footerText) parts.push(`<!-- footer: ${doc.payload.data.footerText} -->`);
    return parts.join('\n\n');
  }

  if (doc.payload.kind === 'spreadsheet') {
    const wb = doc.payload.data;
    const sIdx = resolveSheetIndex(wb, options?.sheet);
    const sheet = wb.sheets[sIdx];
    let maxRow = -1;
    let maxCol = -1;
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell.raw) continue;
      const [r, c] = k.split(':').map(Number);
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
    if (outFmt === 'json') {
      const rows: Array<Record<string, { raw: string; value: string }>> = [];
      for (let r = 0; r <= maxRow; r++) {
        const rowObj: Record<string, { raw: string; value: string }> = {};
        for (let c = 0; c <= maxCol; c++) {
          const cell = sheet.cells[cellKey(r, c)];
          if (cell?.raw) {
            rowObj[`${colIndexToLetter(c)}${r + 1}`] = {
              raw: cell.raw,
              value: evaluateCellValue(sheet, r, c, new Set(), wb),
            };
          }
        }
        if (Object.keys(rowObj).length > 0) rows.push(rowObj);
      }
      return JSON.stringify({ sheet: sheet.name, merges: sheet.merges ?? [], rows }, null, 2);
    }
    if (maxRow < 0 || maxCol < 0) return `# ${sheet.name}\n\n(빈 시트)`;
    const cols = Array.from({ length: maxCol + 1 }, (_, c) => colIndexToLetter(c));
    const lines = [`## ${sheet.name}`, '', `| Row | ${cols.join(' | ')} |`, `| --- | ${cols.map(() => '---').join(' | ')} |`];
    for (let r = 0; r <= maxRow; r++) {
      const vals = cols.map((_, c) =>
        evaluateCellValue(sheet, r, c, new Set(), wb).replace(/\|/g, '\\|'),
      );
      lines.push(`| ${r + 1} | ${vals.join(' | ')} |`);
    }
    return lines.join('\n');
  }

  if (doc.payload.kind === 'presentation') {
    const pres = doc.payload.data;
    const slides =
      options?.slide !== undefined
        ? pres.slides.slice(options.slide - 1, options.slide)
        : pres.slides;
    if (outFmt === 'json') return JSON.stringify(slides, null, 2);
    return slides
      .map((s, idx) => {
        const num = options?.slide ?? idx + 1;
        const body = s.elements
          .map((el, eIdx) => {
            if (el.type === 'text') return `[#${eIdx} ${el.id}] ${el.text ?? ''}`;
            if (el.type === 'shape' && el.text?.trim()) {
              return `[#${eIdx} shape] ${el.text.trim()}`;
            }
            if (el.type === 'table' && el.tableRows) {
              return `[#${eIdx} table]\n` + el.tableRows.map((r) => `| ${r.join(' | ')} |`).join('\n');
            }
            return `[#${eIdx} ${el.type}]`;
          })
          .join('\n');
        return `## Slide ${num}\n${body}${s.notes ? `\n> Notes: ${s.notes}` : ''}`;
      })
      .join('\n\n');
  }

  // PDF summary
  return JSON.stringify(inspectDocument(doc), null, 2);
}

// ============================================================================
// 3. SEARCH (Returns exact addressable coordinates)
// ============================================================================

export function searchDocument(doc: OpenDocument, query: string): SearchHit[] {
  const q = query.trim().toLowerCase();
  if (!q) return [];
  const hits: SearchHit[] = [];

  if (doc.payload.kind === 'text') {
    doc.payload.data.content.split('\n').forEach((line, idx) => {
      if (line.toLowerCase().includes(q)) {
        hits.push({ location: `line:${idx + 1}`, snippet: line.trim().slice(0, 140) });
      }
    });
  } else if (doc.payload.kind === 'rich') {
    const blocks = extractRichBlocks(doc.payload.data.html);
    for (const b of blocks) {
      if (b.text.toLowerCase().includes(q)) {
        hits.push({ location: b.id, snippet: b.text.slice(0, 140) });
      }
    }
  } else if (doc.payload.kind === 'spreadsheet') {
    const wb = doc.payload.data;
    wb.sheets.forEach((s) => {
      for (const [k, cell] of Object.entries(s.cells)) {
        const [r, c] = k.split(':').map(Number);
        const val = evaluateCellValue(s, r, c, new Set(), wb);
        if (cell.raw.toLowerCase().includes(q) || val.toLowerCase().includes(q)) {
          hits.push({
            location: `${s.name}!${colIndexToLetter(c)}${r + 1}`,
            snippet: cell.raw.startsWith('=') ? `${cell.raw} => ${val}` : val,
          });
        }
      }
    });
  } else if (doc.payload.kind === 'presentation') {
    doc.payload.data.slides.forEach((s, idx) => {
      s.elements.forEach((el, eIdx) => {
        if ((el.text ?? '').toLowerCase().includes(q)) {
          hits.push({
            location: `slide:${idx + 1}#${eIdx}(${el.id})`,
            snippet: (el.text ?? '').slice(0, 140),
          });
        }
        el.tableRows?.forEach((row, rIdx) => {
          row.forEach((cell, cIdx) => {
            if (cell.toLowerCase().includes(q)) {
              hits.push({
                location: `slide:${idx + 1}#${eIdx}[r${rIdx},c${cIdx}]`,
                snippet: cell.slice(0, 140),
              });
            }
          });
        });
      });
      if (s.notes.toLowerCase().includes(q)) {
        hits.push({ location: `slide:${idx + 1}:notes`, snippet: s.notes.slice(0, 140) });
      }
    });
  } else if (doc.payload.kind === 'pdf') {
    const pdfData = doc.payload.data;
    pdfData.annotations.forEach((a) => {
      if ((a.text ?? '').toLowerCase().includes(q)) {
        const pIdx = pdfData.pages.findIndex((p) => p.id === a.pageId);
        hits.push({
          location: `page:${pIdx + 1}:annot:${a.id}`,
          snippet: (a.text ?? '').slice(0, 140),
        });
      }
    });
  }

  return hits;
}

// ============================================================================
// 4. APPLY DECLARATIVE PATCH OPS (Atomic, format-specific, source-preserving)
// ============================================================================

function setJsonAtPath(root: unknown, path: string, value: unknown): unknown {
  const clone = structuredClone(root) as Record<string, unknown>;
  const tokens = path
    .replace(/\[(\d+)\]/g, '.$1')
    .split('.')
    .filter(Boolean);
  if (tokens.length === 0) return value;

  let cur: Record<string, unknown> = clone;
  for (let i = 0; i < tokens.length - 1; i++) {
    const key = tokens[i];
    if (cur[key] === undefined || cur[key] === null || typeof cur[key] !== 'object') {
      cur[key] = /^\d+$/.test(tokens[i + 1]) ? [] : {};
    }
    cur = cur[key] as Record<string, unknown>;
  }
  cur[tokens[tokens.length - 1]] = value;
  return clone;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function changesStructure(op: AgentPatchOp) {
  switch (op.op) {
    case 'set_cell': return !!op.style;
    case 'set_slide_element':
      return [op.x,op.y,op.w,op.h,op.fontSize,op.color].some(value=>value!==undefined);
    case 'set_block': case 'insert_block': case 'delete_block': case 'add_table_row':
    case 'set_header': case 'set_footer':
    case 'merge_cells': case 'add_sheet': case 'add_slide': case 'delete_slide':
    case 'pdf_rotate_page': case 'pdf_insert_blank_page': case 'pdf_delete_page':
      return true;
    default: return false;
  }
}

export function applyPatchOps(doc: OpenDocument, ops: AgentPatchOp[], options?:{planRebuild?:boolean}): PatchApplyResult {
  if (!options?.planRebuild && doc.payload.kind!=='text' && doc.payload.data.layoutLocked && ops.some(changesStructure)) {
    throw Error('원본 고정 중에는 구조나 배치를 바꿀 수 없습니다. 고정을 해제한 뒤 다시 시도하세요.');
  }
  let nextDoc: OpenDocument = {
    ...doc,
    dirty: true,
    updatedAt: Date.now(),
  };
  const log: string[] = [];
  // Each batch refers to one inspected snapshot. Positions and expected text are
  // always checked against the results of earlier operations in the same batch.
  const batchRevision = doc.payload.kind === 'rich' ? doc.payload.data.native?.revision : undefined;

  for (const op of ops) {
    // --- TEXT / CODE / MARKDOWN / JSON ---
    if (nextDoc.payload.kind === 'text') {
      const data = { ...nextDoc.payload.data };
      if (op.op === 'replace_text') {
        const regex = new RegExp(escapeRegExp(op.find), op.all === false ? '' : 'g');
        const before = data.content;
        data.content = data.content.replace(regex, op.replace);
        log.push(`replace_text: ${before === data.content ? 'no match' : 'updated'}`);
      } else if (op.op === 'append_text') {
        data.content = data.content + op.text;
        log.push(`append_text: +${op.text.length} chars`);
      } else if (op.op === 'set_content') {
        data.content = op.content;
        log.push(`set_content: ${op.content.length} chars`);
      } else if (op.op === 'set_json_path') {
        const parsed = JSON.parse(data.content);
        const updated = setJsonAtPath(parsed, op.path, op.value);
        data.content = JSON.stringify(updated, null, 2);
        log.push(`set_json_path: ${op.path}`);
      } else {
        throw new Error(`텍스트 문서에서 지원하지 않는 연산입니다: ${op.op}`);
      }
      nextDoc = { ...nextDoc, payload: { kind: 'text', data } };
      continue;
    }

    // --- RICH DOC (DOCX / HWPX / HWP) ---
    if (nextDoc.payload.kind === 'rich') {
      let data: RichDocumentModel = { ...nextDoc.payload.data };
      if (data.formMode && !['set_table_cell','replace_range','format_range'].includes(op.op)) {
        throw Error('양식 작성 중에는 표의 입력 칸만 변경할 수 있습니다.');
      }
      const named = op.op === 'set_table_cell' || op.op === 'replace_text' ? applyNamedEdit(data,op) : null;
      if (op.op === 'replace_range' || op.op === 'format_range') {
        const revision = batchRevision && op.revision === batchRevision && data.native
          ? data.native.revision : op.revision;
        data = applyRange(data, { ...op, revision });
        log.push(op.op+' '+op.target+' ['+op.start+','+op.end+')');
      } else if (named) {
        log.push(op.op+' '+(named === data ? 'no match':'updated'));
        data = named;
      } else if (data.formMode) {
        throw Error('양식 작성 중에는 표 구조를 변경할 수 없습니다.');
      } else if (data.layoutLocked && !options?.planRebuild) {
        throw Error('원본 문단 주소를 확인할 수 없어 변경하지 않았습니다.');
      } else if (op.op === 'set_header') {
        data.headerText = op.text;
        log.push(`set_header: "${op.text}"`);
      } else if (op.op === 'set_footer') {
        data.footerText = op.text;
        log.push(`set_footer: "${op.text}"`);
      } else if (op.op === 'replace_text') {
        const dom = parseRichBody(data.html);
        let replaced = 0;
        const walkText = (node: Node) => {
          if (node.nodeType === Node.TEXT_NODE && node.textContent) {
            if (node.textContent.includes(op.find)) {
              if (op.all === false && replaced > 0) return;
              const regex = new RegExp(escapeRegExp(op.find), op.all === false ? '' : 'g');
              node.textContent = node.textContent.replace(regex, op.replace);
              replaced++;
            }
            return;
          }
          for (let i = 0; i < node.childNodes.length; i++) walkText(node.childNodes[i]);
        };
        walkText(dom.body);
        data.html = dom.body.innerHTML;
        log.push(`replace_text: ${replaced} text node(s) updated`);
      } else if (op.op === 'set_block') {
        const dom = parseRichBody(data.html);
        const target = dom.body.children[op.blockIndex];
        if (!target) throw new Error(`블록 인덱스 범위 초과: ${op.blockIndex}`);
        const frag = parseRichBody(renderMarkdownOrHtml(op)).body;
        const replacement = frag.firstElementChild;
        if (replacement) target.replaceWith(replacement);
        data.html = dom.body.innerHTML;
        log.push(`set_block[${op.blockIndex}]`);
      } else if (op.op === 'insert_block') {
        const dom = parseRichBody(data.html);
        const frag = parseRichBody(renderMarkdownOrHtml(op)).body;
        const nodes = Array.from(frag.children);
        const anchor = op.afterIndex >= 0 ? dom.body.children[op.afterIndex] : null;
        if (anchor) {
          let cur: Element = anchor;
          for (const n of nodes) {
            cur.insertAdjacentElement('afterend', n);
            cur = n;
          }
        } else {
          for (const n of nodes) dom.body.prepend(n);
        }
        data.html = dom.body.innerHTML;
        log.push(`insert_block after ${op.afterIndex}`);
      } else if (op.op === 'delete_block') {
        const dom = parseRichBody(data.html);
        const target = dom.body.children[op.blockIndex];
        if (!target) throw new Error(`블록 인덱스 범위 초과: ${op.blockIndex}`);
        target.remove();
        data.html = dom.body.innerHTML;
        log.push(`delete_block[${op.blockIndex}]`);
      } else if (op.op === 'set_table_cell') {
        const dom = parseRichBody(data.html);
        const tables = Array.from(dom.body.querySelectorAll('table'));
        const tbl = tables[op.tableIndex];
        if (!tbl) throw new Error(`표 인덱스 범위 초과: ${op.tableIndex}`);
        const tr = tbl.rows[op.row];
        if (!tr) throw new Error(`행 인덱스 범위 초과: ${op.row}`);
        const cells = Array.from(tr.children).filter(
          (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th',
        );
        const cell = cells[op.col];
        if (!cell) throw new Error(`열 인덱스 범위 초과: ${op.col}`);
        cell.textContent = op.text;
        data.html = dom.body.innerHTML;
        log.push(`set_table_cell tbl:${op.tableIndex}[${op.row},${op.col}]`);
      } else if (op.op === 'add_table_row') {
        const dom = parseRichBody(data.html);
        const tables = Array.from(dom.body.querySelectorAll('table'));
        const tbl = tables[op.tableIndex];
        if (!tbl) throw new Error(`표 인덱스 범위 초과: ${op.tableIndex}`);
        const tbody = tbl.querySelector('tbody') ?? tbl;
        const tr = dom.createElement('tr');
        for (const val of op.cells) {
          const td = dom.createElement('td');
          td.textContent = val;
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
        data.html = dom.body.innerHTML;
        log.push(`add_table_row tbl:${op.tableIndex} (${op.cells.length} cols)`);
      } else {
        throw new Error(`리치 문서에서 지원하지 않는 연산입니다: ${op.op}`);
      }
      if (data.native && data.native.projection !== data.html && !data.native.unsupported) {
        data.native = { ...data.native, unsupported: '원본에 적용할 수 없는 문서 구조 변경입니다.' };
      }
      nextDoc = { ...nextDoc, payload: { kind: 'rich', data } };
      continue;
    }

    // --- SPREADSHEET (XLSX / CSV / XLS) ---
    if (nextDoc.payload.kind === 'spreadsheet') {
      const wb: WorkbookModel = {
        ...nextDoc.payload.data,
        sheets: nextDoc.payload.data.sheets.map((s) => ({
          ...s,
          cells: { ...s.cells },
          merges: [...(s.merges ?? [])],
        })),
      };

      if (op.op === 'set_cell') {
        const sIdx = resolveSheetIndex(wb, op.sheet);
        const ref = parseCellRef(op.cell);
        if (!ref) throw new Error(`잘못된 셀 좌표: ${op.cell}`);
        const sheet = wb.sheets[sIdx];
        editSheetCell(sheet, ref.row, ref.col, op.value, op.expectedValue, op.style);
        log.push(`set_cell ${sheet.name}!${op.cell} = ${op.value}`);
      } else if (op.op === 'set_range') {
        const sIdx = resolveSheetIndex(wb, op.sheet);
        const start = parseCellRef(op.start);
        if (!start) throw new Error(`잘못된 시작 셀 좌표: ${op.start}`);
        const sheet = wb.sheets[sIdx];
        op.values.forEach((rowVals, rOff) => {
          rowVals.forEach((val, cOff) => {
            const r = start.row + rOff;
            const c = start.col + cOff;
            editSheetCell(sheet, r, c, val);
          });
        });
        log.push(`set_range ${sheet.name}!${op.start} (${op.values.length} rows)`);
      } else if (op.op === 'merge_cells') {
        const sIdx = resolveSheetIndex(wb, op.sheet);
        const parsed = parseRangeRef(op.range);
        if (!parsed) throw new Error(`잘못된 병합 범위: ${op.range}`);
        wb.sheets[sIdx].merges = [...(wb.sheets[sIdx].merges ?? []), parsed];
        log.push(`merge_cells ${wb.sheets[sIdx].name}!${op.range}`);
      } else if (op.op === 'add_sheet') {
        wb.sheets.push({
          id: `sheet-${Date.now().toString(36)}`,
          name: op.name,
          cells: {},
          rowCount: 30,
          colCount: 12,
          merges: [],
        });
        log.push(`add_sheet "${op.name}"`);
      } else {
        throw new Error(`스프레드시트에서 지원하지 않는 연산입니다: ${op.op}`);
      }
      nextDoc = { ...nextDoc, payload: { kind: 'spreadsheet', data: wb } };
      continue;
    }

    // --- PRESENTATION (PPTX) ---
    if (nextDoc.payload.kind === 'presentation') {
      const pres: PresentationModel = {
        ...nextDoc.payload.data,
        inPlaceLayoutPatched: false,
        slides: nextDoc.payload.data.slides.map((s) => ({
          ...s,
          elements: s.elements.map((el) => ({
            ...el,
            tableRows: el.tableRows?.map((r) => [...r]),
          })),
        })),
      };

      if (op.op === 'replace_text') {
        if (!op.find) throw new Error('찾을 텍스트가 비어 있습니다.');
        if (op.slide !== undefined && !pres.slides[op.slide - 1]) throw new Error('슬라이드 번호가 올바르지 않습니다.');
        const regex = new RegExp(escapeRegExp(op.find), op.all === false ? '' : 'g');
        let count = 0;
        const replace = (text: string) => {
          if (op.all === false && count) return text;
          return text.replace(regex, () => { count++; return op.replace; });
        };
        pres.slides.forEach((s, idx) => {
          if (op.slide !== undefined && idx + 1 !== op.slide) return;
          s.elements.forEach((el) => {
            if (el.text) el.text = replace(el.text);
            if (el.tableRows) el.tableRows = el.tableRows.map((row) => row.map(replace));
          });
          s.notes = replace(s.notes);
        });
        log.push(`replace_text: ${count} hit(s)`);
      } else if (op.op === 'set_slide_element') {
        const slide = pres.slides[op.slide - 1];
        if (!slide) throw new Error(`슬라이드 번호 범위 초과: ${op.slide}`);
        const el = resolveSlideElement(slide, op);
        if (op.text !== undefined) el.text = recordSlideText(pres, slide, el, { ...op, text: op.text });
        else if (op.range || op.expectedText !== undefined) throw new Error('바꿀 텍스트가 필요합니다.');
        if (op.x !== undefined) el.x = op.x;
        if (op.y !== undefined) el.y = op.y;
        if (op.w !== undefined) el.w = op.w;
        if (op.h !== undefined) el.h = op.h;
        if (op.fontSize !== undefined) el.fontSize = op.fontSize;
        if (op.color !== undefined) el.color = op.color;
        log.push(`set_slide_element slide:${op.slide} (${el.id})`);
      } else if (op.op === 'add_slide') {
        const newSlide: SlideData = {
          id: `slide-${Date.now().toString(36)}`,
          background: op.background ?? '#FFFFFF',
          notes: op.notes ?? '',
          elements: [
            {
              id: `el-${Date.now().toString(36)}-t`,
              type: 'text',
              x: 8,
              y: 12,
              w: 84,
              h: 16,
              text: op.title,
              fontSize: 30,
              bold: true,
              align: 'left',
              color: '#0F172A',
            },
            ...(op.body
              ? [
                  {
                    id: `el-${Date.now().toString(36)}-b`,
                    type: 'text' as const,
                    x: 8,
                    y: 34,
                    w: 84,
                    h: 48,
                    text: op.body,
                    fontSize: 18,
                    align: 'left' as const,
                    color: '#334155',
                  },
                ]
              : []),
          ],
        };
        pres.slides.push(newSlide);
        log.push(`add_slide #${pres.slides.length} "${op.title}"`);
      } else if (op.op === 'set_slide_notes') {
        const slide = pres.slides[op.slide - 1];
        if (!slide) throw new Error(`슬라이드 번호 범위 초과: ${op.slide}`);
        slide.notes = op.notes;
        log.push(`set_slide_notes slide:${op.slide}`);
      } else if (op.op === 'set_slide_table_cell') {
        const slide = pres.slides[op.slide - 1];
        if (!slide) throw new Error(`슬라이드 번호 범위 초과: ${op.slide}`);
        const el = resolveSlideElement(slide, op);
        if (el.tableRows?.[op.row]?.[op.col] === undefined) {
          throw new Error(`슬라이드 표 셀을 찾을 수 없습니다.`);
        }
        el.tableRows[op.row][op.col] = recordSlideText(pres, slide, el, op);
        log.push(`set_slide_table_cell slide:${op.slide}#${el.id}[${op.row},${op.col}]`);
      } else if (op.op === 'delete_slide') {
        if (pres.slides.length <= 1) throw new Error('마지막 슬라이드는 삭제할 수 없습니다.');
        if (op.slide < 1 || op.slide > pres.slides.length) {
          throw new Error(`슬라이드 번호 범위 초과: ${op.slide}`);
        }
        pres.slides.splice(op.slide - 1, 1);
        pres.activeSlideIndex = Math.min(pres.activeSlideIndex, pres.slides.length - 1);
        log.push(`delete_slide #${op.slide}`);
      } else {
        throw new Error(`프레젠테이션에서 지원하지 않는 연산입니다: ${op.op}`);
      }
      nextDoc = { ...nextDoc, payload: { kind: 'presentation', data: pres } };
      continue;
    }

    // --- PDF ---
    if (nextDoc.payload.kind === 'pdf') {
      const pdf = {
        ...nextDoc.payload.data,
        pages: nextDoc.payload.data.pages.map((p) => ({ ...p })),
        annotations: [...nextDoc.payload.data.annotations],
      };

      const getPage = (pageNum: number) => {
        const p = pdf.pages[pageNum - 1];
        if (!p) throw new Error(`PDF 페이지 번호 범위 초과: ${pageNum}`);
        return p;
      };

      if (op.op === 'pdf_edit_original') {
        Object.assign(pdf,editPdfOriginal(pdf,op));
        log.push('pdf_edit_original '+op.target);
      } else if (op.op === 'pdf_add_text') {
        const page = getPage(op.page);
        const annot: PdfAnnotation = {
          id: `annot-${Date.now().toString(36)}-${pdf.annotations.length}`,
          pageId: page.id,
          type: 'text',
          x: op.x,
          y: op.y,
          text: op.text,
          fontSize: op.fontSize ?? 14,
          color: op.color ?? '#DC2626',
        };
        pdf.annotations.push(annot);
        log.push(`pdf_add_text page:${op.page}`);
      } else if (op.op === 'pdf_add_whiteout') {
        const page = getPage(op.page);
        pdf.annotations.push({
          id: `annot-${Date.now().toString(36)}-${pdf.annotations.length}`,
          pageId: page.id,
          type: 'whiteout',
          x: op.x,
          y: op.y,
          w: op.w,
          h: op.h,
          text: op.text ?? '',
          fontSize: 12,
          color: op.color ?? '#18181B',
        });
        log.push(`pdf_add_whiteout page:${op.page}`);
      } else if (op.op === 'pdf_add_highlight') {
        const page = getPage(op.page);
        pdf.annotations.push({
          id: `annot-${Date.now().toString(36)}-${pdf.annotations.length}`,
          pageId: page.id,
          type: 'highlight',
          x: op.x,
          y: op.y,
          w: op.w,
          h: op.h,
          color: op.color ?? '#FACC15',
        });
        log.push(`pdf_add_highlight page:${op.page}`);
      } else if (op.op === 'pdf_add_note') {
        const page = getPage(op.page);
        pdf.annotations.push({
          id: `annot-${Date.now().toString(36)}-${pdf.annotations.length}`,
          pageId: page.id,
          type: 'note',
          x: op.x,
          y: op.y,
          text: op.text,
          fontSize: 12,
          color: '#713F12',
        });
        log.push(`pdf_add_note page:${op.page}`);
      } else if (op.op === 'pdf_rotate_page') {
        const page = getPage(op.page);
        page.rotation = (page.rotation + op.degrees) % 360;
        log.push(`pdf_rotate_page page:${op.page} -> ${page.rotation}°`);
      } else if (op.op === 'pdf_insert_blank_page') {
        const insertIdx = Math.max(0, Math.min(pdf.pages.length, op.afterPage));
        pdf.pages.splice(insertIdx, 0, {
          id: `pdf-blank-${Date.now().toString(36)}`,
          sourceIndex: -1,
          rotation: 0,
        });
        log.push(`pdf_insert_blank_page after ${op.afterPage}`);
      } else if (op.op === 'pdf_delete_page') {
        if (pdf.pages.length <= 1) throw new Error('마지막 PDF 페이지는 삭제할 수 없습니다.');
        const removed = getPage(op.page);
        pdf.pages.splice(op.page - 1, 1);
        pdf.annotations = pdf.annotations.filter((a) => a.pageId !== removed.id);
        log.push(`pdf_delete_page #${op.page}`);
      } else {
        throw new Error(`PDF에서 지원하지 않는 연산입니다: ${op.op}`);
      }
      nextDoc = { ...nextDoc, payload: { kind: 'pdf', data: pdf } };
    }
  }

  return { document: nextDoc, appliedCount: log.length, log };
}

// ============================================================================
// 5. SEMANTIC DIFF (Compare two versions of any supported document)
// ============================================================================

export function diffDocuments(docA: OpenDocument, docB: OpenDocument): DocumentDiffResult {
  const changes: Array<{ location: string; before: string; after: string }> = [];

  if (docA.payload.kind === 'rich' && docB.payload.kind === 'rich') {
    if ((docA.payload.data.headerText ?? '') !== (docB.payload.data.headerText ?? '')) {
      changes.push({
        location: 'header',
        before: docA.payload.data.headerText ?? '',
        after: docB.payload.data.headerText ?? '',
      });
    }
    if ((docA.payload.data.footerText ?? '') !== (docB.payload.data.footerText ?? '')) {
      changes.push({
        location: 'footer',
        before: docA.payload.data.footerText ?? '',
        after: docB.payload.data.footerText ?? '',
      });
    }
    // Inspect summaries deliberately truncate text. A diff must use the full
    // block, including formatting-only changes after the first 120 characters.
    const blocksA = parseRichBody(docA.payload.data.html).body.children;
    const blocksB = parseRichBody(docB.payload.data.html).body.children;
    const formatting = (block?: Element) => {
      if (!block) return '';
      const copy = block.cloneNode(true) as Element;
      for (const image of Array.from(copy.querySelectorAll('img'))) image.removeAttribute('src');
      return copy.outerHTML;
    };
    const maxLen = Math.max(blocksA.length, blocksB.length);
    for (let i = 0; i < maxLen; i++) {
      const a = blocksA[i]?.textContent ?? '';
      const b = blocksB[i]?.textContent ?? '';
      if (a !== b) {
        changes.push({ location: `block:${i}`, before: a, after: b });
      } else if (!blocksA[i]?.isEqualNode(blocksB[i] ?? null)) {
        const before = formatting(blocksA[i]);
        const after = formatting(blocksB[i]);
        if (before !== after) changes.push({ location: `block:${i}:format`, before, after });
      }
    }
  } else if (docA.payload.kind === 'spreadsheet' && docB.payload.kind === 'spreadsheet') {
    const sheetsA = docA.payload.data.sheets;
    const sheetsB = docB.payload.data.sheets;
    const names = new Set([...sheetsA.map((s) => s.name), ...sheetsB.map((s) => s.name)]);
    for (const name of names) {
      const sa = sheetsA.find((s) => s.name === name);
      const sb = sheetsB.find((s) => s.name === name);
      const allKeys = new Set([
        ...Object.keys(sa?.cells ?? {}),
        ...Object.keys(sb?.cells ?? {}),
      ]);
      for (const k of allKeys) {
        const ra = sa?.cells[k]?.raw ?? '';
        const rb = sb?.cells[k]?.raw ?? '';
        if (ra !== rb) {
          const [r, c] = k.split(':').map(Number);
          changes.push({
            location: `${name}!${colIndexToLetter(c)}${r + 1}`,
            before: ra,
            after: rb,
          });
        }
      }
    }
  } else if (docA.payload.kind === 'presentation' && docB.payload.kind === 'presentation') {
    const maxS = Math.max(docA.payload.data.slides.length, docB.payload.data.slides.length);
    for (let i = 0; i < maxS; i++) {
      const sa = docA.payload.data.slides[i];
      const sb = docB.payload.data.slides[i];
      const ta = sa ? sa.elements.map((e) => e.tableRows?.flat().join(' | ') ?? e.text ?? '').join(' | ') : '(없음)';
      const tb = sb ? sb.elements.map((e) => e.tableRows?.flat().join(' | ') ?? e.text ?? '').join(' | ') : '(없음)';
      if (ta !== tb) changes.push({ location: `slide:${i + 1}`, before: ta, after: tb });
      if ((sa?.notes ?? '') !== (sb?.notes ?? '')) {
        changes.push({
          location: `slide:${i + 1}:notes`,
          before: sa?.notes ?? '',
          after: sb?.notes ?? '',
        });
      }
    }
  } else {
    if(docA.payload.kind==='pdf' && docB.payload.kind==='pdf'){
      const old=docA.payload.data,next=docB.payload.data;
      for(const item of old.original?.items??[]){
        const before=old.replacements?.[item.target]??item.value;
        const after=next.replacements?.[item.target]??next.original?.items.find(n=>n.target===item.target)?.value??'';
        if(before!==after) changes.push({location:item.target,before,after});
      }
    }
    const aLines = readDocumentSlice(docA, { format: 'markdown' }).split('\n');
    const bLines = readDocumentSlice(docB, { format: 'markdown' }).split('\n');
    const maxL = Math.max(aLines.length, bLines.length);
    for (let i = 0; i < maxL; i++) {
      if ((aLines[i] ?? '') !== (bLines[i] ?? '')) {
        changes.push({
          location: `line:${i + 1}`,
          before: aLines[i] ?? '',
          after: bLines[i] ?? '',
        });
      }
    }
  }

  return {
    formatA: docA.format,
    formatB: docB.format,
    changed: changes.length > 0,
    changes,
  };
}

// ============================================================================
// 6. VALIDATE (Structural & formula health check for agents)
// ============================================================================

export async function validateDocument(
  doc: OpenDocument,
  options?: { unicodeFontBytes?: Uint8Array },
): Promise<ValidationReport> {
  const errors: string[] = [];
  const warnings: string[] = [];
  const metrics: Record<string, number | string> = {};

  if (doc.payload.kind === 'text' && doc.format === 'json') {
    try {
      JSON.parse(doc.payload.data.content);
      metrics.jsonValid = 'ok';
    } catch (err) {
      errors.push(`JSON 구문 오류: ${(err as Error).message}`);
    }
  }

  if (doc.payload.kind === 'spreadsheet') {
    let formulaCount = 0;
    let formulaErrors = 0;
    for (const sheet of doc.payload.data.sheets) {
      for (const [k, cell] of Object.entries(sheet.cells)) {
        if (cell.raw.trim().startsWith('=')) {
          formulaCount++;
          const [r, c] = k.split(':').map(Number);
          const val = evaluateCellValue(sheet, r, c, new Set(), doc.payload.data);
          if (/^#(ERR|CYCLE!|REF!|VALUE!|N\/A)$/.test(val)) {
            formulaErrors++;
            errors.push(`${sheet.name}!${colIndexToLetter(c)}${r + 1}: 수식 오류 (${val})`);
          }
        }
      }
    }
    metrics.sheets = doc.payload.data.sheets.length;
    metrics.formulas = formulaCount;
    metrics.formulaErrors = formulaErrors;
  }

  // Round-trip serialization check for binary formats
  try {
    const candidate = await serializeDocumentToBytes(doc, undefined, options).catch(async err => {
      if (!doc.dirty || !/사본|재구성|변환/.test(String(err))) throw err;
      warnings.push('원본에 저장할 수 없어 변환 사본의 구조만 검증했습니다.');
      return serializeDocumentToBytes(doc, undefined, {...options,allowRebuild:true});
    });
    const { bytes, actualFormat } = candidate;
    metrics.serializedBytes = bytes.byteLength;
    metrics.serializedFormat = actualFormat;

    if (actualFormat === 'hwpx') {
      const zip = await JSZip.loadAsync(bytes);
      const mime = await zip.file('mimetype')?.async('string');
      if (mime !== 'application/hwp+zip') {
        errors.push(`HWPX mimetype 불일치: ${mime ?? '없음'}`);
      }
      if (!zip.file('Contents/header.xml') || !zip.file('Contents/section0.xml')) {
        errors.push('HWPX 필수 파일(Contents/header.xml 또는 section0.xml) 누락');
      }
    } else if (actualFormat === 'docx') {
      const zip = await JSZip.loadAsync(bytes);
      if (!zip.file('word/document.xml')) {
        errors.push('DOCX 필수 파일(word/document.xml) 누락');
      }
    } else if (actualFormat === 'xlsx') {
      const zip = await JSZip.loadAsync(bytes);
      if (!zip.file('xl/workbook.xml')) {
        errors.push('XLSX 필수 파일(xl/workbook.xml) 누락');
      }
      const hasWorksheet = Object.keys(zip.files).some((k) =>
        /^xl\/worksheets\/[^/]+\.xml$/i.test(k),
      );
      if (!hasWorksheet) {
        errors.push('XLSX 워크시트 XML 누락');
      }
    } else if (actualFormat === 'pdf') {
      const loaded = await PDFDocument.load(bytes);
      metrics.pdfPages = loaded.getPageCount();
    }
  } catch (err) {
    errors.push(`직렬화 검증 실패: ${(err as Error).message}`);
  }

  return {
    valid: errors.length === 0,
    format: doc.format,
    errors,
    warnings,
    metrics,
  };
}
