import JSZip from 'jszip';
import type {
  SheetBaselineSnapshot,
  SheetCellStyle,
  SheetData,
  SheetMerge,
  WorkbookModel,
} from '../types/document';

export interface XlsxCellEdit {
  sheetIndex: number;
  row: number; // 0-based
  col: number; // 0-based
  value: string;
}

export type XlsxInPlacePatchResult =
  | {
      ok: true;
      bytes: Uint8Array;
      log: string[];
      updatedSheets: string[];
      recalculatedFormulas: number;
    }
  | {
      ok: false;
      reason: string;
    };

export interface XlsxModelPatchPlan {
  canPatchInPlace: boolean;
  reason?: string;
  edits: XlsxCellEdit[];
}

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const EXCEL_ERRORS = new Set([
  '#DIV/0!',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
]);

function serializeXmlDoc(doc: Document): string {
  if (typeof XMLSerializer !== 'undefined') {
    const raw = new XMLSerializer().serializeToString(doc);
    return raw.startsWith('<?xml')
      ? raw
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
  }
  const el = doc.documentElement;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${el.outerHTML}`;
}

function parseXmlDoc(xml: string): Document | null {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) return null;
  return doc;
}

function getLocalElements(root: Document | Element, localName: string): Element[] {
  const out: Element[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

function getDirectChildren(el: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < el.children.length; i++) {
    if (el.children[i].localName === localName) out.push(el.children[i]);
  }
  return out;
}

function getAttrLocal(el: Element, localName: string): string | null {
  const direct = el.getAttribute(localName);
  if (direct !== null) return direct;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === localName || a.name.endsWith(`:${localName}`)) {
      return a.value;
    }
  }
  return null;
}

function colToLetter(col: number): string {
  let n = col;
  let result = '';
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

function letterToCol(letters: string): number {
  let result = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

function parseA1(ref: string): { row: number; col: number } | null {
  const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  return {
    col: letterToCol(m[1]),
    row: Number(m[2]) - 1,
  };
}

function parseA1Range(range: string): { sRow: number; sCol: number; eRow: number; eCol: number } | null {
  const parts = range.split(':');
  if (parts.length === 1) {
    const p = parseA1(parts[0]);
    return p ? { sRow: p.row, sCol: p.col, eRow: p.row, eCol: p.col } : null;
  }
  if (parts.length !== 2) return null;
  const a = parseA1(parts[0]);
  const b = parseA1(parts[1]);
  if (!a || !b) return null;
  return {
    sRow: Math.min(a.row, b.row),
    sCol: Math.min(a.col, b.col),
    eRow: Math.max(a.row, b.row),
    eCol: Math.max(a.col, b.col),
  };
}

function stripIllegalXmlChars(str: string): string {
  // Remove XML 1.0 illegal control characters while keeping \t (0x09), \n (0x0A), \r (0x0D)
  // eslint-disable-next-line no-control-regex
  return str.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
}

function resolveZipFile(zip: JSZip, targetPath: string): { path: string; file: JSZip.JSZipObject } | null {
  const normalized = targetPath.replace(/^\/+/, '');
  const exact = zip.file(normalized);
  if (exact) return { path: normalized, file: exact };
  const lower = normalized.toLowerCase();
  for (const key of Object.keys(zip.files)) {
    if (key.toLowerCase() === lower && !zip.files[key].dir) {
      return { path: key, file: zip.files[key] };
    }
  }
  return null;
}

function resolveRelTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const stack: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') stack.pop();
    else stack.push(part);
  }
  return stack.join('/');
}

// ============================================================================
// Baseline snapshot & style key helpers for GUI / WorkbookModel diffing
// ============================================================================

export function canonicalStyleKey(style?: SheetCellStyle): string {
  if (!style) return '';
  const bold = Boolean(style.bold);
  const italic = Boolean(style.italic);
  const align = style.align ?? '';
  const color = style.color?.toUpperCase() ?? '';
  const bg = style.bg?.toUpperCase() ?? '';
  const numFmt = style.numFmt && style.numFmt !== 'general' ? style.numFmt : '';
  if (!bold && !italic && !align && !color && !bg && !numFmt) return '';
  return `${bold ? 1 : 0}|${italic ? 1 : 0}|${align}|${color}|${bg}|${numFmt}`;
}

function canonicalColWidthsKey(colWidths?: Record<number, number>): string {
  if (!colWidths) return '';
  const entries = Object.entries(colWidths)
    .filter(([, w]) => typeof w === 'number' && w > 0)
    .sort(([a], [b]) => Number(a) - Number(b));
  return entries.map(([k, v]) => `${k}:${v}`).join(',');
}

function canonicalMergesKey(merges?: SheetMerge[]): string {
  if (!merges || merges.length === 0) return '';
  return merges
    .map((m) => `${m.sRow}:${m.sCol}-${m.eRow}:${m.eCol}`)
    .sort()
    .join(',');
}

export function createWorkbookBaseline(sheets: SheetData[]): SheetBaselineSnapshot[] {
  return sheets.map((sheet) => {
    const cells: Record<string, { raw: string; styleKey: string }> = {};
    for (const [k, cell] of Object.entries(sheet.cells)) {
      const styleKey = canonicalStyleKey(cell.style);
      if (cell.raw !== '' || styleKey !== '') {
        cells[k] = { raw: cell.raw, styleKey };
      }
    }
    return {
      name: sheet.name,
      cells,
      colWidthsKey: canonicalColWidthsKey(sheet.colWidths),
      mergesKey: canonicalMergesKey(sheet.merges),
    };
  });
}

/**
 * Compares the current WorkbookModel against its original open/save baseline to determine
 * whether the edits are pure cell value/formula changes eligible for lossless in-place XML patching.
 */
export function planXlsxModelInPlacePatch(model: WorkbookModel): XlsxModelPatchPlan {
  if (!model.originalBytes || !model.originalBaseline) {
    return {
      canPatchInPlace: false,
      reason: '원본 XLSX 바이너리 기준점이 없습니다.',
      edits: [],
    };
  }

  const base = model.originalBaseline;
  if (model.sheets.length !== base.length) {
    return {
      canPatchInPlace: false,
      reason: '시트 추가 또는 삭제는 원본 XML 국소 패치를 지원하지 않습니다.',
      edits: [],
    };
  }

  const edits: XlsxCellEdit[] = [];

  for (let sIdx = 0; sIdx < model.sheets.length; sIdx++) {
    const sheet = model.sheets[sIdx];
    const baseSheet = base[sIdx];

    if (sheet.name !== baseSheet.name) {
      return {
        canPatchInPlace: false,
        reason: `시트 이름 변경("${baseSheet.name}" -> "${sheet.name}")은 원본 XML 국소 패치를 지원하지 않습니다.`,
        edits: [],
      };
    }

    if (canonicalMergesKey(sheet.merges) !== baseSheet.mergesKey) {
      return {
        canPatchInPlace: false,
        reason: `셀 병합 변경(${sheet.name})은 원본 XML 국소 패치를 지원하지 않습니다.`,
        edits: [],
      };
    }

    if (canonicalColWidthsKey(sheet.colWidths) !== baseSheet.colWidthsKey) {
      return {
        canPatchInPlace: false,
        reason: `열 너비 변경(${sheet.name})은 원본 XML 국소 패치를 지원하지 않습니다.`,
        edits: [],
      };
    }

    const allKeys = new Set([...Object.keys(baseSheet.cells), ...Object.keys(sheet.cells)]);
    for (const k of allKeys) {
      const prev = baseSheet.cells[k];
      const next = sheet.cells[k];
      const prevRaw = prev?.raw ?? '';
      const nextRaw = next?.raw ?? '';
      const prevStyle = prev?.styleKey ?? '';
      const nextStyle = canonicalStyleKey(next?.style);

      if (prevStyle !== nextStyle) {
        const [r, c] = k.split(':').map(Number);
        return {
          canPatchInPlace: false,
          reason: `셀 서식 변경(${sheet.name}!${colToLetter(c)}${r + 1})은 원본 XML 국소 패치를 지원하지 않습니다.`,
          edits: [],
        };
      }

      if (prevRaw !== nextRaw) {
        const [r, c] = k.split(':').map(Number);
        if (!Number.isNaN(r) && !Number.isNaN(c)) {
          edits.push({ sheetIndex: sIdx, row: r, col: c, value: nextRaw });
        }
      }
    }
  }

  return { canPatchInPlace: true, edits };
}

// ============================================================================
// Inspect original XLSX features that model-rebuild cannot preserve
// ============================================================================

function isDateNumFmtCode(code: string): boolean {
  // Strip quoted text, escaped chars, and [bracketed] color/locale/condition tags
  const cleaned = code
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, '')
    .toLowerCase();
  if (!cleaned) return false;
  // Numeric formats have # or 0 without year/day/hour tokens
  const hasDateToken = /[ydhs]/.test(cleaned);
  const hasNumericPlaceholder = /[#0]/.test(cleaned);
  return hasDateToken && !hasNumericPlaceholder;
}

function isBuiltInDateNumFmtId(id: number): boolean {
  return (
    (id >= 14 && id <= 22) ||
    (id >= 27 && id <= 36) ||
    (id >= 45 && id <= 47) ||
    (id >= 50 && id <= 58) ||
    (id >= 71 && id <= 81)
  );
}

function collectDateStyleIndices(stylesDoc: Document | null): Set<number> {
  const dateStyles = new Set<number>();
  if (!stylesDoc) return dateStyles;

  const customDateFmtIds = new Set<number>();
  for (const nf of getLocalElements(stylesDoc, 'numFmt')) {
    const id = Number(nf.getAttribute('numFmtId'));
    const code = nf.getAttribute('formatCode') ?? '';
    if (!Number.isNaN(id) && isDateNumFmtCode(code)) {
      customDateFmtIds.add(id);
    }
  }

  const cellXfsEl = getLocalElements(stylesDoc, 'cellXfs')[0];
  if (!cellXfsEl) return dateStyles;
  const xfs = getDirectChildren(cellXfsEl, 'xf');
  xfs.forEach((xf, idx) => {
    const numFmtId = Number(xf.getAttribute('numFmtId') ?? '0');
    if (isBuiltInDateNumFmtId(numFmtId) || customDateFmtIds.has(numFmtId)) {
      dateStyles.add(idx);
    }
  });
  return dateStyles;
}

/**
 * Inspects an .xlsx archive and lists original workbook features that would be lost
 * if OpenDocs falls back to model-rebuild (fresh ExcelJS serialization).
 */
export async function inspectXlsxPreservedFeatures(bytes: Uint8Array): Promise<string[]> {
  const features = new Set<string>();
  try {
    const zip = await JSZip.loadAsync(bytes);
    const names = Object.keys(zip.files).filter((k) => !zip.files[k].dir);

    if (names.some((n) => /^xl\/(drawings|media)\//i.test(n))) {
      features.add('도형/이미지');
    }
    if (names.some((n) => /^xl\/charts\//i.test(n))) {
      features.add('차트');
    }
    if (names.some((n) => /^xl\/printerSettings\//i.test(n))) {
      features.add('프린터/인쇄 설정');
    }
    if (names.some((n) => /^xl\/(tables|pivotTables|comments|slicers)/i.test(n))) {
      features.add('표/피벗/메모');
    }

    // Inspect xl/styles.xml for borders and number formats
    const stylesEntry = resolveZipFile(zip, 'xl/styles.xml');
    if (stylesEntry) {
      const stylesXml = await stylesEntry.file.async('string');
      const stylesDoc = parseXmlDoc(stylesXml);
      if (stylesDoc) {
        const bordersEl = getLocalElements(stylesDoc, 'borders')[0];
        if (bordersEl) {
          const borders = getDirectChildren(bordersEl, 'border');
          const hasStyledBorder = borders.some((b) =>
            ['left', 'right', 'top', 'bottom', 'diagonal'].some((side) => {
              const sEl = getDirectChildren(b, side)[0];
              return Boolean(sEl && (sEl.getAttribute('style') || sEl.children.length > 0));
            }),
          );
          if (hasStyledBorder) features.add('셀 테두리');
        }

        const numFmts = getLocalElements(stylesDoc, 'numFmt');
        const cellXfsEl = getLocalElements(stylesDoc, 'cellXfs')[0];
        const xfs = cellXfsEl ? getDirectChildren(cellXfsEl, 'xf') : [];
        const hasNumFmt =
          numFmts.length > 0 ||
          xfs.some((xf) => {
            const id = Number(xf.getAttribute('numFmtId') ?? '0');
            return !Number.isNaN(id) && id !== 0;
          });
        if (hasNumFmt) features.add('숫자 표시 형식');
      }
    }

    // Inspect worksheets for pageSetup, headerFooter, drawings, conditional formatting, data validations
    const sheetPaths = names.filter((n) => /^xl\/worksheets\/[^/]+\.xml$/i.test(n));
    for (const sp of sheetPaths) {
      const xml = await zip.file(sp)!.async('string');
      if (/<drawing\b|<legacyDrawing\b/.test(xml)) {
        features.add('도형/이미지');
      }
      if (/<pageSetup\b|<headerFooter\b|<rowBreaks\b|<colBreaks\b/.test(xml)) {
        features.add('프린터/인쇄 설정');
      }
      if (/<conditionalFormatting\b|<dataValidations\b|<autoFilter\b/.test(xml)) {
        features.add('조건부 서식/유효성/필터');
      }
    }
  } catch {
    // Non-fatal; return whatever was gathered
  }
  return Array.from(features);
}

// ============================================================================
// Lossless In-Place OOXML Worksheet Cell Patcher
// ============================================================================

function isoDateToExcelSerial(isoDate: string, date1904: boolean): number | null {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  const utcMs = Date.UTC(year, month - 1, day);
  if (Number.isNaN(utcMs)) return null;
  const d = new Date(utcMs);
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) {
    return null;
  }
  const epochMs = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  return Math.round((utcMs - epochMs) / 86400000);
}

function isPlainNumericLiteral(trimmed: string): boolean {
  if (!trimmed) return false;
  if (/^[+-]?0\d+/.test(trimmed)) return false; // Preserve leading-zero codes like 01234 as string
  if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) return false;
  return Number.isFinite(Number(trimmed));
}

function setCachedFormulaValue(
  wsDoc: Document,
  wsNs: string,
  cellEl: Element,
  evaluated: string,
): void {
  // Remove existing <v> and <is> while keeping <f>
  for (const child of Array.from(cellEl.children)) {
    if (child.localName === 'v' || child.localName === 'is') {
      cellEl.removeChild(child);
    }
  }

  if (evaluated === '#ERR' || evaluated === '#CYCLE!') {
    // Do not write OpenDocs internal error markers as cached Excel values
    cellEl.removeAttribute('t');
    return;
  }

  if (EXCEL_ERRORS.has(evaluated)) {
    cellEl.setAttribute('t', 'e');
    const vEl = wsDoc.createElementNS(wsNs, 'v');
    vEl.textContent = evaluated;
    cellEl.appendChild(vEl);
    return;
  }

  if (evaluated !== '' && isPlainNumericLiteral(evaluated)) {
    cellEl.removeAttribute('t');
    const vEl = wsDoc.createElementNS(wsNs, 'v');
    vEl.textContent = String(Number(evaluated));
    cellEl.appendChild(vEl);
    return;
  }

  cellEl.setAttribute('t', 'str');
  const vEl = wsDoc.createElementNS(wsNs, 'v');
  vEl.textContent = stripIllegalXmlChars(evaluated);
  cellEl.appendChild(vEl);
}

interface WorksheetDescriptor {
  name: string;
  localSheetId: number;
  targetPath: string;
}

async function resolveWorksheetList(
  zip: JSZip,
  wbDoc: Document,
): Promise<WorksheetDescriptor[] | null> {
  const relsEntry = resolveZipFile(zip, 'xl/_rels/workbook.xml.rels');
  if (!relsEntry) return null;
  const relsDoc = parseXmlDoc(await relsEntry.file.async('string'));
  if (!relsDoc) return null;

  const relMap = new Map<string, { target: string; type: string }>();
  for (const rel of getLocalElements(relsDoc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const type = rel.getAttribute('Type') ?? '';
    if (id && target) {
      relMap.set(id, { target, type });
    }
  }

  const sheets: WorksheetDescriptor[] = [];
  for (const [localSheetId, sheetEl] of getLocalElements(wbDoc, 'sheet').entries()) {
    const name = sheetEl.getAttribute('name') ?? '';
    const rId = getAttrLocal(sheetEl, 'id');
    if (!rId) continue;
    const rel = relMap.get(rId);
    if (!rel) continue;
    // Skip chartsheets / dialogsheets so sheetIndex matches parseXlsx (ExcelJS worksheets)
    if (rel.type && !rel.type.endsWith('/worksheet')) continue;
    const resolvedPath = resolveRelTarget('xl', rel.target);
    const entry = resolveZipFile(zip, resolvedPath);
    if (!entry) continue;
    sheets.push({ name, localSheetId, targetPath: entry.path });
  }

  return sheets;
}

export interface XlsxPrintHeaderFooter {
  differentFirst: boolean;
  differentOddEven: boolean;
  alignWithMargins: boolean;
  scaleWithDoc: boolean;
  oddHeader: string;
  oddFooter: string;
  evenHeader: string;
  evenFooter: string;
  firstHeader: string;
  firstFooter: string;
}

export interface XlsxPrintSettings {
  area: string;
  titles: string;
  setup: Record<string, string>;
  margins: Record<string, string>;
  options: Record<string, string>;
  headerFooter?: XlsxPrintHeaderFooter;
  fitToPage: boolean;
  skip?: boolean;
  rowBreaks: number[];
  colBreaks: number[];
}

/** Read workbook metadata and the worksheet parts selected for printing. */
export async function readXlsxPrintSettings(
  bytes: Uint8Array,
  names: readonly string[],
  signal?: AbortSignal,
) {
  const zip = await JSZip.loadAsync(bytes);
  const wanted = new Set(names);
  const readPart = async (entry: JSZip.JSZipObject) => {
    signal?.throwIfAborted();
    const xml = await entry.async('string');
    signal?.throwIfAborted();
    const doc = parseXmlDoc(xml);
    if (!doc) throw new Error('Invalid XLSX print settings part');
    return doc;
  };
  const workbook = resolveZipFile(zip, 'xl/workbook.xml');
  if (!workbook) throw new Error('Missing XLSX workbook');
  const wbDoc = await readPart(workbook.file);
  const sheets = await resolveWorksheetList(zip, wbDoc);
  if (!sheets) throw new Error('Missing XLSX worksheet relationships');
  const definitions = getLocalElements(wbDoc, 'definedName');
  const result = new Map<string, XlsxPrintSettings>();
  for (const { name, localSheetId, targetPath } of sheets) {
    if (!wanted.has(name)) continue;
    const doc = await readPart(zip.file(targetPath)!);
    const root = doc.documentElement;
    const get = (key: string): Element | undefined => getDirectChildren(root, key)[0];
    const attrs = (key: string) => Object.fromEntries(
      Array.from(get(key)?.attributes ?? [], (attr) => [attr.localName, attr.value]),
    );
    const readBreaks = (axis: string) => Array.from(get(axis)?.children ?? [])
      .filter((el) => el.localName === 'brk' && ['1', 'true'].includes(el.getAttribute('man') ?? ''))
      .map((el) => Number(el.getAttribute('id')))
      .filter((index) => Number.isSafeInteger(index) && index > 0);
    const named = (key: string) => definitions.find((el) =>
      el.getAttribute('localSheetId') === String(localSheetId) && el.getAttribute('name') === key,
    )?.textContent ?? '';
    const headerFooterElement = get('headerFooter');
    const headerFooterAttrs = attrs('headerFooter');
    const headerFooterText = (key: string) => headerFooterElement
      ? getDirectChildren(headerFooterElement, key)[0]?.textContent ?? ''
      : '';
    const headerFooter: XlsxPrintHeaderFooter | undefined = headerFooterElement && {
      differentFirst: ['1', 'true'].includes(headerFooterAttrs.differentFirst),
      differentOddEven: ['1', 'true'].includes(headerFooterAttrs.differentOddEven),
      alignWithMargins: !['0', 'false'].includes(headerFooterAttrs.alignWithMargins),
      scaleWithDoc: !['0', 'false'].includes(headerFooterAttrs.scaleWithDoc),
      oddHeader: headerFooterText('oddHeader'), oddFooter: headerFooterText('oddFooter'),
      evenHeader: headerFooterText('evenHeader'), evenFooter: headerFooterText('evenFooter'),
      firstHeader: headerFooterText('firstHeader'), firstFooter: headerFooterText('firstFooter'),
    };
    result.set(name, {
      area: named('_xlnm.Print_Area'),
      titles: named('_xlnm.Print_Titles'),
      setup: attrs('pageSetup'),
      margins: attrs('pageMargins'),
      options: attrs('printOptions'),
      headerFooter,
      fitToPage: ['1', 'true'].includes(get('sheetPr')?.getElementsByTagNameNS('*', 'pageSetUpPr')[0]?.getAttribute('fitToPage') ?? ''),
      rowBreaks: readBreaks('rowBreaks'),
      colBreaks: readBreaks('colBreaks'),
    });
  }
  return result;
}

/**
 * Losslessly patches cell values/formulas inside an existing .xlsx ZIP archive directly at the
 * OOXML worksheet XML level. Preserves all untouched ZIP entries (styles, borders, number formats,
 * drawings, shapes, images, charts, printerSettings, themes, tables, comments, pageSetup) byte-for-byte.
 */
export async function patchXlsxCellsInPlace(
  originalBytes: Uint8Array,
  edits: XlsxCellEdit[],
  originalWorkbook: WorkbookModel,
  updatedWorkbook: WorkbookModel,
  evaluateCell: (sheet: SheetData, row: number, col: number) => string,
): Promise<XlsxInPlacePatchResult> {
  if (edits.length === 0) {
    return {
      ok: true,
      bytes: new Uint8Array(originalBytes),
      log: ['in-place xlsx: 변경된 셀 없음 (원본 유지)'],
      updatedSheets: [],
      recalculatedFormulas: 0,
    };
  }

  const zip = await JSZip.loadAsync(originalBytes);
  const wbEntry = resolveZipFile(zip, 'xl/workbook.xml');
  if (!wbEntry) {
    return { ok: false, reason: 'xl/workbook.xml을 찾을 수 없습니다.' };
  }
  const wbDoc = parseXmlDoc(await wbEntry.file.async('string'));
  if (!wbDoc) {
    return { ok: false, reason: 'xl/workbook.xml XML 파싱에 실패했습니다.' };
  }

  const worksheets = await resolveWorksheetList(zip, wbDoc);
  if (!worksheets || worksheets.length === 0) {
    return { ok: false, reason: '워크시트 경로를 해석할 수 없습니다.' };
  }

  const wbPrEl = getLocalElements(wbDoc, 'workbookPr')[0];
  const date1904Attr = wbPrEl?.getAttribute('date1904');
  const date1904 = date1904Attr === '1' || date1904Attr === 'true';

  // Read-only styles inspection for date cell format awareness
  const stylesEntry = resolveZipFile(zip, 'xl/styles.xml');
  const stylesDoc = stylesEntry ? parseXmlDoc(await stylesEntry.file.async('string')) : null;
  const dateStyleIndices = collectDateStyleIndices(stylesDoc);

  // Lazy sharedStrings.xml helper (only modified if a new string entry is appended)
  const sstEntry = resolveZipFile(zip, 'xl/sharedStrings.xml');
  let sstDoc: Document | null = null;
  let sstNs = '';
  let sstPlainIndex: Map<string, number> | null = null;
  let sstTotalEntries = 0;
  let sstDirty = false;

  const getOrAppendSharedString = async (text: string): Promise<number | null> => {
    if (!sstEntry) return null;
    if (!sstDoc) {
      sstDoc = parseXmlDoc(await sstEntry.file.async('string'));
      if (!sstDoc) return null;
      sstNs = sstDoc.documentElement.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      sstPlainIndex = new Map<string, number>();
      const sis = getDirectChildren(sstDoc.documentElement, 'si');
      sstTotalEntries = sis.length;
      sis.forEach((si, idx) => {
        if (si.children.length === 1 && si.children[0].localName === 't') {
          const existingText = si.children[0].textContent ?? '';
          if (!sstPlainIndex!.has(existingText)) {
            sstPlainIndex!.set(existingText, idx);
          }
        }
      });
    }

    const existing = sstPlainIndex!.get(text);
    if (existing !== undefined) return existing;

    const siEl = sstDoc.createElementNS(sstNs, 'si');
    const tEl = sstDoc.createElementNS(sstNs, 't');
    if (/^\s|\s$|[\r\n\t]/.test(text)) {
      tEl.setAttribute('xml:space', 'preserve');
    }
    tEl.textContent = text;
    siEl.appendChild(tEl);
    sstDoc.documentElement.appendChild(siEl);

    const newIdx = sstTotalEntries++;
    sstPlainIndex!.set(text, newIdx);
    sstDoc.documentElement.setAttribute('uniqueCount', String(sstTotalEntries));
    const prevCount = Number(sstDoc.documentElement.getAttribute('count'));
    if (!Number.isNaN(prevCount) && sstDoc.documentElement.hasAttribute('count')) {
      sstDoc.documentElement.setAttribute('count', String(Math.max(sstTotalEntries, prevCount + 1)));
    }
    sstDirty = true;
    return newIdx;
  };

  // Group edits by sheetIndex (last write wins if the same cell is edited twice)
  const editsBySheet = new Map<number, XlsxCellEdit[]>();
  for (const edit of edits) {
    if (edit.sheetIndex < 0 || edit.sheetIndex >= worksheets.length) {
      return { ok: false, reason: `유효하지 않은 시트 인덱스입니다: ${edit.sheetIndex}` };
    }
    const list = editsBySheet.get(edit.sheetIndex) ?? [];
    list.push(edit);
    editsBySheet.set(edit.sheetIndex, list);
  }

  const log: string[] = [];
  const updatedSheets: string[] = [];
  let formulasChanged = false;
  let anyFormulaInModifiedSheets = false;
  let recalculatedFormulas = 0;

  for (const [sheetIndex, sheetEdits] of editsBySheet.entries()) {
    const wsDesc = worksheets[sheetIndex];
    const wsFile = zip.file(wsDesc.targetPath);
    if (!wsFile) {
      return { ok: false, reason: `워크시트 파일을 찾을 수 없습니다: ${wsDesc.targetPath}` };
    }

    const wsDoc = parseXmlDoc(await wsFile.async('string'));
    if (!wsDoc) {
      return { ok: false, reason: `워크시트 XML 파싱 실패: ${wsDesc.targetPath}` };
    }

    const wsNs =
      wsDoc.documentElement.namespaceURI ||
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const sheetDataEl = getLocalElements(wsDoc, 'sheetData')[0];
    if (!sheetDataEl) {
      return { ok: false, reason: `워크시트에 sheetData가 없습니다: ${wsDesc.name}` };
    }

    // Index existing rows and cells, plus scan array/dataTable/shared formulas
    const rowByNum = new Map<number, Element>();
    const cellByRef = new Map<string, Element>();
    const arrayRanges: Array<{ sRow: number; sCol: number; eRow: number; eCol: number }> = [];
    const sharedGroups = new Map<string, Element[]>();

    let seqRowNum = 0;
    for (const rowEl of getDirectChildren(sheetDataEl, 'row')) {
      const rAttr = rowEl.getAttribute('r');
      const rNum = rAttr ? Number(rAttr) : seqRowNum + 1;
      if (!Number.isNaN(rNum) && rNum >= 1) {
        seqRowNum = rNum;
        rowByNum.set(rNum, rowEl);
      }
      let seqCol = -1;
      for (const cEl of getDirectChildren(rowEl, 'c')) {
        const rawRef = (cEl.getAttribute('r') ?? '').toUpperCase();
        let ref = rawRef;
        if (ref) {
          const parsed = parseA1(ref);
          if (parsed) seqCol = parsed.col;
        } else if (seqRowNum >= 1) {
          seqCol += 1;
          ref = `${colToLetter(seqCol)}${seqRowNum}`;
        }
        if (!ref) continue;
        cellByRef.set(ref, cEl);
        const fEl = getDirectChildren(cEl, 'f')[0];
        if (fEl) {
          const fType = fEl.getAttribute('t');
          if (fType === 'array' || fType === 'dataTable') {
            const fRef = fEl.getAttribute('ref') ?? ref;
            const parsed = parseA1Range(fRef);
            if (parsed) arrayRanges.push(parsed);
          } else if (fType === 'shared') {
            const si = fEl.getAttribute('si');
            if (si !== null) {
              const grp = sharedGroups.get(si) ?? [];
              grp.push(cEl);
              sharedGroups.set(si, grp);
            }
          }
        }
      }
    }

    const origSheetModel = originalWorkbook.sheets[sheetIndex];
    const updatedSheetModel = updatedWorkbook.sheets[sheetIndex];
    if (origSheetModel && origSheetModel.name !== wsDesc.name) {
      return {
        ok: false,
        reason: `워크시트 이름 매핑 불일치(${origSheetModel.name} != ${wsDesc.name})로 국소 패치를 중단했습니다.`,
      };
    }
    const expandedSharedIds = new Set<string>();

    let touchedMinRow = Infinity;
    let touchedMinCol = Infinity;
    let touchedMaxRow = -1;
    let touchedMaxCol = -1;

    for (const edit of sheetEdits) {
      const { row, col, value } = edit;
      const rowNum = row + 1;
      const ref = `${colToLetter(col)}${rowNum}`;

      // Guard against array formulas / data tables
      const hitsArray = arrayRanges.some(
        (rg) => row >= rg.sRow && row <= rg.eRow && col >= rg.sCol && col <= rg.eCol,
      );
      if (hitsArray) {
        return {
          ok: false,
          reason: `배열 수식 또는 데이터 테이블 셀(${wsDesc.name}!${ref})은 국소 XML 패치를 지원하지 않습니다.`,
        };
      }

      let cellEl = cellByRef.get(ref);

      // If directly editing a cell in a shared formula group, expand sibling cells in that group first
      if (cellEl) {
        const existingF = getDirectChildren(cellEl, 'f')[0];
        if (existingF && existingF.getAttribute('t') === 'shared') {
          const si = existingF.getAttribute('si');
          if (si !== null && !expandedSharedIds.has(si)) {
            const siblings = sharedGroups.get(si) ?? [];
            for (const sibEl of siblings) {
              const sibRef = (sibEl.getAttribute('r') ?? '').toUpperCase();
              if (sibRef === ref) continue;
              const sibPos = parseA1(sibRef);
              if (!sibPos) {
                return { ok: false, reason: `공유 수식 셀 좌표를 해석할 수 없습니다: ${sibRef}` };
              }
              const expandedRaw = origSheetModel?.cells[`${sibPos.row}:${sibPos.col}`]?.raw ?? '';
              if (!expandedRaw.startsWith('=')) {
                return {
                  ok: false,
                  reason: `공유 수식(${wsDesc.name}!${sibRef})을 안전하게 전개할 수 없습니다.`,
                };
              }
              const sibF = getDirectChildren(sibEl, 'f')[0];
              if (sibF) {
                sibF.removeAttribute('t');
                sibF.removeAttribute('si');
                sibF.removeAttribute('ref');
                sibF.textContent = expandedRaw.slice(1);
              }
            }
            expandedSharedIds.add(si);
            formulasChanged = true;
          }
        }
      }

      const oldF = cellEl ? getDirectChildren(cellEl, 'f')[0] : undefined;
      const hadFormula = Boolean(oldF);
      const oldFormulaText = oldF ? (oldF.textContent ?? '').trim() : '';
      const trimmed = value.trim();
      const willHaveFormula = trimmed.startsWith('=');
      const newFormulaText = willHaveFormula ? trimmed.slice(1) : '';
      if (hadFormula !== willHaveFormula || (hadFormula && oldFormulaText !== newFormulaText)) {
        formulasChanged = true;
      }

      // Ensure <row r="..."> exists in ascending row order
      let rowEl = rowByNum.get(rowNum);
      if (!rowEl) {
        rowEl = wsDoc.createElementNS(wsNs, 'row');
        rowEl.setAttribute('r', String(rowNum));
        const existingRows = getDirectChildren(sheetDataEl, 'row');
        const nextRow = existingRows.find((el) => Number(el.getAttribute('r')) > rowNum);
        if (nextRow) sheetDataEl.insertBefore(rowEl, nextRow);
        else sheetDataEl.appendChild(rowEl);
        rowByNum.set(rowNum, rowEl);
      }

      // Ensure <c r="..."> exists in ascending column order
      if (!cellEl) {
        cellEl = wsDoc.createElementNS(wsNs, 'c');
        cellEl.setAttribute('r', ref);
        const existingCells = getDirectChildren(rowEl, 'c');
        const nextCell = existingCells.find((el) => {
          const pos = parseA1(el.getAttribute('r') ?? '');
          return pos !== null && pos.col > col;
        });
        if (nextCell) rowEl.insertBefore(cellEl, nextCell);
        else rowEl.appendChild(cellEl);
        cellByRef.set(ref, cellEl);
        // Remove optional spans hint if we added a cell to an existing row
        if (rowEl.hasAttribute('spans')) {
          rowEl.removeAttribute('spans');
        }
      }

      const prevType = cellEl.getAttribute('t');
      const styleIdx = cellEl.hasAttribute('s') ? Number(cellEl.getAttribute('s')) : -1;

      // Clear previous value/formula/inlineStr children while preserving s="..." and other attributes
      for (const child of Array.from(cellEl.children)) {
        if (child.localName === 'f' || child.localName === 'v' || child.localName === 'is') {
          cellEl.removeChild(child);
        }
      }

      if (value === '') {
        cellEl.removeAttribute('t');
      } else if (willHaveFormula) {
        const fEl = wsDoc.createElementNS(wsNs, 'f');
        fEl.textContent = stripIllegalXmlChars(newFormulaText);
        cellEl.appendChild(fEl);
        if (updatedSheetModel) {
          const evaluated = evaluateCell(updatedSheetModel, row, col);
          setCachedFormulaValue(wsDoc, wsNs, cellEl, evaluated);
        } else {
          cellEl.removeAttribute('t');
        }
      } else if (
        styleIdx >= 0 &&
        dateStyleIndices.has(styleIdx) &&
        /^\d{4}-\d{2}-\d{2}$/.test(trimmed)
      ) {
        const serial = isoDateToExcelSerial(trimmed, date1904);
        if (serial !== null) {
          cellEl.removeAttribute('t');
          const vEl = wsDoc.createElementNS(wsNs, 'v');
          vEl.textContent = String(serial);
          cellEl.appendChild(vEl);
        } else {
          const safeStr = stripIllegalXmlChars(value);
          const sharedIdx = await getOrAppendSharedString(safeStr);
          if (sharedIdx !== null) {
            cellEl.setAttribute('t', 's');
            const vEl = wsDoc.createElementNS(wsNs, 'v');
            vEl.textContent = String(sharedIdx);
            cellEl.appendChild(vEl);
          } else {
            cellEl.setAttribute('t', 'inlineStr');
            const isEl = wsDoc.createElementNS(wsNs, 'is');
            const tEl = wsDoc.createElementNS(wsNs, 't');
            if (/^\s|\s$|[\r\n\t]/.test(safeStr)) tEl.setAttribute('xml:space', 'preserve');
            tEl.textContent = safeStr;
            isEl.appendChild(tEl);
            cellEl.appendChild(isEl);
          }
        }
      } else if (prevType === 'b' && /^(true|false)$/i.test(trimmed)) {
        cellEl.setAttribute('t', 'b');
        const vEl = wsDoc.createElementNS(wsNs, 'v');
        vEl.textContent = trimmed.toLowerCase() === 'true' ? '1' : '0';
        cellEl.appendChild(vEl);
      } else if (isPlainNumericLiteral(trimmed)) {
        cellEl.removeAttribute('t');
        const vEl = wsDoc.createElementNS(wsNs, 'v');
        vEl.textContent = String(Number(trimmed));
        cellEl.appendChild(vEl);
      } else {
        const safeStr = stripIllegalXmlChars(value);
        const sharedIdx = await getOrAppendSharedString(safeStr);
        if (sharedIdx !== null) {
          cellEl.setAttribute('t', 's');
          const vEl = wsDoc.createElementNS(wsNs, 'v');
          vEl.textContent = String(sharedIdx);
          cellEl.appendChild(vEl);
        } else {
          cellEl.setAttribute('t', 'inlineStr');
          const isEl = wsDoc.createElementNS(wsNs, 'is');
          const tEl = wsDoc.createElementNS(wsNs, 't');
          if (/^\s|\s$|[\r\n\t]/.test(safeStr)) tEl.setAttribute('xml:space', 'preserve');
          tEl.textContent = safeStr;
          isEl.appendChild(tEl);
          cellEl.appendChild(isEl);
        }
      }

      if (row < touchedMinRow) touchedMinRow = row;
      if (col < touchedMinCol) touchedMinCol = col;
      if (row > touchedMaxRow) touchedMaxRow = row;
      if (col > touchedMaxCol) touchedMaxCol = col;
      log.push(`in-place xlsx set_cell ${wsDesc.name}!${ref} = ${value}`);
    }

    // Expand <dimension ref="..."/> if newly edited cells fall outside existing bounds
    const dimEl = getLocalElements(wsDoc, 'dimension')[0];
    if (dimEl && touchedMaxRow >= 0 && touchedMaxCol >= 0) {
      const curRange = parseA1Range(dimEl.getAttribute('ref') ?? '');
      if (curRange) {
        const nextSRow = Math.min(curRange.sRow, touchedMinRow);
        const nextSCol = Math.min(curRange.sCol, touchedMinCol);
        const nextERow = Math.max(curRange.eRow, touchedMaxRow);
        const nextECol = Math.max(curRange.eCol, touchedMaxCol);
        if (
          nextSRow !== curRange.sRow ||
          nextSCol !== curRange.sCol ||
          nextERow !== curRange.eRow ||
          nextECol !== curRange.eCol
        ) {
          dimEl.setAttribute(
            'ref',
            `${colToLetter(nextSCol)}${nextSRow + 1}:${colToLetter(nextECol)}${nextERow + 1}`,
          );
        }
      }
    }

    // Update cached <v> on formula cells in this modified sheet so Quick Look / data-only readers
    // immediately see updated results without disturbing <f> or shared formula definitions.
    if (updatedSheetModel) {
      for (const [ref, cEl] of cellByRef.entries()) {
        const fEl = getDirectChildren(cEl, 'f')[0];
        if (!fEl) continue;
        anyFormulaInModifiedSheets = true;
        const fType = fEl.getAttribute('t');
        if (fType === 'array' || fType === 'dataTable') continue;
        const pos = parseA1(ref);
        if (!pos) continue;
        const evaluated = evaluateCell(updatedSheetModel, pos.row, pos.col);
        if (evaluated !== '#ERR' && evaluated !== '#CYCLE!') {
          setCachedFormulaValue(wsDoc, wsNs, cEl, evaluated);
          recalculatedFormulas++;
        }
      }
    }

    zip.file(wsDesc.targetPath, serializeXmlDoc(wsDoc));
    updatedSheets.push(wsDesc.name);
  }

  // Write updated sharedStrings.xml only if we appended new strings
  if (sstDirty && sstEntry && sstDoc) {
    zip.file(sstEntry.path, serializeXmlDoc(sstDoc));
  }

  // If workbook contains formulas (including cross-sheet formulas on untouched sheets when calcChain.xml is absent),
  // set fullCalcOnLoad="1" and clean stale calcChain when formulas changed.
  const calcChainEntry = resolveZipFile(zip, 'xl/calcChain.xml');
  let hasWorkbookFormulas =
    anyFormulaInModifiedSheets || formulasChanged || Boolean(calcChainEntry);
  if (!hasWorkbookFormulas) {
    for (let idx = 0; idx < worksheets.length; idx++) {
      if (editsBySheet.has(idx)) continue;
      const otherFile = zip.file(worksheets[idx].targetPath);
      if (!otherFile) continue;
      const otherXml = await otherFile.async('string');
      if (/<f[\s>]/.test(otherXml)) {
        hasWorkbookFormulas = true;
        break;
      }
    }
  }

  if (hasWorkbookFormulas) {
    const wbNs =
      wbDoc.documentElement.namespaceURI ||
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    let calcPrEl = getLocalElements(wbDoc, 'calcPr')[0];
    if (!calcPrEl) {
      calcPrEl = wbDoc.createElementNS(wbNs, 'calcPr');
      const afterCalcPr = new Set([
        'oleSize',
        'customWorkbookViews',
        'pivotCaches',
        'smartTagPr',
        'smartTagTypes',
        'webPublishing',
        'fileRecoveryPr',
        'webPublishObjects',
        'extLst',
      ]);
      const insertBeforeEl = Array.from(wbDoc.documentElement.children).find((el) =>
        afterCalcPr.has(el.localName),
      );
      if (insertBeforeEl) wbDoc.documentElement.insertBefore(calcPrEl, insertBeforeEl);
      else wbDoc.documentElement.appendChild(calcPrEl);
    }
    calcPrEl.setAttribute('fullCalcOnLoad', '1');
    zip.file(wbEntry.path, serializeXmlDoc(wbDoc));

    if (formulasChanged && calcChainEntry) {
      zip.remove(calcChainEntry.path);

      const relsEntry = resolveZipFile(zip, 'xl/_rels/workbook.xml.rels');
      if (relsEntry) {
        const relsDoc = parseXmlDoc(await relsEntry.file.async('string'));
        if (relsDoc) {
          let relChanged = false;
          for (const rel of getLocalElements(relsDoc, 'Relationship')) {
            const type = rel.getAttribute('Type') ?? '';
            const target = rel.getAttribute('Target') ?? '';
            if (type.endsWith('/calcChain') || /calcChain\.xml$/i.test(target)) {
              rel.parentNode?.removeChild(rel);
              relChanged = true;
            }
          }
          if (relChanged) {
            zip.file(relsEntry.path, serializeXmlDoc(relsDoc));
          }
        }
      }

      const ctEntry = resolveZipFile(zip, '[Content_Types].xml');
      if (ctEntry) {
        const ctDoc = parseXmlDoc(await ctEntry.file.async('string'));
        if (ctDoc) {
          let ctChanged = false;
          for (const ov of getLocalElements(ctDoc, 'Override')) {
            const partName = ov.getAttribute('PartName') ?? '';
            if (/^\/xl\/calcChain\.xml$/i.test(partName)) {
              ov.parentNode?.removeChild(ov);
              ctChanged = true;
            }
          }
          if (ctChanged) {
            zip.file(ctEntry.path, serializeXmlDoc(ctDoc));
          }
        }
      }
    }
  }

  // Keep REL_NS referenced for future rel operations if needed
  void REL_NS;

  const outBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  return {
    ok: true,
    bytes: outBytes,
    log,
    updatedSheets,
    recalculatedFormulas,
  };
}
