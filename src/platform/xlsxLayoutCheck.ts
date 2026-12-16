import { officeOptions, prepareSheetFonts, sheetFontStack } from './documentFonts';
import type { NodeCanvasFactory } from '@silurus/ooxml/node';
import type { Worksheet, XlsxWorkbook, XlsxTextRunInfo } from '@silurus/ooxml/xlsx';
import ExcelJS from 'exceljs';
import { colIndexToLetter, detectCellNumberFormat, formatCellDisplay } from '../formats/spreadsheet';
import { planWorksheetPages, sheetGeometry } from './xlsxPrintLayout';
import { readXlsxPrintSettings, type CellFitTarget } from '../formats/xlsxInPlace';

interface Book {
  names: readonly string[];
  hidden: boolean[];
  sheet: (index: number) => Promise<Worksheet>;
  renderer?: XlsxWorkbook;
}

async function openBook(bytes: Uint8Array, factory?: NodeCanvasFactory): Promise<Book> {
  if ((import.meta.env.SSR || import.meta.env.MODE === 'test') && factory) {
    const { materializeXlsxWorkbook } = await (await import('./formLayout')).loadNodeOffice();
    const source = await materializeXlsxWorkbook(Uint8Array.from(bytes), { factory });
    const meta = source.workbookIndex.workbook.sheets;
    return {
      names: meta.map(m => m.name), hidden: meta.map(m => Boolean(m.visibility)),
      sheet: async index => source.worksheets[index],
    };
  }
  const { XlsxWorkbook, fontResolver } = await import('@silurus/ooxml/xlsx');
  const renderer = await XlsxWorkbook.load(Uint8Array.from(bytes).buffer, officeOptions(fontResolver));
  return {
    renderer, names: renderer.sheetNames, hidden: renderer.sheetNames.map((_, i) => renderer.isHidden(i)),
    sheet: index => renderer.getWorksheet(index),
  };
}

const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);

type Cell = Worksheet['rows'][number]['cells'][number];
type Page = ReturnType<typeof planWorksheetPages>[number];
type Geometry = ReturnType<typeof sheetGeometry>;
const address = (cell: Cell) => `${colIndexToLetter(cell.col - 1)}${cell.row}`;

function fixedGeometry({ rows, ...sheet }: Worksheet) {
  return [sheet, rows.filter(row => row.hidden).map(row => row.index)];
}

// The last tile may gain a previously blank cell without moving any of the
// surrounding cells. A new page, tile origin, scale or break is not equivalent.
function pageGeometry(pages: Page[]) {
  return pages.map(({ tiles, ...page }) => ({
    ...page, tiles: tiles.map(({ x, y, range }) => [x, y, range.row, range.col]),
  }));
}

function changedCells(before: Worksheet, after: Worksheet, fitted: CellFitTarget[]) {
  const cells = new Map<string, Cell>();
  for (const row of before.rows) for (const cell of row.cells) cells.set(address(cell), cell);
  const allowed = new Map(fitted.filter(t => t.sheet === after.name).map(t => [t.ref, t.style]));
  const changed = new Map<string, { cell: Cell; old?: Cell }>();
  for (const row of after.rows) {
    for (const cell of row.cells) {
      const key = address(cell);
      const old = cells.get(key);
      if ((allowed.get(key) ?? old?.styleIndex ?? 0) !== (cell.styleIndex ?? 0)) return null;
      if (!same(old, cell)) changed.set(key, { cell, old });
      cells.delete(key);
    }
  }
  for (const [key, cell] of cells) {
    if (cell.styleIndex) return null;
    changed.set(key, { cell: { row: cell.row, col: cell.col, value: { type: 'empty' } }, old: cell });
  }
  return changed;
}

function bounds(ws: Worksheet, geo: Geometry, { row, col }: Cell) {
  const merge = ws.mergeCells.find(m => m.top === row && m.left === col);
  const x = geo.cols.offset(col - 1);
  const y = geo.rows.offset(row - 1);
  return { x, y, width: geo.cols.offset(merge?.right ?? col) - x, height: geo.rows.offset(merge?.bottom ?? row) - y };
}

// On Node, Silurus exposes the worksheet but not its browser viewport. Use the
// original grid and the same Canvas text metrics, including rich-text fonts.
function cellText(cell: Cell, format: string) {
  const v = cell.value;
  switch (v.type) {
    case 'text': return v.text;
    case 'number': {
      // Keep quoted units in place (e.g. #,##0"원"). Substituting a currency
      // glyph changes the measured width even for an unchanged digit count.
      const pattern = format?.split(';')[0].match(/^(?:"([^"]*)")?(#,##)?0(?:\.(0+))?(?:"([^"]*)")?$/);
      if (!pattern) return formatCellDisplay(String(v.number), detectCellNumberFormat(format));
      const precision = pattern[3]?.length ?? 0;
      const value = v.number.toLocaleString('en-US', {
        useGrouping: !!pattern[2], minimumFractionDigits: precision, maximumFractionDigits: precision,
      });
      return (pattern[1] ?? '') + value + (pattern[4] ?? '');
    }
    case 'bool': return v.bool ? 'TRUE' : 'FALSE';
    case 'error': return v.error;
    case 'empty': return '';
    default: throw new Error('문자열 셀을 읽지 못했습니다.');
  }
}

function fits(ctx: CanvasRenderingContext2D, ws: Worksheet, cell: Cell, style: ExcelJS.Cell,
  box: { width: number; height: number }, text: string) {
  if (!text || !box.width || !box.height) return true;
  if (cell.value.type === 'number' && /^#+$/.test(text)) return false;
  const align = style.alignment ?? {};
  const font = style.font ?? {};
  const runs = cell.value.type === 'text' && cell.value.runs?.length ? cell.value.runs : [{ text, font: undefined }];
  let width = 0, height = 0, lineHeight = 0;
  let needsShrink = false;
  for (const run of runs) {
    const face = { ...font, ...run.font };
    const family = (face.name || ws.defaultFontFamily || 'Calibri').replace(/["\\\n\r]/g, '');
    const px = Math.round((face.size || ws.defaultFontSize || 11) / 0.75);
    ctx.font = `${face.italic ? 'italic ' : ''}${face.bold ? 'bold ' : ''}${px}px ${sheetFontStack(family)}`;
    const available = box.width - 6 - (align.indent ?? 0) * ctx.measureText('   ').width;
    const size = px * 1.2;
    for (const word of run.text.split(align.wrapText ? /(\n|[^\S\n]+)/ : /(\n)/)) {
      if (!word) continue;
      const w = ctx.measureText(word).width;
      if (word === '\n' || (align.wrapText && width && width + w > available + 1)) {
        height += lineHeight || size;
        width = 0;
        lineHeight = 0;
        if (!word.trim()) continue;
      }
      width += w;
      lineHeight = Math.max(lineHeight, size);
      if (width > available + 1) {
        const scale = available / width;
        if (align.wrapText || /[\n\r\t]/.test(text) || scale < 0.8 || px * 0.75 * scale < 7.5) return false;
        needsShrink = !align.shrinkToFit;
      }
    }
  }
  if (align.textRotation) return false;
  if (height + (lineHeight || (text.endsWith('\n') ? 16 : 0)) > box.height + 1) return false;
  return needsShrink ? 'shrink' : true;
}

// A cell-wide shrink would change existing characters. Limit new shrink flags
// to fully replaced plain labels or previously empty cells. Formulas, rich
// strings, merged areas and partially edited labels keep their source styling.
function canShrink(cell: Cell, old: Cell | undefined, style: ExcelJS.Cell) {
  if (cell.formula || old?.formula || style.isMerged || cell.value.type !== 'text' || cell.value.runs?.length) return false;
  const align = style.alignment;
  if (align?.horizontal && !['left', 'right', 'center'].includes(align.horizontal)) return false;
  if (!old || old.value.type === 'empty') return true;
  const prior = old.value;
  return prior.type === 'text' && !prior.runs?.length && ![...cell.value.text].some(c => c.trim() && prior.text.includes(c));
}

async function compareTiles(a: XlsxWorkbook, b: XlsxWorkbook, index: number, pages: Page[], updated: Page[],
  changed: ReadonlyMap<string, unknown>, display: Map<string, XlsxTextRunInfo>) {
  const source = document.createElement('canvas'), saved = document.createElement('canvas');
  for (const [p, page] of pages.entries()) {
    for (const [t, left] of page.tiles.entries()) {
      const right = updated[p].tiles[t];
      const range = { ...left.range, rows: Math.max(left.range.rows, right.range.rows), cols: Math.max(left.range.cols, right.range.cols) };
      const width = Math.max(left.width, right.width) + 50;
      const height = Math.max(left.height, right.height) + 22;
      const dpr = Math.min(1, 4096 / width, 4096 / height, Math.sqrt(5_000_000 / width / height));
      const paint = async (book: XlsxWorkbook, canvas: HTMLCanvasElement) => {
        const runs: XlsxTextRunInfo[] = [];
        await book.renderViewport(canvas, index, range, {
          width, height, dpr, cellScale: 1, freezeRows: 0, freezeCols: 0, onTextRun: r => runs.push(r),
        });
        if (book.partFailures.length) throw new Error('시트를 그리지 못했습니다.');
        return runs;
      };
      const before = await paint(a, source), after = await paint(b, saved);
      const unedited = (r: XlsxTextRunInfo) => !changed.has(r.cellRef);
      if (!same(before.filter(unedited), after.filter(unedited))) return '수정하지 않은 셀의 표시나 위치가 달라집니다.';
      const boxes = new Map<string, number[]>();
      for (const r of [...before, ...after]) {
        if (unedited(r)) continue;
        const rect = [r.x, r.y, r.width, r.height];
        if (boxes.has(r.cellRef) && !same(boxes.get(r.cellRef), rect)) return `${r.cellRef} 셀의 위치나 크기가 달라집니다.`;
        boxes.set(r.cellRef, rect);
      }
      for (const r of after) if (!unedited(r)) display.set(r.cellRef, r);
      const pixels = (canvas: HTMLCanvasElement) => {
        const ctx = canvas.getContext('2d')!;
        ctx.resetTransform();
        for (const [x, y, w, h] of boxes.values()) {
          ctx.clearRect(Math.floor(x * dpr), Math.floor(y * dpr), Math.ceil(w * dpr) + 1, Math.ceil(h * dpr) + 1);
        }
        return new Uint32Array(ctx.getImageData(0, 0, canvas.width, canvas.height).data.buffer);
      };
      const src = pixels(source), dst = pixels(saved);
      if (src.length !== dst.length || src.some((pixel, i) => pixel !== dst[i])) return `${p + 1}쪽에서 수정하지 않은 영역이 달라집니다.`;
    }
  }
  return null;
}

export async function compareSpreadsheetLayout(original: Uint8Array, edited: Uint8Array, factory?: NodeCanvasFactory,
  candidates?: CellFitTarget[], fitted: CellFitTarget[] = []) {
  const a = await openBook(original, factory);
  let b: Book | undefined;
  try {
    b = await openBook(edited, factory);
    if (!a.names.length || !same(a.names, b.names) || !same(a.hidden, b.hidden)) return '시트 이름이나 순서, 숨김 상태가 달라집니다.';
    const left = await readXlsxPrintSettings(original, a.names);
    const right = await readXlsxPrintSettings(edited, b.names);
    const canvas = factory ? factory.createCanvas(1, 1) : document.createElement('canvas');
    const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
    let overflow: string | null = null;
    const styles = new ExcelJS.Workbook();
    await styles.xlsx.load(edited as unknown as Parameters<typeof styles.xlsx.load>[0]);
    for (const [index, name] of a.names.entries()) {
      const opts = left.get(name);
      if (!opts || !same(opts, right.get(name))) return `${name} 시트의 인쇄 설정이 달라집니다.`;
      const before = await a.sheet(index);
      const after = await b.sheet(index);
      if (before.parseError || after.parseError) throw new Error(`${name} 시트를 읽지 못했습니다.`);
      if (!same(fixedGeometry(before), fixedGeometry(after))) return `${name} 시트의 행, 열, 표 또는 개체의 배치가 달라집니다.`;
      const changed = changedCells(before, after, fitted);
      if (!changed) return `${name} 시트의 셀 서식이 달라집니다.`;
      if (!changed.size) continue;
      const sheet = styles.getWorksheet(name)!;
      const families = [before.defaultFontFamily, after.defaultFontFamily];
      for (const [key, { cell }] of changed) {
        families.push(sheet.getCell(key).font?.name);
        if (cell.value.type === 'text') for (const run of cell.value.runs ?? []) families.push(run.font?.name ?? undefined);
      }
      await prepareSheetFonts(families);
      const oldGeo = sheetGeometry(before, ctx), geo = sheetGeometry(after, ctx);
      const pages = planWorksheetPages(before, index, oldGeo, opts), updated = planWorksheetPages(after, index, geo, opts);
      if (!same(pageGeometry(pages), pageGeometry(updated))) return `${name} 시트의 쪽 수나 인쇄 위치가 달라집니다.`;
      const display = new Map<string, XlsxTextRunInfo>();
      const tileIssue = a.renderer && b.renderer && !a.hidden[index]
        ? await compareTiles(a.renderer, b.renderer, index, pages, updated, changed, display) : null;
      for (const [key, { cell, old }] of changed) {
        const rendered = display.get(key);
        const box = bounds(after, geo, cell);
        if (!same(bounds(before, oldGeo, cell), box)) return `${name}!${key} 셀의 위치 또는 크기가 달라집니다.`;
        const style = sheet.getCell(key);
        const text = rendered?.text ?? cellText(cell, style.numFmt);
        const fit = fits(ctx, after, cell, style, rendered ?? box, text);
        if (fit !== true) {
          const issue = `${name}!${key}의 내용이 원래 칸을 벗어나거나 잘립니다. 내용을 줄여 주세요.`;
          if (fit !== 'shrink' || !candidates || !canShrink(cell, old, style)) return issue;
          candidates.push({ sheet: name, ref: key, style: cell.styleIndex ?? 0 });
          overflow ??= issue;
        }
      }
      if (tileIssue && !overflow) return `${name} 시트 · ${tileIssue}`;
    }
    return overflow;
  } finally {
    a.renderer?.destroy();
    b?.renderer?.destroy();
  }
}
