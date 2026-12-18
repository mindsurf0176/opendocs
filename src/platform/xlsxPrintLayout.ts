import { officeOptions, prepareSheetFonts, sheetFontStack } from './documentFonts';
import type { ViewportRange, Worksheet } from '@silurus/ooxml/xlsx';
import { parseRangeRef } from '../formats/spreadsheet';
import { readXlsxPrintSettings, type XlsxPrintSettings } from '../formats/xlsxInPlace';
import type { LayoutPageElement, OfficeLayout, PrintTextRun } from './officeLayout';
import { drawXlsxHeaderFooter, type XlsxPageFields } from './xlsxPrintHeaderFooter';

const ROWS = 1_048_576;
const COLS = 16_384;
const MAX_PAGES = 200;
const PT_PER_PX = 72 / 96;
const HEADER_WIDTH = 50;
const HEADER_HEIGHT = 22;

type Range = { first: number; last: number };
type Area = { rows: Range; cols: Range };
type Axis = { offset: (index: number) => number; limit: number };
type Geometry = { rows: Axis; cols: Axis };
type Paper = { widthPt: number; heightPt: number; left: number; right: number; top: number; bottom: number; header: number; footer: number };
interface Page {
  sheet: number;
  name: string;
  paper: Paper;
  scale: number;
  headerFooter?: NonNullable<XlsxPrintSettings['headerFooter']>;
  pageFields?: Pick<XlsxPageFields, 'first' | 'page'>;
  left: number;
  top: number;
  gridlines: boolean;
  rtl: boolean;
  tiles: { range: ViewportRange; x: number; y: number; width: number; height: number }[];
}

const mm = (value: number) => (value / 25.4) * 72;
const paperSizes: Record<string, [number, number]> = {
  1: [612, 792], 3: [792, 1224], 5: [612, 1008], 6: [396, 612], 7: [522, 756],
  8: [mm(297), mm(420)], 9: [mm(210), mm(297)], 11: [mm(148), mm(210)],
  12: [mm(250), mm(354)], 13: [mm(182), mm(257)], 66: [mm(420), mm(594)],
  70: [mm(105), mm(148)],
};
const flag = (value?: string) => value === '1' || value === 'true';

function number(value: string | undefined, fallback: number, min: number, max: number) {
  const n = Number(value);
  return Number.isFinite(n) && n >= min && n <= max ? n : fallback;
}

function measurePt(value?: string) {
  const m = value?.match(/^(\d+(?:\.\d+)?)\s*(mm|cm|in|pt|pc|pi)$/i);
  if (!m) return undefined;
  const units: Record<string, number> = { mm: mm(1), cm: mm(10), in: 72, pt: 1, pc: 12, pi: 12 };
  return number(m[1], 0, 0, 10_000) * units[m[2].toLowerCase()];
}

function getPaper(settings: XlsxPrintSettings): Paper {
  const { setup, margins } = settings;
  const width = measurePt(setup.paperWidth);
  const height = measurePt(setup.paperHeight);
  let [widthPt, heightPt] = width && height ? [width, height] : paperSizes[setup.paperSize] ?? paperSizes[9];
  if (setup.orientation === 'landscape' && widthPt < heightPt) [widthPt, heightPt] = [heightPt, widthPt];
  const paper = {
    widthPt, heightPt,
    left: number(margins.left, 0.7, 0, 100) * 72,
    right: number(margins.right, 0.7, 0, 100) * 72,
    top: number(margins.top, 0.75, 0, 100) * 72,
    bottom: number(margins.bottom, 0.75, 0, 100) * 72,
    header: number(margins.header, 0.3, 0, 100) * 72,
    footer: number(margins.footer, 0.3, 0, 100) * 72,
  };
  if (paper.left + paper.right >= paper.widthPt || paper.top + paper.bottom >= paper.heightPt) {
    throw new Error('Invalid XLSX paper margins');
  }
  return paper;
}

// Commas and exclamation marks inside quoted sheet names are not separators.
function localRefs(formula: string, name: string): string[] {
  return (formula.match(/(?:'[^']*(?:''[^']*)*'|[^,'])+/g) ?? []).flatMap((part) => {
    const value = part.trim().replace(/^=/, '');
    const bang = value.lastIndexOf('!');
    if (bang < 0) return [value];
    const sheet = value.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    return sheet === name ? [value.slice(bang + 1)] : [];
  });
}

function titleRanges(refs: string[]) {
  let rows: Range | undefined;
  let cols: Range | undefined;
  for (const ref of refs) {
    const row = /^\$?(\d+):\$?(\d+)$/.exec(ref);
    if (row && +row[1] >= 1 && +row[1] <= +row[2] && +row[2] <= ROWS) rows = { first: +row[1], last: +row[2] };
    const col = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i.exec(ref);
    const range = col && parseRangeRef(`${col[1]}1:${col[2]}1`);
    if (range && range.eCol < COLS) cols = { first: range.sCol + 1, last: range.eCol + 1 };
  }
  return { rows, cols };
}

function areaRanges(refs: string[]): Area[] {
  return refs.flatMap((ref) => {
    const range = parseRangeRef(ref.includes(':') ? ref : `${ref}:${ref}`);
    if (!range || range.sRow < 0 || range.eRow >= ROWS || range.sCol < 0 || range.eCol >= COLS) return [];
    return [{ rows: { first: range.sRow + 1, last: range.eRow + 1 }, cols: { first: range.sCol + 1, last: range.eCol + 1 } }];
  });
}

export function sheetGeometry(ws: Worksheet, ctx: CanvasRenderingContext2D): Geometry {
  const family = (ws.defaultFontFamily || 'Calibri').replace(/["\\\n\r]/g, '');
  const fontSize = ws.defaultFontSize || 11;
  // Match the headless renderer's digit-width conversion and local font fallback.
  ctx.font = `${ws.defaultFontItalic ? 'italic ' : ''}${ws.defaultFontBold ? 'bold ' : ''}${fontSize}pt ${sheetFontStack(family)}`;
  const mdw = ws.defaultFontFamily && ws.defaultFontSize
    ? Math.round(Math.max(...Array.from('0123456789', (digit) => ctx.measureText(digit).width))) || 8
    : 8;
  const colPx = (width: number) => Math.floor((256 * width + Math.floor(128 / mdw)) * mdw / 256);
  const defaultCol = ws.baseColWidth !== undefined
    ? Math.ceil(Math.round(ws.baseColWidth * mdw + 5) / 8) * 8
    : colPx(ws.defaultColWidthIsUi ? Math.floor((ws.defaultColWidth * mdw + 5) * 256 / mdw) / 256 : ws.defaultColWidth);
  const widths = new Float64Array(COLS + 1).fill(defaultCol);
  for (const { min, max, width } of ws.colWidthRanges ?? []) {
    widths.fill(colPx(width), Math.max(1, min), Math.min(COLS, max) + 1);
  }
  const cols = new Float64Array(COLS + 1);
  for (let i = 1; i <= COLS; i++) cols[i] = cols[i - 1] + (ws.colHidden?.[i] ? 0 : i in ws.colWidths ? colPx(ws.colWidths[i]) : widths[i]);
  const defaultRow = Math.round(ws.defaultRowHeight / PT_PER_PX);
  const heights = { ...ws.rowHeights };
  for (const row of ws.rows) if (row.hidden) heights[row.index] = 0;
  const customRows: { row: number; cumulative: number }[] = [];
  let delta = 0;
  for (const [key, value] of Object.entries(heights)) {
    const row = Number(key);
    if (!Number.isInteger(row) || row < 1 || row > ROWS) continue;
    delta += Math.round(value / PT_PER_PX) - defaultRow;
    customRows.push({ row, cumulative: delta });
  }
  return {
    rows: {
      limit: ROWS,
      offset: (index) => {
        let low = 0;
        let high = customRows.length;
        while (low < high) {
          const mid = (low + high) >>> 1;
          if (customRows[mid].row <= index) low = mid + 1;
          else high = mid;
        }
        return index * defaultRow + (customRows[low - 1]?.cumulative ?? 0);
      },
    },
    cols: { limit: COLS, offset: (index) => cols[index] },
  };
}

function size(axis: Axis, range: Range) {
  return axis.offset(range.last) - axis.offset(range.first - 1);
}

// Largest cell boundary within the available length, including hidden zero-size bands.
function endWithin(axis: Axis, start: number, end: number, length: number) {
  let low = start - 1;
  let high = end;
  while (low < high) {
    const mid = Math.ceil((low + high) / 2);
    if (axis.offset(mid) - axis.offset(start - 1) <= length + 1e-6) low = mid;
    else high = mid - 1;
  }
  return low;
}

function drawingEnd(axis: Axis, from: number, fromOff: number, to: number, toOff: number, ext?: number) {
  const limit = axis.limit;
  const endPx = ext === undefined
    ? axis.offset(Math.min(limit, Math.max(0, to))) + toOff / 9525
    : axis.offset(Math.min(limit, Math.max(0, from))) + (fromOff + ext) / 9525;
  const boundary = endWithin(axis, 1, limit, endPx);
  return Math.min(limit, boundary + (axis.offset(boundary) < endPx ? 1 : 0));
}

function usedArea(ws: Worksheet, geo: Geometry): Area | undefined {
  let lastRow = 0;
  let lastCol = 0;
  for (const row of ws.rows) {
    for (const cell of row.cells) {
      if (cell.value.type === 'empty' && !cell.formula && !cell.styleIndex) continue;
      lastRow = Math.max(lastRow, row.index);
      lastCol = Math.max(lastCol, cell.col);
    }
  }
  for (const merge of ws.mergeCells) {
    lastRow = Math.max(lastRow, merge.bottom);
    lastCol = Math.max(lastCol, merge.right);
  }
  for (const { range } of ws.tables ?? []) {
    lastRow = Math.max(lastRow, range.bottom);
    lastCol = Math.max(lastCol, range.right);
  }
  for (const item of [...ws.charts, ...ws.images, ...(ws.shapeGroups ?? [])]) {
    const ext = 'anchorTag' in item && item.anchorTag === 'oneCellAnchor' ? item : undefined;
    lastRow = Math.max(lastRow, drawingEnd(geo.rows, item.fromRow, item.fromRowOff, item.toRow, item.toRowOff, ext?.anchorExtCy));
    lastCol = Math.max(lastCol, drawingEnd(geo.cols, item.fromCol, item.fromColOff, item.toCol, item.toColOff, ext?.anchorExtCx));
  }
  return lastRow > 0 && lastCol > 0
    ? { rows: { first: 1, last: Math.min(ROWS, lastRow) }, cols: { first: 1, last: Math.min(COLS, lastCol) } }
    : undefined;
}

function bands(axis: Axis, range: Range, title: Range | undefined, breaks: number[], capacity: number): Range[][] {
  const edges = [...new Set(breaks.filter((index) => index >= range.first && index < range.last))].sort((a, b) => a - b);
  edges.push(range.last);
  const pages: Range[][] = [];
  let first = range.first;
  for (const edge of edges) {
    while (first <= edge) {
      const prefix = title && title.first < first ? { first: title.first, last: Math.min(title.last, first - 1) } : undefined;
      const available = capacity - (prefix ? size(axis, prefix) : 0);
      const last = Math.max(first, endWithin(axis, first, edge, Math.max(0, available)));
      const body = { first, last };
      if (size(axis, body) > 0) pages.push(prefix && size(axis, prefix) > 0 ? [prefix, body] : [body]);
      if (pages.length > MAX_PAGES) return pages;
      first = last + 1;
    }
  }
  return pages;
}

function planArea(area: Area, ws: Worksheet, sheet: number, geo: Geometry, settings: XlsxPrintSettings, paper: Paper, title: ReturnType<typeof titleRanges>): Page[] {
  const width = paper.widthPt - paper.left - paper.right;
  const height = paper.heightPt - paper.top - paper.bottom;
  const getBands = (scale: number) => ({
    rows: bands(geo.rows, area.rows, title.rows, settings.fitToPage ? [] : settings.rowBreaks, height / scale),
    cols: bands(geo.cols, area.cols, title.cols, settings.fitToPage ? [] : settings.colBreaks, width / scale),
  });
  let scale = PT_PER_PX * number(settings.setup.scale, 100, 10, 400) / 100;
  if (settings.fitToPage) {
    const wide = number(settings.setup.fitToWidth, 1, 0, MAX_PAGES);
    const tall = number(settings.setup.fitToHeight, 1, 0, MAX_PAGES);
    const fits = (value: number) => {
      const result = getBands(value);
      return (!wide || result.cols.length <= wide) && (!tall || result.rows.length <= tall);
    };
    let min = PT_PER_PX / 100;
    let max = PT_PER_PX;
    for (let i = 0; i < 16; i++) {
      const mid = (min + max) / 2;
      if (fits(mid)) min = mid;
      else max = mid;
    }
    scale = fits(PT_PER_PX) ? PT_PER_PX : min;
  }
  const ranges = getBands(scale);
  if (ranges.rows.length * ranges.cols.length > MAX_PAGES) throw new Error('XLSX print page limit exceeded');
  const pages: Page[] = [];
  const addPage = (rows: Range[], cols: Range[]) => {
    const rtl = Boolean(ws.rightToLeft);
    const contentWidth = cols.reduce((total, col) => total + size(geo.cols, col), 0);
    const contentHeight = rows.reduce((total, row) => total + size(geo.rows, row), 0);
    // Keep even an oversized, indivisible cell inside the printable area.
    const pageScale = Math.min(scale, width / contentWidth, height / contentHeight);
    let y = 0;
    const tiles: Page['tiles'] = [];
    for (const row of rows) {
      const tileHeight = size(geo.rows, row);
      let x = 0;
      for (const col of rtl ? [...cols].reverse() : cols) {
        const tileWidth = size(geo.cols, col);
        tiles.push({ range: { row: row.first, col: col.first, rows: row.last - row.first + 1, cols: col.last - col.first + 1 }, x, y, width: tileWidth, height: tileHeight });
        x += tileWidth;
      }
      y += tileHeight;
    }
    pages.push({
      sheet, name: ws.name, paper, scale: pageScale, rtl, tiles,
      left: paper.left + (flag(settings.options.horizontalCentered) ? (width - contentWidth * pageScale) / 2 : rtl ? width - contentWidth * pageScale : 0),
      top: paper.top + (flag(settings.options.verticalCentered) ? (height - contentHeight * pageScale) / 2 : 0),
      gridlines: flag(settings.options.gridLines),
    });
  };
  if (settings.setup.pageOrder === 'overThenDown') {
    for (const row of ranges.rows) for (const col of ranges.cols) addPage(row, col);
  } else {
    for (const col of ranges.cols) for (const row of ranges.rows) addPage(row, col);
  }
  return pages;
}

/** Print and locked saves must agree on the exact page breaks, titles and scale. */
export function planWorksheetPages(sheet: Worksheet, index: number, geo: Geometry, opts: XlsxPrintSettings) {
  if (opts.skip || sheet.isChartSheet || sheet.isDialogSheet) return [];
  const explicit = areaRanges(localRefs(opts.area, sheet.name));
  if (opts.area && !explicit.length) throw new Error('Unsupported XLSX print area');
  const used = explicit.length ? undefined : usedArea(sheet, geo);
  const areas = explicit.length ? explicit : used ? [used] : [];
  const titles = titleRanges(localRefs(opts.titles, sheet.name));
  const paper = getPaper(opts);
  const firstNumber = flag(opts.setup.useFirstPageNumber) ? number(opts.setup.firstPageNumber, 1, 1, 32_767) : 1;
  const pages: Page[] = [];
  for (const area of areas) {
    for (const page of planArea(area, sheet, index, geo, opts, paper, titles)) {
      if (opts.headerFooter) {
        page.headerFooter = opts.headerFooter;
        page.pageFields = { first: pages.length === 0, page: firstNumber + pages.length };
      }
      pages.push(page);
      if (pages.length > MAX_PAGES) throw new Error('XLSX print page limit exceeded');
    }
  }
  return pages;
}

export async function loadSpreadsheetPrintLayout(format: 'xlsx' | 'ods', bytes: Uint8Array, activeName: string | undefined, allSheets: boolean, signal?: AbortSignal, fileName = '', now = new Date()): Promise<OfficeLayout> {
  const { XlsxWorkbook, fontResolver } = await import('@silurus/ooxml/xlsx');
  const ods = format === 'ods' ? (await import('@silurus/ooxml-opendocument/ods')).ods : undefined;
  signal?.throwIfAborted();
  const book = await XlsxWorkbook.load(Uint8Array.from(bytes).buffer, { ods, ...officeOptions(fontResolver) });
  const tileCanvas = document.createElement('canvas');
  const destroy = () => { book.destroy(); tileCanvas.width = tileCanvas.height = 0; };
  try {
    signal?.throwIfAborted();
    const visible = book.sheetNames.flatMap((name, index) => book.isHidden(index) ? [] : [{ name, index }]);
    const selected = allSheets ? visible : [visible.find(({ name }) => name === activeName) ?? visible[0]].filter(Boolean);
    const names = selected.map(({ name }) => name);
    const settings = format === 'ods'
      ? await (await import('./odsPrintSettings')).readOdsPrintSettings(bytes, names, signal)
      : await readXlsxPrintSettings(bytes, names, signal);
    const ctx = tileCanvas.getContext('2d');
    if (!ctx) throw new Error('XLSX print canvas unavailable');
    const pages: Page[] = [];
    const hiddenRows = new Map<number, Set<number>>();
    const sheetPageCounts = new Map<number, number>();
    const sheetInfos = new Map<number, { ws: Worksheet; geo: Geometry }>();
    const date = now.toLocaleDateString();
    const time = now.toLocaleTimeString();
    const baseName = fileName.split(/[/\\]/).at(-1) ?? '';
    let renderedIndex = -1;
    let runs: PrintTextRun[] = [];
    for (const { name, index } of selected) {
      signal?.throwIfAborted();
      const opts = settings.get(name);
      if (opts?.skip) continue;
      const sheet = await book.getWorksheet(index);
      if (sheet.isChartSheet || sheet.isDialogSheet) continue;
      if (!opts || sheet.parseError) throw new Error('XLSX print sheet unavailable');
      await prepareSheetFonts([sheet.defaultFontFamily]);
      const geo = sheetGeometry(sheet, ctx);
      sheetInfos.set(index, { ws: sheet, geo });
      const sheetPages = planWorksheetPages(sheet, index, geo, opts);
      pages.push(...sheetPages);
      if (pages.length > MAX_PAGES) throw new Error('XLSX print page limit exceeded');
      hiddenRows.set(index, new Set(sheet.rows.flatMap((row) => row.hidden ? [row.index] : [])));
      sheetPageCounts.set(index, sheetPages.length);
    }
    return {
      count: pages.length,
      hasMissingParts: () => book.partFailures.length > 0,
      pageSize: (index) => pages[index].paper,
      aspectRatio: (index) => pages[index].paper.widthPt / pages[index].paper.heightPt,
      sheetName: (index) => pages[index].name,
      pageLabel: (index) => `${pages[index].name} · ${index + 1}쪽`,
      textRuns: (index) => index === renderedIndex ? runs : [],
      pageElements(index): LayoutPageElement[] {
        const page = pages[index];
        const info = sheetInfos.get(page.sheet);
        if (!page || !info) return [];
        const { ws, geo } = info;
        const elements: LayoutPageElement[] = [];
        const mapRange = (top: number, left: number, bottom: number, right: number, kind: LayoutPageElement['kind'], id: string) => {
          for (const tile of page.tiles) {
            const tBottom = tile.range.row + tile.range.rows - 1;
            const tRight = tile.range.col + tile.range.cols - 1;
            const r1 = Math.max(top, tile.range.row);
            const r2 = Math.min(bottom, tBottom);
            const c1 = Math.max(left, tile.range.col);
            const c2 = Math.min(right, tRight);
            if (r2 < r1 || c2 < c1) continue;
            const xStart = geo.cols.offset(c1 - 1) - geo.cols.offset(tile.range.col - 1);
            const xEnd = geo.cols.offset(c2) - geo.cols.offset(tile.range.col - 1);
            const yStart = geo.rows.offset(r1 - 1) - geo.rows.offset(tile.range.row - 1);
            const yEnd = geo.rows.offset(r2) - geo.rows.offset(tile.range.row - 1);
            const drawX = page.rtl ? tile.width - xEnd : xStart;
            elements.push({
              kind,
              id,
              row: r1 - 1,
              col: c1 - 1,
              x: page.left + (tile.x + drawX) * page.scale,
              y: page.top + (tile.y + yStart) * page.scale,
              width: Math.max(0, xEnd - xStart) * page.scale,
              height: Math.max(0, yEnd - yStart) * page.scale,
            });
          }
        };
        for (const t of ws.tables ?? []) {
          mapRange(t.range.top, t.range.left, t.range.bottom, t.range.right, 'table', `${ws.name}:${t.styleName}:${t.range.top}:${t.range.left}`);
        }
        for (const m of ws.mergeCells) {
          mapRange(m.top, m.left, m.bottom, m.right, 'table-cell', `${ws.name}:merge:${m.top}:${m.left}:${m.bottom}:${m.right}`);
        }
        const addDrawings = (items: ReadonlyArray<{ fromCol: number; fromColOff: number; fromRow: number; fromRowOff: number; toCol: number; toColOff: number; toRow: number; toRowOff: number; anchorTag?: string; anchorExtCx?: number; anchorExtCy?: number }>, kind: LayoutPageElement['kind'], prefix: string) => {
          items.forEach((item, idx) => {
            const x1 = geo.cols.offset(Math.max(0, item.fromCol)) + item.fromColOff / 9525;
            const y1 = geo.rows.offset(Math.max(0, item.fromRow)) + item.fromRowOff / 9525;
            const ext = item.anchorTag === 'oneCellAnchor';
            const x2 = ext ? x1 + (item.anchorExtCx ?? 0) / 9525 : geo.cols.offset(Math.max(0, item.toCol)) + item.toColOff / 9525;
            const y2 = ext ? y1 + (item.anchorExtCy ?? 0) / 9525 : geo.rows.offset(Math.max(0, item.toRow)) + item.toRowOff / 9525;
            for (const tile of page.tiles) {
              const tLeft = geo.cols.offset(tile.range.col - 1);
              const tTop = geo.rows.offset(tile.range.row - 1);
              const sx = Math.max(0, x1 - tLeft);
              const sy = Math.max(0, y1 - tTop);
              const ex = Math.min(tile.width, x2 - tLeft);
              const ey = Math.min(tile.height, y2 - tTop);
              if (ex <= sx || ey <= sy) continue;
              elements.push({
                kind,
                id: `${ws.name}:${prefix}:${idx}`,
                x: page.left + (tile.x + (page.rtl ? tile.width - ex : sx)) * page.scale,
                y: page.top + (tile.y + sy) * page.scale,
                width: (ex - sx) * page.scale,
                height: (ey - sy) * page.scale,
              });
            }
          });
        };
        addDrawings(ws.images, 'image', 'img');
        addDrawings(ws.charts, 'chart', 'chart');
        addDrawings(ws.shapeGroups ?? [], 'shape', 'shape');
        return elements;
      },
      async render(canvas, index, width, dpr) {
        const page = pages[index];
        renderedIndex = -1;
        runs = [];
        const pageRuns: PrintTextRun[] = [];
        const pixelsPerPt = width * dpr / page.paper.widthPt;
        canvas.width = Math.round(page.paper.widthPt * pixelsPerPt);
        canvas.height = Math.round(page.paper.heightPt * pixelsPerPt);
        const out = canvas.getContext('2d');
        if (!out) throw new Error('XLSX print canvas unavailable');
        out.fillStyle = '#fff';
        out.fillRect(0, 0, canvas.width, canvas.height);
        const ws = await book.getWorksheet(page.sheet);
        ws.showGridlines = page.gridlines;
        if (page.headerFooter && page.pageFields) {
          pageRuns.push(...drawXlsxHeaderFooter(out, page.headerFooter, page.paper, {
            ...page.pageFields, pages: sheetPageCounts.get(page.sheet) ?? 1, sheet: page.name, fileName: baseName, date, time,
          }, pixelsPerPt, page.scale / PT_PER_PX));
        }
        let textCharacters = 0;
        const hidden = hiddenRows.get(page.sheet);
        for (const tile of page.tiles) {
          signal?.throwIfAborted();
          const drawScale = page.scale * pixelsPerPt;
          const w = tile.width + HEADER_WIDTH;
          const h = tile.height + HEADER_HEIGHT;
          const tileDpr = Math.min(drawScale, 4096 / w, 4096 / h, Math.sqrt(5_000_000 / w / h));
          await book.renderViewport(tileCanvas, page.sheet, tile.range, {
            width: w, height: h, dpr: tileDpr, cellScale: 1, freezeRows: 0, freezeCols: 0,
            onTextRun: ({ text, x, y, width, height, row, col }) => {
              if (!text.trim() || pageRuns.length >= 10_000 || textCharacters + text.length > 250_000
                || row < tile.range.row || row >= tile.range.row + tile.range.rows || hidden?.has(row)
                || col < tile.range.col || col >= tile.range.col + tile.range.cols || ws.colHidden?.[col]) return;
              const left = page.rtl ? x : x - HEADER_WIDTH;
              const top = y - HEADER_HEIGHT;
              const startX = Math.max(0, left);
              const startY = Math.max(0, top);
              const endX = Math.min(tile.width, left + width);
              const endY = Math.min(tile.height, top + height);
              if (!(endX > startX && endY > startY)) return;
              textCharacters += text.length;
              pageRuns.push({ text, sheetCell: { sheet: page.name, row: row - 1, col: col - 1 },
                x: page.left + (tile.x + startX) * page.scale,
                y: page.top + (tile.y + startY) * page.scale,
                width: (endX - startX) * page.scale,
                height: (endY - startY) * page.scale,
              });
            },
          });
          signal?.throwIfAborted();
          const sx = tileCanvas.width / w;
          const sy = tileCanvas.height / h;
          out.drawImage(tileCanvas, page.rtl ? 0 : HEADER_WIDTH * sx, HEADER_HEIGHT * sy, tile.width * sx, tile.height * sy,
            page.left * pixelsPerPt + tile.x * drawScale, page.top * pixelsPerPt + tile.y * drawScale,
            tile.width * drawScale, tile.height * drawScale);
        }
        runs = pageRuns.sort((a, b) => a.y - b.y || (page.rtl ? b.x - a.x : a.x - b.x));
        renderedIndex = index;
      },
      destroy,
    };
  } catch (error) {
    destroy();
    throw error;
  }
}
