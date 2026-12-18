import { comparePageDetails, runWarnings, type LayoutDiffDetail } from './layoutSignals';
import type { ApplicationOutput } from './originalRender';
import type { OpenDocument } from '../types/document';
import type { LayoutPageElement, OfficeLayout, PrintTextRun } from './officeLayout';
import { currentPrintSource, getOriginalPrintSource, openPrintLayout } from './printExport';

type Size = ReturnType<OfficeLayout['pageSize']>;
export interface ChangeArea {
  left: number; top: number; right: number; bottom: number;
  pixels: number;
}
export interface ComparedPage {
  index: number;
  scale: number;
  before?: ImageData;
  after?: ImageData;
  difference?: ImageData;
  areas: ChangeArea[];
  beforeSize?: Size;
  afterSize?: Size;
  changedPixels: number;
  sizeChanged: boolean;
  warnings?: string[];
  details?: LayoutDiffDetail[];
}

export function comparisonGrid(a: Size, b: Size) {
  for (const { widthPt, heightPt } of [a, b]) {
    if (!(widthPt > 0 && heightPt > 0 && widthPt <= 16384 && heightPt <= 16384))
      throw Error('용지 크기를 확인할 수 없습니다.');
  }
  // One physical scale. Do not stretch different paper sizes to look alike.
  const w = Math.max(a.widthPt, b.widthPt);
  const h = Math.max(a.heightPt, b.heightPt);
  const scale = Math.min(2, 2048 / Math.max(w, h), Math.sqrt(1_800_000 / (w * h)));
  const width = Math.ceil(w * scale);
  const height = Math.ceil(h * scale);
  if (Math.min(a.widthPt, b.widthPt, a.heightPt, b.heightPt) * scale < 1)
    throw Error('비교할 수 없는 용지 비율입니다.');
  return { width, height, scale };
}

export function markDifferences(a: Uint8ClampedArray, b: Uint8ClampedArray, output?: Uint8ClampedArray) {
  if (a.length !== b.length || (output && a.length !== output.length) || a.length % 4) throw Error('비교할 이미지 크기가 다릅니다.');
  let count = 0;
  for (let i = 0; i < a.length; i += 4) {
    if (a[i] !== b[i] || a[i + 1] !== b[i + 1] || a[i + 2] !== b[i + 2]) {
      count++;
      if (!output) continue;
      output[i] = 216;
      output[i + 1] = 23;
      output[i + 2] = 65;
    } else {
      if (!output) continue;
      const gray = 135 + (b[i] + b[i + 1] + b[i + 2]) * (120 / 765);
      output[i] = output[i + 1] = output[i + 2] = gray;
    }
    output[i + 3] = 255;
  }
  return count;
}

export type EditRegion = Omit<ChangeArea, 'pixels'>;

// The difference raster has red changes on a grayscale background. Work
// on a copy and count the union once, even for overlapping rectangles.
export function markInRegion({ data, width, height }: ImageData, regions: readonly EditRegion[]) {
  const overlay = data.slice();
  let inside = 0;
  for (const { left, top, right, bottom } of regions) {
    if (![left, top, right, bottom].every(Number.isInteger) || left < 0 || top < 0 ||
        right < left || bottom < top || right >= width || bottom >= height)
      throw Error('비교 이미지 안에 수정 범위를 지정하세요.');
    for (let y = top; y <= bottom; y++) {
      for (let i = (width * y + left) * 4, end = (width * y + right) * 4; i <= end; i += 4) {
        if (overlay[i] <= overlay[i + 1]) continue;
        overlay[i] = 22;
        overlay[i + 1] = 91;
        overlay[i + 2] = 220;
        inside++;
      }
    }
  }
  return { inside, overlay };
}

// Group nearby changed pixels for navigation only. The exact count and mask
// are never filtered. Connected 8px tiles join adjacent glyphs in a field.
export function changeAreas({ width, height, data }: ImageData): ChangeArea[] {
  const columns = Math.ceil(width / 8);
  const rows = Math.ceil(height / 8);
  const tiles: (ChangeArea | undefined)[] = Array(columns * rows);
  for (let y = 0, i = 0; y < height; y++) {
    for (let x = 0; x < width; x++, i += 4) {
      if (data[i] === data[i + 1]) continue;
      const k = (y >> 3) * columns + (x >> 3);
      const tile = tiles[k] ??= { left: x, top: y, right: x, bottom: y, pixels: 0 };
      tile.left = Math.min(tile.left, x);
      tile.right = Math.max(tile.right, x);
      tile.bottom = y;
      tile.pixels++;
    }
  }
  const areas: ChangeArea[] = [];
  for (let i = 0; i < tiles.length; i++) {
    const area = tiles[i];
    if (!area) continue;
    tiles[i] = undefined;
    const queue = [i];
    while (queue.length) {
      const index = queue.pop()!;
      const col = index % columns, row = Math.floor(index / columns);
      for (let y = Math.max(0, row - 1); y <= Math.min(rows - 1, row + 1); y++) {
        for (let x = Math.max(0, col - 1); x <= Math.min(columns - 1, col + 1); x++) {
          const next = y * columns + x;
          const neighbour = tiles[next];
          if (!neighbour) continue;
          area.left = Math.min(area.left, neighbour.left);
          area.top = Math.min(area.top, neighbour.top);
          area.right = Math.max(area.right, neighbour.right);
          area.bottom = Math.max(area.bottom, neighbour.bottom);
          area.pixels += neighbour.pixels;
          queue.push(next);
          tiles[next] = undefined;
        }
      }
    }
    areas.push(area);
  }
  return areas.sort((a, b) => a.top - b.top || a.left - b.left);
}

export async function raster(layout: OfficeLayout, index: number, size: Size, grid: ReturnType<typeof comparisonGrid>, signal: AbortSignal) {
  const source = document.createElement('canvas');
  const sheet = document.createElement('canvas');
  try {
    signal.throwIfAborted();
    await layout.render(source, index, Math.round(size.widthPt * grid.scale), 1);
    signal.throwIfAborted();
    if (!source.width || !source.height || layout.hasMissingParts?.())
      throw Error('그리지 못한 요소가 있어 이 쪽을 비교할 수 없습니다.');
    sheet.width = grid.width;
    sheet.height = grid.height;
    const ctx = sheet.getContext('2d');
    if (!ctx) throw Error('비교 화면을 열 수 없습니다.');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, grid.width, grid.height);
    ctx.drawImage(source, 0, 0);
    return ctx.getImageData(0, 0, grid.width, grid.height);
  } finally {
    source.width = source.height = sheet.width = sheet.height = 0;
  }
}

// A session owns both renderers until the dialog closes. No PDFs, images or
// comparison results are written to storage. Only the displayed page is retained.
export async function openComparison(
  doc: OpenDocument, reference: Uint8Array | undefined, signal: AbortSignal,
  editedOutput?: ApplicationOutput, input?: ApplicationOutput['source'],
) {
  const saved = getOriginalPrintSource(doc);
  if (!saved || (!reference && !doc.dirty)) throw Error('비교할 편집 내용이 없습니다.');
  // Only an explicit pair compares two PDFs. "OpenDocs와 비교" must
  // independently lay out the original Office bytes, even with a pin.
  if (editedOutput && (!reference || editedOutput.pdf === reference))
    throw Error('서로 다른 두 출력이 필요합니다.');
  const current = editedOutput ? { format: 'pdf' as const, bytes: editedOutput.pdf }
    : input ?? await currentPrintSource(doc);
  const date = Date.now();
  const before = await openPrintLayout(doc.name, reference ? { format: 'pdf', bytes: reference } : saved,
    true, signal, undefined, date);
  let after: OfficeLayout;
  try {
    after = await openPrintLayout(doc.name, current, true, signal, undefined, date);
  } catch (error) {
    before.destroy();
    throw error;
  }
  function destroy() {
    before.destroy();
    after.destroy();
  }
  if (signal.aborted || !before.count || !after.count) {
    destroy();
    signal.throwIfAborted();
    throw Error('비교할 인쇄 페이지가 없습니다.');
  }
  const count = Math.max(before.count, after.count);
  return {
    beforeCount: before.count, afterCount: after.count, count, destroy,
    async read(index: number, summaryOnly = false): Promise<ComparedPage> {
      signal.throwIfAborted();
      if (!Number.isInteger(index) || index < 0 || index >= count) throw Error('쪽 번호를 확인하세요.');
      const a = index < before.count ? before.pageSize(index) : undefined;
      const b = index < after.count ? after.pageSize(index) : undefined;
      const grid = comparisonGrid(a ?? b!, b ?? a!);
      const left = a && await raster(before, index, a, grid, signal);
      const right = b && await raster(after, index, b, grid, signal);
      const difference = !summaryOnly && left && right ? new ImageData(grid.width, grid.height) : undefined;
      const changedPixels = left && right ? markDifferences(left.data, right.data, difference?.data) : 0;
      let warnings: string[] = [];
      let details: LayoutDiffDetail[] = [];
      if (!summaryOnly && (before.textRuns || before.pageElements) && (after.textRuns || after.pageElements)) {
        try {
          const oldRuns: readonly PrintTextRun[] = before.textRuns ? await before.textRuns(index) : [];
          signal.throwIfAborted();
          const newRuns: readonly PrintTextRun[] = after.textRuns ? await after.textRuns(index) : [];
          signal.throwIfAborted();
          const oldEls: readonly LayoutPageElement[] = before.pageElements ? await before.pageElements(index) : [];
          signal.throwIfAborted();
          const newEls: readonly LayoutPageElement[] = after.pageElements ? await after.pageElements(index) : [];
          signal.throwIfAborted();
          if (changedPixels) warnings = runWarnings(oldRuns, newRuns);
          details = comparePageDetails(oldRuns, newRuns, oldEls, newEls);
        } catch {
          // Optional text/element extraction must never invalidate a pixel comparison.
        }
        signal.throwIfAborted();
      }
      return { index, scale: grid.scale, warnings, details, before: summaryOnly ? undefined : left, after: summaryOnly ? undefined : right,
        areas: difference && changedPixels ? changeAreas(difference) : [],
        difference, changedPixels, beforeSize: a, afterSize: b,
        sizeChanged: !a || !b || a.widthPt !== b.widthPt || a.heightPt !== b.heightPt };
    },
  };
}
