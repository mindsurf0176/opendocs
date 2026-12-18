import { getLocalFonts, type LocalFont } from './localFonts';
import { comparableFont, officeOptions, prepareHangulFonts } from './documentFonts';
import type { ParagraphAnchor } from '../formats/nativeRich';
import type { NodeCanvasFactory, NodeCanvasLike } from '@silurus/ooxml/node';
import type { DocxTextRunInfo } from '@silurus/ooxml/docx';
import { applyHwpxPaper } from './hwpxPaper';
import { HangulSession, sourceKey } from './hangulSession';

class LayoutUnavailable extends Error {}

const nodeHost = import.meta.env.SSR || import.meta.env.MODE === 'test';

// Keep the native filesystem-backed WASM loader out of the web dependency graph.
export async function loadNodeOffice(): Promise<typeof import('@silurus/ooxml/node')> {
  if (!nodeHost) throw new LayoutUnavailable('Node 전용 렌더러입니다.');
  const moduleName = '@silurus/ooxml/node';
  return import(/* @vite-ignore */ moduleName);
}

/** Resolve the same native canvas used by the installed PDF.js renderer. */
export async function loadNodeCanvas(): Promise<NodeCanvasFactory> {
  if (import.meta.env.SSR || import.meta.env.MODE === 'test') {
    try {
      const { createRequire } = await import('node:module');
      const require = createRequire(import.meta.url);
      const canvas = createRequire(require.resolve('pdfjs-dist/package.json'))('@napi-rs/canvas');
      return { createCanvas: canvas.createCanvas, loadImage: bytes => canvas.loadImage(Buffer.from(new Uint8Array(bytes))) };
    } catch {
      throw new LayoutUnavailable('배치 검사에 필요한 @napi-rs/canvas를 불러오지 못했습니다. 선택 의존성을 포함해 설치하세요.');
    }
  }
  throw new LayoutUnavailable('Node 전용 렌더러입니다.');
}

interface Rect { x: number; y: number; width: number; height: number }
interface Item extends Rect {
  key?: string;
  text?: string;
  cell?: Rect;
  overflow?: boolean;
  font?: string;
}
interface Page {
  width: number;
  height: number;
  items: Item[];
  pixels: Uint32Array;
  stride: number;
}
interface Layout {
  count: number;
  page: (index: number) => Promise<Page>;
  close: () => void | Promise<void>;
}

const unavailable = '편집 위치를 확인할 수 없습니다. 원본 양식을 다시 열어 확인하세요.';
const overflow = '입력 내용이 원래 줄이나 칸을 벗어납니다. 내용을 줄이거나 글자 크기를 조절하세요.';

function checkSize(width: number, height: number) {
  if (!Number.isFinite(width * height) || width <= 0 || height <= 0 ||
      width > 16384 || height > 16384 || width * height > 12_000_000) {
    throw new LayoutUnavailable('쪽 크기를 안전하게 확인할 수 없습니다.');
  }
}

function snapshot(canvas: HTMLCanvasElement | NodeCanvasLike, width: number, height: number, items: Item[]): Page {
  const { width: stride, height: rows } = canvas;
  checkSize(stride, rows);
  const ctx = canvas.getContext('2d') as CanvasRenderingContext2D;
  const { data } = ctx.getImageData(0, 0, stride, rows);
  const pixels = new Uint32Array(data.buffer, data.byteOffset, data.byteLength / 4);
  canvas.width = 0;
  canvas.height = 0;
  return { width, height, items, stride, pixels };
}

function wordRun(r: DocxTextRunInfo): Item {
  return {
    key: r.source?.story === 'body' ? r.source.path.join('/') : undefined,
    text: r.text, x: r.x, y: r.y, width: r.w, height: r.h, font: nodeHost ? r.font : comparableFont(r.font),
    cell: r.source && r.source.path.length >= 4
      ? r.clips?.filter(c => !c.transform && !c.rects?.length).at(-1) : undefined,
  };
}

// Render in page points and freeze dynamic fields at the same instant in both
// revisions. A copied buffer protects the editor from worker transfer/detach.
async function wordLayout(bytes: Uint8Array, currentDate: number): Promise<Layout> {
  if (nodeHost) {
    const { openDocxDocument } = await loadNodeOffice();
    const doc = await openDocxDocument(Uint8Array.from(bytes), { factory: await loadNodeCanvas(), currentDate });
    return {
      count: doc.pageCount,
      async page(index) {
        const { widthPt: width, heightPt: height } = doc.pageSize(index);
        checkSize(width, height);
        const items: Item[] = [];
        const canvas = await doc.renderPage(index, { width, dpr: 1, onTextRun: r => items.push(wordRun(r)) });
        return snapshot(canvas, width, height, items);
      },
      close: () => doc.close(),
    };
  }
  const { DocxDocument, fontResolver } = await import('@silurus/ooxml/docx');
  const doc = await DocxDocument.load(Uint8Array.from(bytes).buffer,
    { ...officeOptions(fontResolver), currentDate });
  try {
    await doc.waitUntilLayoutComplete();
    return {
      count: doc.pageCount,
      async page(index) {
        const { widthPt: width, heightPt: height } = doc.pageSize(index);
        checkSize(width, height);
        const items: Item[] = [];
        const canvas = document.createElement('canvas');
        await doc.renderPage(canvas, index, { width, dpr: 1, currentDate, onTextRun: r => items.push(wordRun(r)) });
        if (doc.partFailures.length) throw new LayoutUnavailable('표시되지 않은 문서 요소가 있어 배치를 확인할 수 없습니다.');
        for (const { bounds } of await doc.collectPageElements(index, { currentDate })) {
          items.push({ x: bounds.xPt, y: bounds.yPt, width: bounds.widthPt, height: bounds.heightPt });
        }
        return snapshot(canvas, width, height, items);
      },
      close: () => doc.destroy(),
    };
  } catch (error) {
    doc.destroy();
    throw error;
  }
}

function points({ x, y, width, height }: Rect): Rect {
  return { x: x * 0.75, y: y * 0.75, width: width * 0.75, height: height * 0.75 };
}

async function hangulLayout(bytes: Uint8Array, edits: Map<string, ParagraphAnchor>): Promise<Layout> {
  const factory = nodeHost ? await loadNodeCanvas() : null;
  const host = globalThis as Record<string, unknown>;
  if (factory && typeof host.measureTextWidth !== 'function') {
    const context = factory.createCanvas(1, 1).getContext('2d') as CanvasRenderingContext2D;
    host.measureTextWidth = (font: string, text: string) => {
      context.font = font;
      return context.measureText(text).width;
    };
  }
  const { ensureRhwpReady } = await import('./rhwpRenderer');
  const { HwpDocument } = await ensureRhwpReady();
  const doc = new HwpDocument(bytes);
  try {
    await applyHwpxPaper(doc, bytes);
    if (!factory) await prepareHangulFonts(doc);
  } catch (error) {
    doc.free();
    throw error;
  }
  const session = new HangulSession(doc);
  return {
    get count() { return doc.pageCount(); },
    async page(index) {
      const { width, height } = JSON.parse(doc.getPageInfo(index));
      checkSize(width, height);
      const items: Item[] = session.pageRuns(index).map(r => {
        const key = sourceKey(r.source);
        const end = { ...r.source, charOffset: r.source.charOffset + r.text.length };
        return { ...points(r), key, text: r.text, cell: r.cell && points(r.cell), font: r.fontFamily,
          overflow: edits.has(key) && session.cursorRect(end, index)?.cellOverflowed };
      });
      // Include tables even when every cell is empty, plus floating objects.
      const { controls } = JSON.parse(doc.getPageControlLayout(index));
      for (const { x, y, w, h, cells } of controls) {
        items.push(points({ x, y, width: w, height: h }));
        for (const cell of cells ?? []) {
          items.push(points({ x: cell.x, y: cell.y, width: cell.w, height: cell.h }));
        }
      }
      // rhwp's Canvas2D target requires a browser HTMLCanvasElement. In Node
      // rasterize the same document's SVG with the local canvas backend.
      if (factory) {
        const svg = doc.renderPageSvg(index);
        const image = await factory.loadImage(new TextEncoder().encode(svg));
        const canvas = factory.createCanvas(image.width, image.height);
        const context = canvas.getContext('2d');
        if (!context.drawImage) throw new LayoutUnavailable(unavailable);
        context.drawImage(image, 0, 0, image.width, image.height);
        return snapshot(canvas, width * 0.75, height * 0.75, items);
      }
      const canvas = document.createElement('canvas');
      doc.renderPageToCanvas(index, canvas, 1);
      return snapshot(canvas, width * 0.75, height * 0.75, items);
    },
    close: () => session.dispose(),
  };
}

const tolerance = 0.35;
function moved(a: Rect, b: Rect, vertical = tolerance) {
  return Math.abs(a.x - b.x) > tolerance || Math.abs(a.y - b.y) > vertical ||
    Math.abs(a.width - b.width) > tolerance || Math.abs(a.height - b.height) > vertical;
}
function outside(item: Rect, box: Rect) {
  return item.x < box.x - tolerance || item.y < box.y - tolerance ||
    item.x + item.width > box.x + box.width + tolerance ||
    item.y + item.height > box.y + box.height + tolerance;
}

// Compare untouched pixels, including borders, drawings and blank cells that
// have no source text runs. Keep both rasters intact for the adjacent-row check.
function outsideInkChanged(a: Page, b: Page, edits: Map<string, ParagraphAnchor>, emptyLine: boolean) {
  if (a.stride !== b.stride || a.pixels.length !== b.pixels.length) return true;
  const sx = b.stride / b.width;
  const sy = b.pixels.length / b.stride / b.height;
  const mask = new Uint8Array(b.pixels.length);
  for (const page of [a, b]) {
    for (const item of page.items) {
      if (!item.text || !item.key || !edits.has(item.key)) continue;
      // Allow the visible glyph overhang, excluding adjoining cells.
      const pad = Math.max(1, item.height * 0.18);
      const left = Math.floor(sx * Math.max(item.x - pad, item.cell?.x ?? 0));
      const top = Math.floor(sy * Math.max(item.y - pad, item.cell?.y ?? 0));
      const right = Math.ceil(sx * Math.min(item.x + item.width + pad,
        item.cell ? item.cell.x + item.cell.width : page.width));
      const bottom = Math.ceil(sy * Math.min(item.y + item.height + pad,
        item.cell ? item.cell.y + item.cell.height : page.height));
      for (let y = Math.max(0, top); y < Math.min(bottom, b.pixels.length / b.stride); y++) {
        const start = y * b.stride + Math.max(0, left);
        const end = y * b.stride + Math.min(right, b.stride);
        if (start < end) mask.fill(1, start, end);
      }
    }
  }
  for (let i = 0; i < a.pixels.length; i++) {
    if (mask[i] || a.pixels[i] === b.pixels[i]) continue;
    // At one pixel per point the empty DOCX line-box correction can translate
    // the next row vertically by one pixel. Check both directions for lost ink.
    if (emptyLine &&
        (a.pixels[i] === b.pixels[i - a.stride] || a.pixels[i] === b.pixels[i + a.stride]) &&
        (b.pixels[i] === a.pixels[i - a.stride] || b.pixels[i] === a.pixels[i + a.stride])) continue;
    return true;
  }
  return false;
}

function fitsLine(item: Item, previous: Item) {
  // The empty insertion line and a populated line can differ by one point.
  return item.y >= previous.y - 1.05 && item.y + item.height <= previous.y + previous.height + 1.05;
}

type Format = 'docx' | 'hwpx' | 'hwp';

// A font-fit retry often reuses the same single-page source several times.
// Never pin native documents, accumulate pages or reuse changed source bytes.
const originals = new WeakMap<Uint8Array, {
  format: Format; time: number; source: Uint8Array; page: WeakRef<Page>; fonts: readonly LocalFont[];
}>();

/** Check the actual bytes about to be saved, using the same rendering engines
 * as the document views. Any unverified edit blocks a fixed-layout save. */
export async function verifyFormLayout(
  format: Format, original: Uint8Array, edited: Uint8Array,
  paragraphs: ParagraphAnchor[], changedIds: Set<string>,
  minimumLines?: Map<string, number>,
): Promise<string | null> {
  minimumLines?.clear();
  if (!changedIds.size) return null;
  const edits = new Map<string, ParagraphAnchor>();
  for (const p of paragraphs) {
    if (!changedIds.has(p.id)) continue;
    if (!p.layoutKey || p.locked || edits.has(p.layoutKey)) return unavailable;
    edits.set(p.layoutKey, p);
  }
  if (edits.size !== changedIds.size || paragraphs.some(p =>
    p.layoutKey && edits.has(p.layoutKey) && !changedIds.has(p.id))) return unavailable;
  const cached = originals.get(original);
  const now = Date.now();
  const fonts = getLocalFonts();
  const reusable = cached && cached.fonts === fonts && cached.format === format && now - cached.time < 10_000 &&
    original.length === cached.source.length && original.every((byte, i) => byte === cached.source[i])
    ? cached.page.deref() : undefined;
  const time = reusable ? cached!.time : now;
  const open = (bytes: Uint8Array) => format === 'docx' ? wordLayout(bytes, time) : hangulLayout(bytes, edits);
  let baseline: Layout | undefined, saved: Layout | undefined;
  try {
    baseline = reusable ? { count: 1, page: async () => reusable, close: () => {} } : await open(original);
    saved = await open(edited);
    if (!baseline.count || !saved.count) return unavailable;
    if (baseline.count !== saved.count) return '입력 후 쪽 수가 달라졌습니다. 내용을 줄여 주세요.';
    const seen = new Map<string, string[]>();
    const oldPages = new Set<string>();
    const inserted = new Set<string>();
    for (let index = 0; index < baseline.count; index++) {
      const a = await baseline.page(index);
      if (!reusable && baseline.count === 1 && a.pixels.byteLength <= 8_000_000 &&
          original.length <= 8_000_000 && typeof WeakRef !== 'undefined') {
        originals.set(original, { format, time, fonts, source: Uint8Array.from(original), page: new WeakRef(a) });
      }
      const b = await saved.page(index);
      const movedMessage = `${index + 1}쪽의 다른 내용이나 표 위치가 달라졌습니다. 편집한 부분을 확인하세요.`;
      if (a.width !== b.width || a.height !== b.height) return movedMessage;
      const unchanged = (item: Item) => !item.key || !edits.has(item.key);
      const oldItems = a.items.filter(unchanged);
      const newItems = b.items.filter(unchanged);
      const oldKeys = new Set(a.items.filter(r => !unchanged(r) && r.text).map(r => r.key));
      const newKeys = new Set(b.items.filter(r => !unchanged(r) && r.text).map(r => r.key));
      const emptyLine = format === 'docx' && (oldKeys.size !== newKeys.size ||
        Array.from(oldKeys).some(key => !newKeys.has(key)));
      const vertical = emptyLine ? 1.05 : tolerance;
      // An empty DOCX cell has no text run. When filling several rows the
      // default empty-line height can disappear once per row. Infer only a
      // small shrink from a stable neighbour in that same table and row.
      // This is a retry hint, never a waiver of the full-page verification.
      if (emptyLine && minimumLines) {
        const row = (key: string) => key.split('/').slice(0, -2).join('/');
        const heights = new Map<string, number>();
        const originalCells = new Map(oldItems.filter(r => r.key && r.cell).map(r => [r.key!, r.cell!]));
        for (const item of newItems) {
          if (!item.cell || !item.key || !/^\d+\/\d+\/\d+\/\d+$/.test(item.key)) continue;
          const old = originalCells.get(item.key);
          if (!old || Math.abs(old.width - item.cell.width) > tolerance ||
              Math.abs(old.x - item.cell.x) > tolerance) continue;
          const delta = old.height - item.cell.height;
          if (delta <= tolerance || delta > 2) continue;
          const key = row(item.key);
          const prior = heights.get(key);
          heights.set(key, prior === undefined || Math.abs(delta - prior) <= tolerance ? delta : 0);
        }
        for (const item of b.items) {
          if (!item.key || !item.cell || !item.text || !item.height || oldKeys.has(item.key)) continue;
          const p = edits.get(item.key);
          const delta = heights.get(row(item.key));
          if (p?.cell && p.part === 'word/document.xml' && delta && item.text === p.text &&
              item.height + delta <= 144 && Math.abs(item.height - item.cell.height) < tolerance) {
            minimumLines.set(p.id, Math.round((item.height + delta) * 20));
          }
        }
      }
      // Dropping a space can remove the tallest fallback font from a line.
      // Suggest a minimum in twips only for a single, unambiguous body line.
      // The caller must render and validate the new bytes again from scratch.
      if (format === 'docx' && minimumLines && !emptyLine) {
        const singleLines = (items: Item[]) => {
          const lines = new Map<string, Item | null>();
          for (const r of items) {
            if (!r.key || !r.text || !edits.has(r.key) || !/^\d+$/.test(r.key)) continue;
            const line = lines.get(r.key);
            if (r.cell || line === null || (line && (line.y !== r.y || line.height !== r.height))) {
              lines.set(r.key, null);
            } else lines.set(r.key, r);
          }
          return lines;
        };
        const current = singleLines(b.items);
        for (const [key, old] of singleLines(a.items)) {
          const next = current.get(key), p = edits.get(key)!;
          if (old && next && !p.cell && p.part === 'word/document.xml' &&
              Math.abs(old.y - next.y) <= tolerance && old.height > next.height + tolerance &&
              next.height > 0 && old.height <= 144) {
            minimumLines.set(p.id, Math.round(old.height * 20));
          }
        }
      }
      if (oldItems.length !== newItems.length || oldItems.some((item, i) => {
        const next = newItems[i];
        return item.key !== next.key || item.text !== next.text || item.font !== next.font ||
          moved(item, next, vertical) || !!item.cell !== !!next.cell ||
          (item.cell && next.cell && moved(item.cell, next.cell, vertical));
      })) return movedMessage;

      const previous = new Map<string, Item[]>();
      for (const r of a.items) {
        if (!r.key || !edits.has(r.key)) continue;
        oldPages.add(r.key);
        const group = previous.get(r.key) ?? [];
        group.push(r);
        previous.set(r.key, group);
      }
      const blanks = new Map<string, Item>();
      for (const r of b.items) {
        if (!r.key || !edits.has(r.key) || !r.text?.trim()) continue;
        const rendered = seen.get(r.key) ?? [];
        rendered.push(r.text);
        seen.set(r.key, rendered);
        if (r.overflow || outside(r, { x: 0, y: 0, width: b.width, height: b.height }) ||
            (r.cell && outside(r, r.cell))) return overflow;
        const cellWidth = edits.get(r.key)?.cell?.widthPt;
        if (!r.cell && cellWidth && r.width > cellWidth + tolerance) return overflow;
        const group = previous.get(r.key);
        if (group) {
          if (!group.some(old => fitsLine(r, old))) return overflow;
          const box = group[0].cell;
          if (box && (!r.cell || outside(r, box) || moved(box, r.cell))) return overflow;
        } else {
          // DOCX omits a blank paragraph's run. Accept one newly visible
          // line only when no other pixels or geometry have moved.
          const line = blanks.get(r.key);
          if (line) {
            if (!fitsLine(r, line)) return overflow;
          } else {
            if (inserted.has(r.key)) return overflow;
            inserted.add(r.key);
            blanks.set(r.key, r);
          }
        }
      }
      if (outsideInkChanged(a, b, edits, emptyLine)) return movedMessage;
    }
    for (const [key, p] of edits) {
      const expected = p.text.replace(/\s/gu, '').normalize();
      const rendered = (seen.get(key) ?? []).join('').replace(/\s/gu, '').normalize();
      if (expected && !rendered) return unavailable;
      if (rendered.length < expected.length) return overflow;
      // A blank or an unrelated run with the same glyph count cannot prove
      // that this edit landed in the intended source paragraph.
      if (rendered !== expected && rendered !== expected.toUpperCase()) return unavailable;
      if (inserted.has(key) && oldPages.has(key)) return overflow;
    }
    if (getLocalFonts() !== fonts) return '검사 중 글꼴이 바뀌었습니다. 배치를 다시 확인하세요.';
    return null;
  } catch (error) {
    if (error instanceof LayoutUnavailable) return error.message;
    if (error instanceof DOMException && error.name === 'InvalidStateError' && /image.*decod/i.test(error.message)) {
      return '문서 안의 이미지를 읽지 못해 배치를 확인할 수 없습니다. 해당 이미지를 확인해 주세요.';
    }
    return '원본과 편집본의 쪽 배치를 비교하지 못했습니다. 양식 화면을 다시 열어 주세요.';
  } finally {
    await Promise.allSettled([saved?.close(), baseline?.close()]);
  }
}
