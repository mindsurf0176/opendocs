import type { CharBox, LayoutPageElement, OfficeLayout, PrintTextRun } from './officeLayout';
import { hangulPrintFontCss, prepareHangulFonts } from './documentFonts';
import { HangulSession } from './hangulSession';
import { applyHwpxPaper } from './hwpxPaper';

export interface HangulRenderedPage {
  pageIndex: number;
  pageNumber: number;
  width: number;
  height: number;
  svg: string;
  renderSvg?: () => string;
  plainText: string;
}

export interface HangulRenderCallbacks {
  /** Viewer only. Requires a retained session. Search and dimensions stay eager. */
  deferSvg?: boolean;
  /** Retain the layout and hit testing until signal abort or session.dispose(). */
  onSession?: (session: HangulSession) => void;
  onMetadata?: (pageCount: number, version: string) => void;
  onLikelyMissingFonts?: (fonts: string[]) => void;
  onPagesChunk?: (pages: HangulRenderedPage[], totalPages: number) => void;
  signal?: AbortSignal;
}

export interface HangulRenderResult {
  version: string;
  pageCount: number;
  pages: HangulRenderedPage[];
}

type RhwpModule = typeof import('@rhwp/core');

interface RhwpRuntime {
  HwpDocument: RhwpModule['HwpDocument'];
  version: RhwpModule['version'];
}

let rhwpReadyPromise: Promise<RhwpRuntime> | null = null;
let measureCtx: CanvasRenderingContext2D | null | undefined;
let lastMeasureFont = '';
let renderSeq = 0;

/**
 * Registers `globalThis.measureTextWidth` using Canvas 2D before initializing @rhwp/core WASM.
 */
function ensureMeasureTextWidth(): void {
  const g = globalThis as Record<string, unknown>;
  if (typeof g.measureTextWidth === 'function') return;

  g.measureTextWidth = (font: string, text: string): number => {
    try {
      if (measureCtx === undefined && typeof document !== 'undefined') {
        const canvas = document.createElement('canvas');
        canvas.width = 1;
        canvas.height = 1;
        measureCtx = canvas.getContext('2d');
      }
      if (measureCtx) {
        if (font !== lastMeasureFont) {
          measureCtx.font = font;
          lastMeasureFont = font;
        }
        return measureCtx.measureText(text).width;
      }
    } catch {
      // Fallback metric when 2D canvas context is unavailable (e.g. headless DOM tests)
    }
    return text.length * 8;
  };
}

/**
 * Lazily loads and initializes @rhwp/core WASM on first Hangul layout open.
 * Uses streaming URL init first and falls back to ArrayBuffer fetch for Tauri custom schemes.
 */
export async function ensureRhwpReady(): Promise<RhwpRuntime> {
  if (rhwpReadyPromise) return rhwpReadyPromise;

  rhwpReadyPromise = (async () => {
    if (import.meta.env.SSR || import.meta.env.MODE === 'test') return (await import('../agent/rhwpNode')).loadNodeRhwp();
    ensureMeasureTextWidth();
    const [rhwpMod, wasmUrlMod] = await Promise.all([
      import('@rhwp/core'),
      import('@rhwp/core/rhwp_bg.wasm?url'),
    ]);
    const wasmUrl = wasmUrlMod.default;
    try {
      await rhwpMod.default({ module_or_path: wasmUrl });
    } catch {
      const resp = await fetch(wasmUrl);
      if (!resp.ok) {
        throw new Error(`한글 WASM 엔진 로드 실패 (HTTP ${resp.status})`);
      }
      const buf = await resp.arrayBuffer();
      await rhwpMod.default({ module_or_path: buf });
    }
    return {
      HwpDocument: rhwpMod.HwpDocument,
      version: rhwpMod.version,
    };
  })().catch((err) => {
    rhwpReadyPromise = null;
    throw err;
  });

  return rhwpReadyPromise;
}

/**
 * Strips potentially unsafe active SVG constructs and scopes internal SVG IDs
 * per rendered page so multi-page clipPaths/gradients never collide in one DOM.
 */
export function sanitizeAndScopeRhwpSvg(rawSvg: string, scopePrefix: string): string {
  let sanitized = rawSvg
    .replace(/<script\b[\s\S]*?<\/script>/gi, '')
    .replace(/<foreignObject\b[\s\S]*?<\/foreignObject>/gi, '')
    .replace(/<iframe\b[\s\S]*?<\/iframe>/gi, '')
    .replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*')/gi, '')
    .replace(
      /\b(xlink:href|href)\s*=\s*(?:"\s*(?:javascript|vbscript):[^"]*"|'\s*(?:javascript|vbscript):[^']*')/gi,
      '$1="#"',
    );

  const declaredIds = new Set<string>();
  for (const match of sanitized.matchAll(/\bid="([^"]+)"/g)) {
    if (match[1]) declaredIds.add(match[1]);
  }
  if (declaredIds.size === 0) return sanitized;

  sanitized = sanitized.replace(/\bid="([^"]+)"/g, (full, id: string) =>
    declaredIds.has(id) ? `id="${scopePrefix}${id}"` : full,
  );
  sanitized = sanitized.replace(/url\(#([^)\s'"]+)\)/g, (full, id: string) =>
    declaredIds.has(id) ? `url(#${scopePrefix}${id})` : full,
  );
  sanitized = sanitized.replace(
    /\b(xlink:href|href)="#([^"]+)"/g,
    (full, attr: string, id: string) =>
      declaredIds.has(id) ? `${attr}="#${scopePrefix}${id}"` : full,
  );

  return sanitized;
}

/**
 * Normalizes `doc.getPageText(i)` output (which @rhwp/core may return as a JSON-quoted string).
 */
export function normalizeRhwpPageText(raw: string): string {
  if (!raw) return '';
  try {
    const parsed = JSON.parse(raw);
    if (typeof parsed === 'string') return parsed;
  } catch {
    // Already plain text
  }
  return raw;
}

function parsePageDimensions(infoJson: string): { width: number; height: number } {
  try {
    const info = JSON.parse(infoJson) as { width?: number; height?: number };
    const width = typeof info.width === 'number' && info.width > 0 ? info.width : 793.7;
    const height = typeof info.height === 'number' && info.height > 0 ? info.height : 1122.5;
    return { width, height };
  } catch {
    return { width: 793.7, height: 1122.5 };
  }
}

function yieldToBrowserFrame(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

/**
 * Progressively renders all pages of a binary `.hwp` or `.hwpx` document using @rhwp/core.
 */
export async function renderHangulBytesProgressive(
  bytes: Uint8Array,
  callbacks?: HangulRenderCallbacks,
): Promise<HangulRenderResult> {
  const { HwpDocument, version } = await ensureRhwpReady();
  const engineVersion = version();
  if (callbacks?.signal?.aborted) {
    return { version: engineVersion, pageCount: 0, pages: [] };
  }

  const seq = ++renderSeq;
  const doc = new HwpDocument(bytes);
  const pages: HangulRenderedPage[] = [];
  let session: HangulSession | undefined;

  try {
    await applyHwpxPaper(doc, bytes, callbacks?.signal);
    const { missing } = await prepareHangulFonts(doc);
    if (callbacks?.signal?.aborted) return { version: engineVersion, pageCount: 0, pages };
    const totalPages = Math.max(0, doc.pageCount());
    callbacks?.onMetadata?.(totalPages, engineVersion);
    if (callbacks?.onLikelyMissingFonts && !callbacks.signal?.aborted) {
      callbacks.onLikelyMissingFonts(missing);
    }

    if (totalPages === 0) {
      callbacks?.onPagesChunk?.([], 0);
      return { version: engineVersion, pageCount: 0, pages };
    }

    if (callbacks?.onSession && !callbacks.signal?.aborted) {
      session = new HangulSession(doc, callbacks.signal);
      callbacks.onSession(session);
    }

    const INITIAL_SYNC_PAGES = 3;
    const CHUNK_SIZE = 4;
    let chunkStart = 0;

    while (chunkStart < totalPages) {
      if (callbacks?.signal?.aborted || session?.disposed) break;

      const limit = chunkStart === 0 ? INITIAL_SYNC_PAGES : CHUNK_SIZE;
      const chunkEnd = Math.min(totalPages, chunkStart + limit);

      for (let i = chunkStart; i < chunkEnd; i++) {
        if (callbacks?.signal?.aborted) break;
        const { width, height } = parsePageDimensions(doc.getPageInfo(i));
        const renderSvg = () => session?.disposed ? '' :
          sanitizeAndScopeRhwpSvg(doc.renderPageSvg(i), `rhwp-${seq}-p${i}-`);
        const deferred = callbacks?.deferSvg && session;
        let plainText = '';
        try {
          plainText = normalizeRhwpPageText(doc.getPageText(i));
        } catch {
          plainText = '';
        }
        pages.push({
          pageIndex: i,
          pageNumber: i + 1,
          width,
          height,
          svg: deferred ? '' : renderSvg(),
          renderSvg: deferred ? renderSvg : undefined,
          plainText,
        });
      }

      if (callbacks?.signal?.aborted) break;
      callbacks?.onPagesChunk?.([...pages], totalPages);
      chunkStart = chunkEnd;

      if (chunkStart < totalPages) {
        await yieldToBrowserFrame();
      }
    }

    return {
      version: engineVersion,
      pageCount: totalPages,
      pages,
    };
  } catch (error) {
    session?.dispose();
    throw error;
  } finally {
    if (!session) doc.free();
  }
}

/** Print uses the same page geometry and SVG renderer as the original viewer. */
export async function loadHangulPrintLayout(bytes: Uint8Array, signal?: AbortSignal): Promise<OfficeLayout> {
  const { HwpDocument } = await ensureRhwpReady();
  signal?.throwIfAborted();
  const doc = new HwpDocument(bytes);
  const seq = ++renderSeq;
  try {
    await applyHwpxPaper(doc, bytes, signal);
    const { used } = await prepareHangulFonts(doc);
    signal?.throwIfAborted();
    const count = doc.pageCount();
    const session = new HangulSession(doc, signal);
    const pageSize = (index: number) => {
      const { width, height } = parsePageDimensions(doc.getPageInfo(index));
      // Rhwp reports 96-dpi CSS pixels, not PDF points.
      return { widthPt: width * 0.75, heightPt: height * 0.75 };
    };
    return {
      count,
      pageSize,
      aspectRatio: (index) => {
        const { widthPt, heightPt } = pageSize(index);
        return widthPt / heightPt;
      },
      printFontCss: () => hangulPrintFontCss(used),
      svg: (index) => sanitizeAndScopeRhwpSvg(doc.renderPageSvg(index), `rhwp-print-${seq}-p${index}-`),
      textRuns(index): PrintTextRun[] {
        const { runs } = JSON.parse(doc.getPageTextLayout(index)) as {
          runs: {
            text: string; displayText?: string; x: number; y: number; w: number; h: number;
            charX?: number[]; displayCharX?: number[]; fontFamily?: string; fontSize?: number;
          }[];
        };
        return runs.map(({ text, displayText, x, y, w, h, charX, displayCharX, fontFamily, fontSize }) => {
          const usedText = displayText ?? text;
          const xs = displayText != null && displayCharX ? displayCharX : charX;
          const scalars = Array.from(usedText);
          let charBoxes: CharBox[] | undefined;
          if (xs && xs.length >= scalars.length + 1 && scalars.length > 0) {
            charBoxes = scalars.map((ch, idx) => ({
              charIndex: idx,
              text: ch,
              x: (x + xs[idx]) * 0.75,
              y: y * 0.75,
              width: Math.max(0, xs[idx + 1] - xs[idx]) * 0.75,
              height: h * 0.75,
            }));
          }
          return {
            text: usedText,
            x: x * 0.75,
            y: y * 0.75,
            width: w * 0.75,
            height: h * 0.75,
            fontFamily,
            fontSize: fontSize ? fontSize * 0.75 : undefined,
            charBoxes,
          };
        });
      },
      pageElements(index): LayoutPageElement[] {
        try {
          const { controls } = JSON.parse(doc.getPageControlLayout(index)) as {
            controls?: Array<{
              secIdx?: number; paraIdx?: number; controlIdx?: number;
              type?: string; x?: number; y?: number; w?: number; h?: number;
              cells?: Array<{ cellIdx?: number; row?: number; col?: number; x: number; y: number; w: number; h: number }>;
            }>;
          };
          const elements: LayoutPageElement[] = [];
          for (const c of controls ?? []) {
            const id = `${c.secIdx ?? 0}/${c.paraIdx ?? 0}/${c.controlIdx ?? elements.length}`;
            const kind = c.type === 'table' ? 'table' : c.type === 'pic' || c.type === 'picture' ? 'image' : 'shape';
            if (typeof c.x === 'number' && typeof c.y === 'number' && typeof c.w === 'number' && typeof c.h === 'number') {
              elements.push({ kind, id, x: c.x * 0.75, y: c.y * 0.75, width: c.w * 0.75, height: c.h * 0.75 });
            }
            for (const cell of c.cells ?? []) {
              elements.push({
                kind: 'table-cell',
                id: `${id}:${cell.row ?? 0}:${cell.col ?? 0}`,
                row: cell.row,
                col: cell.col,
                x: cell.x * 0.75,
                y: cell.y * 0.75,
                width: cell.w * 0.75,
                height: cell.h * 0.75,
              });
            }
          }
          return elements;
        } catch {
          return [];
        }
      },
      async render(canvas, index, width, dpr) {
        signal?.throwIfAborted();
        const { width: pageWidth } = parsePageDimensions(doc.getPageInfo(index));
        doc.renderPageToCanvas(index, canvas, width * dpr / pageWidth);
      },
      hangulRuns: (index) => session.pageRuns(index),
      destroy: () => session.dispose(),
    };
  } catch (error) {
    doc.free();
    throw error;
  }
}

/** Explicit HWPX export only. Editing and saving a binary HWP bypass this converter. */
export async function convertHwpToHwpxViaRhwp(hwpBytes: Uint8Array): Promise<Uint8Array | null> {
  try {
    const { HwpDocument } = await ensureRhwpReady();
    const doc = new HwpDocument(hwpBytes);
    try {
      return doc.exportHwpx();
    } finally {
      doc.free();
    }
  } catch {
    return null;
  }
}
