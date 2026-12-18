import { officeOptions } from './documentFonts';
import type { DocxTextRunInfo } from '@silurus/ooxml/docx';

export type OfficeLayoutFormat = 'docx' | 'pptx';

interface LayoutRect { x: number; y: number; width: number; height: number }
export interface CharBox extends LayoutRect {
  charIndex: number;
  text: string;
}
export interface LayoutPageElement extends LayoutRect {
  kind: 'table' | 'table-cell' | 'image' | 'chart' | 'shape';
  id?: string;
  row?: number;
  col?: number;
}
/** Text painted on the page, in PDF points from its top-left corner. */
export interface PrintTextRun extends LayoutRect {
  text: string;
  angle?: number;
  fontSize?: number;
  fontFamily?: string;
  fontWeight?: string;
  fontStyle?: string;
  /** Transforms or complex clipping prevent reliable axis-aligned bounds checks. */
  unverifiedGeometry?: boolean;
  docx?: Pick<DocxTextRunInfo, 'source' | 'paragraphId' | 'sourceRunIndex' | 'clusterBoxes'>;
  charBoxes?: CharBox[];
  shapeId?: string;
  cell?: LayoutRect;
  /** Zero-based model address. The viewport renderer reports one-based coordinates. */
  sheetCell?: { sheet: string; row: number; col: number };
}

/** Preserve source addresses and glyph positions through page-point and display scaling. */
export function scaleLayoutRun(run: PrintTextRun, factor: number): PrintTextRun {
  const rect = (r: LayoutRect) => ({
    x: r.x * factor, y: r.y * factor, width: r.width * factor, height: r.height * factor,
  });
  return {
    ...run, ...rect(run),
    cell: run.cell && rect(run.cell),
    fontSize: run.fontSize && run.fontSize * factor,
    charBoxes: run.charBoxes?.map(box => ({ ...box, ...rect(box) })),
    docx: run.docx && { ...run.docx, clusterBoxes: run.docx.clusterBoxes?.map(({ start, end, x, width, rtl }) =>
      ({ start, end, x: x * factor, width: width * factor, rtl })) },
  };
}

export interface OfficeLayout {
  count: number;
  aspectRatio: (index: number) => number;
  pageSize: (index: number) => { widthPt: number; heightPt: number };
  pageLabel?: (index: number) => string;
  sheetName?: (index: number) => string;
  hasMissingParts?: () => boolean;
  printFontCss?: () => Promise<string>;
  svg?: (index: number) => string;
  // Called after render; some renderers report the actual painted runs as they draw.
  textRuns?: (index: number) => readonly PrintTextRun[] | Promise<readonly PrintTextRun[]>;
  pageElements?: (index: number) => readonly LayoutPageElement[] | Promise<readonly LayoutPageElement[]>;
  // Unlike the searchable print text, this includes empty addressed Hangul cells.
  hangulRuns?: (index: number) => readonly import('./hangulSession').HangulRun[];
  render: (canvas: HTMLCanvasElement, index: number, width: number, dpr: number) => Promise<void>;
  destroy: () => void;
}

const errorPlaceholder = { title: '표시할 수 없는 요소' };

async function loadDocxLayout(bytes: Uint8Array, currentDate: number, signal?: AbortSignal): Promise<OfficeLayout> {
  signal?.throwIfAborted();
  const { DocxDocument, fontResolver } = await import('@silurus/ooxml/docx');
  signal?.throwIfAborted();
  // The parser worker may transfer its input; keep the editor's saved bytes intact.
  const doc = await DocxDocument.load(Uint8Array.from(bytes).buffer, { ...officeOptions(fontResolver), currentDate });
  try {
    signal?.throwIfAborted();
    await doc.waitUntilLayoutComplete();
    signal?.throwIfAborted();
  } catch (error) {
    doc.destroy();
    throw error;
  }
  let runs: PrintTextRun[] = [];
  const pageCells = new Map<number, LayoutPageElement[]>();
  return {
    count: doc.pageCount,
    hasMissingParts: () => doc.partFailures.length > 0,
    pageSize: (index) => doc.pageSize(index),
    aspectRatio: (index) => {
      const { widthPt, heightPt } = doc.pageSize(index);
      return widthPt / heightPt;
    },
    textRuns: () => runs,
    pageElements: async (index) => {
      const list: LayoutPageElement[] = [...(pageCells.get(index) ?? [])];
      try {
        const items = await doc.collectPageElements(index, { currentDate });
        for (const item of items) {
          list.push({
            kind: item.elementType,
            id: item.source ? `${item.source.story}:${item.source.storyInstance}:${item.source.path.join('.')}` : String(item.elementIndex),
            x: item.bounds.xPt,
            y: item.bounds.yPt,
            width: item.bounds.widthPt,
            height: item.bounds.heightPt,
          });
        }
      } catch {
        // Optional element context must not abort layout inspection.
      }
      return list;
    },
    render: async (canvas, index, width, dpr) => {
      signal?.throwIfAborted();
      const painted: PrintTextRun[] = [];
      const seenCells = new Map<string, LayoutPageElement>();
      const pt = doc.pageSize(index).widthPt / width;
      await doc.renderPage(canvas, index, { width, dpr, currentDate, errorPlaceholder,
        onTextRun: ({ text, x, y, w, h, source, paragraphId, sourceRunIndex, clusterBoxes, fontSize, font, clips, transform }) => {
          const lastClip = source?.path && source.path.length >= 4 ? clips?.at(-1) : undefined;
          const clip = !transform && !lastClip?.transform && !lastClip?.rects?.length ? lastClip : undefined;
          if (clip && source?.path && source.path.length >= 4) {
            const cellKey = `${source.path.slice(0, -1).join('.')}:${Math.round(clip.x * pt * 10)}:${Math.round(clip.y * pt * 10)}`;
            if (!seenCells.has(cellKey)) {
              seenCells.set(cellKey, {
                kind: 'table-cell',
                id: source.path.slice(0, -1).join('.'),
                row: source.path.at(-3),
                col: source.path.at(-2),
                x: clip.x * pt,
                y: clip.y * pt,
                width: clip.width * pt,
                height: clip.height * pt,
              });
            }
          }
          const charBoxes: CharBox[] | undefined = clusterBoxes?.length
            ? clusterBoxes.map((box) => ({
                charIndex: box.start,
                text: text.slice(box.start, box.end),
                x: box.glyphX ?? box.x,
                y: box.glyphY ?? box.y ?? y,
                width: box.glyphWidth ?? box.width,
                height: box.glyphHeight ?? box.height ?? h,
              }))
            : undefined;
          painted.push(scaleLayoutRun({
            text, x, y, width: w, height: h, fontSize, fontFamily: font.match(/px\s+(.+)$/)?.[1],
            fontWeight: font.split('px')[0].match(/\b(bold|[1-9]00)\s/)?.[1],
            fontStyle: /\bitalic\b/.test(font.split('px')[0]) ? 'italic' : undefined,
            unverifiedGeometry: Boolean(transform || clips?.some(c => c.transform || c.rects?.length)),
            docx: { source, paragraphId, sourceRunIndex, clusterBoxes }, charBoxes, cell: clip,
          }, pt));
        },
      });
      runs = painted;
      pageCells.set(index, [...seenCells.values()]);
    },
    destroy: () => {
      runs = [];
      pageCells.clear();
      doc.destroy();
    },
  };
}

export async function loadOfficeLayout(format: OfficeLayoutFormat, bytes: Uint8Array, currentDate = Date.now(), signal?: AbortSignal): Promise<OfficeLayout> {
  if (format === 'docx') return loadDocxLayout(bytes, currentDate, signal);

  signal?.throwIfAborted();
  const { PptxPresentation, fontResolver } = await import('@silurus/ooxml/pptx');
  signal?.throwIfAborted();
  const deck = await PptxPresentation.load(Uint8Array.from(bytes).buffer, officeOptions(fontResolver));
  if (signal?.aborted) {
    deck.destroy();
    signal.throwIfAborted();
  }
  const widthPt = deck.slideWidth / 12_700;
  let runs: PrintTextRun[] = [];
  return {
    count: deck.slideCount,
    hasMissingParts: () => deck.partFailures.length > 0,
    // DrawingML uses 12,700 English Metric Units per point.
    pageSize: () => ({ widthPt, heightPt: deck.slideHeight / 12_700 }),
    aspectRatio: () => deck.slideWidth / deck.slideHeight,
    textRuns: () => runs,
    pageElements: async (index) => {
      try {
        const items = await deck.collectSlideElements(index);
        return items.map((item): LayoutPageElement => ({
          kind: item.elementType === 'picture' ? 'image' : item.elementType === 'table' ? 'table' : item.elementType === 'chart' ? 'chart' : 'shape',
          id: item.shapeId ?? `${item.origin}:${item.elementIndex}`,
          x: item.bounds.x / 12_700,
          y: item.bounds.y / 12_700,
          width: item.bounds.width / 12_700,
          height: item.bounds.height / 12_700,
        }));
      } catch {
        return [];
      }
    },
    render: (canvas, index, width, dpr) => {
      signal?.throwIfAborted();
      runs = [];
      const pt = widthPt / width;
      return deck.renderSlide(canvas, index, {
        width, dpr, skipMediaControls: true, errorPlaceholder,
        onTextRun: (run) => {
          const angle = (run.rotation + (run.textBodyRotation ?? 0)) * Math.PI / 180;
          const cx = run.shapeX + run.shapeW / 2;
          const cy = run.shapeY + run.shapeH / 2;
          const dx = (run.inShapeX - run.shapeW / 2) * (run.shapeFlipH ? -1 : 1);
          const dy = (run.inShapeY - run.shapeH / 2) * (run.shapeFlipV ? -1 : 1);
          runs.push({
            text: run.text,
            x: (cx + dx * Math.cos(angle) - dy * Math.sin(angle)) * pt,
            y: (cy + dx * Math.sin(angle) + dy * Math.cos(angle)) * pt,
            width: run.w * pt,
            height: run.h * pt,
            angle,
            fontFamily: run.font.match(/px\s+(.+)$/)?.[1] ?? run.font,
            fontSize: run.fontSize * pt,
            shapeId: run.shapeId,
            sheetCell: run.tableCell ? { sheet: `slide-${index + 1}`, row: run.tableCell.row, col: run.tableCell.column } : undefined,
          });
        },
      });
    },
    destroy: () => {
      runs = [];
      deck.destroy();
    },
  };
}
