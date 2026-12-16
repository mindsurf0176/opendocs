import { officeOptions } from './documentFonts';
import type { DocxTextRunInfo } from '@silurus/ooxml/docx';

export type OfficeLayoutFormat = 'docx' | 'pptx';

interface LayoutRect { x: number; y: number; width: number; height: number }
/** Text painted on the page, in PDF points from its top-left corner. */
export interface PrintTextRun extends LayoutRect {
  text: string;
  angle?: number;
  fontSize?: number;
  fontFamily?: string;
  /** Transforms or complex clipping prevent reliable axis-aligned bounds checks. */
  unverifiedGeometry?: boolean;
  docx?: Pick<DocxTextRunInfo, 'source' | 'paragraphId' | 'sourceRunIndex' | 'clusterBoxes'>;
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
  // Unlike the searchable print text, this includes empty addressed Hangul cells.
  hangulRuns?: (index: number) => readonly import('./hangulSession').HangulRun[];
  render: (canvas: HTMLCanvasElement, index: number, width: number, dpr: number) => Promise<void>;
  destroy: () => void;
}

const errorPlaceholder = { title: '표시할 수 없는 요소' };

async function loadDocxLayout(bytes: Uint8Array, currentDate: number): Promise<OfficeLayout> {
  const { DocxDocument, fontResolver } = await import('@silurus/ooxml/docx');
  // The parser worker may transfer its input; keep the editor's saved bytes intact.
  const doc = await DocxDocument.load(Uint8Array.from(bytes).buffer, { ...officeOptions(fontResolver), currentDate });
  try {
    await doc.waitUntilLayoutComplete();
  } catch (error) {
    doc.destroy();
    throw error;
  }
  let runs: PrintTextRun[] = [];
  return {
    count: doc.pageCount,
    hasMissingParts: () => doc.partFailures.length > 0,
    pageSize: (index) => doc.pageSize(index),
    aspectRatio: (index) => {
      const { widthPt, heightPt } = doc.pageSize(index);
      return widthPt / heightPt;
    },
    textRuns: () => runs,
    render: async (canvas, index, width, dpr) => {
      const painted: PrintTextRun[] = [];
      const pt = doc.pageSize(index).widthPt / width;
      await doc.renderPage(canvas, index, { width, dpr, currentDate, errorPlaceholder,
        onTextRun: ({ text, x, y, w, h, source, paragraphId, sourceRunIndex, clusterBoxes, fontSize, font, clips, transform }) => {
          const lastClip = source?.path && source.path.length >= 4 ? clips?.at(-1) : undefined;
          const clip = !transform && !lastClip?.transform && !lastClip?.rects?.length ? lastClip : undefined;
          painted.push(scaleLayoutRun({
            text, x, y, width: w, height: h, fontSize, fontFamily: font.match(/px\s+(.+)$/)?.[1],
            unverifiedGeometry: Boolean(transform || clips?.some(c => c.transform || c.rects?.length)),
            docx: { source, paragraphId, sourceRunIndex, clusterBoxes }, cell: clip,
          }, pt));
        },
      });
      runs = painted;
    },
    destroy: () => doc.destroy(),
  };
}

export async function loadOfficeLayout(format: OfficeLayoutFormat, bytes: Uint8Array, currentDate = Date.now()): Promise<OfficeLayout> {
  if (format === 'docx') return loadDocxLayout(bytes, currentDate);

  const { PptxPresentation, fontResolver } = await import('@silurus/ooxml/pptx');
  const deck = await PptxPresentation.load(Uint8Array.from(bytes).buffer, officeOptions(fontResolver));
  const widthPt = deck.slideWidth / 12_700;
  let runs: PrintTextRun[] = [];
  return {
    count: deck.slideCount,
    hasMissingParts: () => deck.partFailures.length > 0,
    // DrawingML uses 12,700 English Metric Units per point.
    pageSize: () => ({ widthPt, heightPt: deck.slideHeight / 12_700 }),
    aspectRatio: () => deck.slideWidth / deck.slideHeight,
    textRuns: () => runs,
    render: (canvas, index, width, dpr) => {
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
          runs.push({ text: run.text, x: (cx + dx * Math.cos(angle) - dy * Math.sin(angle)) * pt,
            y: (cy + dx * Math.sin(angle) + dy * Math.cos(angle)) * pt, width: run.w * pt, height: run.h * pt, angle });
        },
      });
    },
    destroy: () => deck.destroy(),
  };
}
