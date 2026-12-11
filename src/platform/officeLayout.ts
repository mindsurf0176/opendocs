export type OfficeLayoutFormat = 'docx' | 'pptx';

/** Text painted on the page, in PDF points from its top-left corner. */
export interface PrintTextRun { text: string; x: number; y: number; width: number; height: number; angle?: number }

export interface OfficeLayout {
  count: number;
  aspectRatio: (index: number) => number;
  pageSize: (index: number) => { widthPt: number; heightPt: number };
  pageLabel?: (index: number) => string;
  svg?: (index: number) => string;
  // Called after render; some renderers report the actual painted runs as they draw.
  textRuns?: (index: number) => readonly PrintTextRun[] | Promise<readonly PrintTextRun[]>;
  render: (canvas: HTMLCanvasElement, index: number, width: number, dpr: number) => Promise<void>;
  destroy: () => void;
}

const options = { fonts: [], workerTimeoutMs: 15_000 };
const errorPlaceholder = { title: '표시할 수 없는 요소' };

async function loadDocxLayout(bytes: Uint8Array): Promise<OfficeLayout> {
  const { DocxDocument } = await import('@silurus/ooxml/docx');
  // The parser worker may transfer its input; keep the editor's saved bytes intact.
  const doc = await DocxDocument.load(Uint8Array.from(bytes).buffer, options);
  let runs: PrintTextRun[] = [];
  return {
    count: doc.pageCount,
    pageSize: (index) => doc.pageSize(index),
    aspectRatio: (index) => {
      const { widthPt, heightPt } = doc.pageSize(index);
      return widthPt / heightPt;
    },
    textRuns: () => runs,
    render: (canvas, index, width, dpr) => {
      runs = [];
      const pt = doc.pageSize(index).widthPt / width;
      return doc.renderPage(canvas, index, { width, dpr, errorPlaceholder,
        onTextRun: ({ text, x, y, w, h }) => runs.push({ text, x: x * pt, y: y * pt, width: w * pt, height: h * pt }),
      });
    },
    destroy: () => doc.destroy(),
  };
}

export async function loadOfficeLayout(format: OfficeLayoutFormat, bytes: Uint8Array): Promise<OfficeLayout> {
  if (format === 'docx') return loadDocxLayout(bytes);

  const { PptxPresentation } = await import('@silurus/ooxml/pptx');
  const deck = await PptxPresentation.load(Uint8Array.from(bytes).buffer, options);
  const widthPt = deck.slideWidth / 12_700;
  let runs: PrintTextRun[] = [];
  return {
    count: deck.slideCount,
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
